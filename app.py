"""Outlook reader: IMAP XOAUTH2 or Microsoft Graph Mail.Read, plus Firstmail recovery."""

import base64
import email
import imaplib
import json
import os
import poplib
import re
import socket
import threading
from pathlib import Path
from queue import Empty, Queue
import time
import uuid
import zlib
from datetime import datetime, timedelta, timezone
from email.header import decode_header
from email.utils import parseaddr, parsedate_to_datetime
from html import unescape
from urllib.parse import quote

import psycopg
import requests
from cryptography.fernet import Fernet, InvalidToken
from flask import Flask, Response, g, make_response, redirect, render_template_string, request, url_for
from werkzeug.middleware.proxy_fix import ProxyFix

app = Flask(__name__)
app.wsgi_app = ProxyFix(app.wsgi_app, x_for=1, x_proto=1, x_host=1)

TEXT = {
    "ru": {
        "title": "Почта",
        "placeholder": "вставьте строки аккаунтов",
        "open": "Открыть",
        "opening": "Открываем",
        "link": "Ссылка",
        "linking": "Делаем ссылку",
        "link_ready": "Ссылка на почту",
        "copy_link": "копировать ссылку",
        "refresh": "Обновить список",
        "prev": "Назад",
        "next": "Дальше",
        "refreshing": "Обновляем",
        "copy": "копировать",
        "copied": "скопировано",
        "expand": "Развернуть письмо",
        "collapse": "Свернуть письмо",
        "empty": "Писем нет",
        "pick": "Выберите письмо",
        "no_subject": "(без темы)",
        "tz": "МСК",
        "outlook": "Outlook",
        "spam": "Спам",
        "recovery": "Recovery",
    },
    "en": {
        "title": "Mail",
        "placeholder": "paste account lines",
        "open": "Open",
        "opening": "Opening",
        "link": "Link",
        "linking": "Making link",
        "link_ready": "Mailbox link",
        "copy_link": "copy link",
        "refresh": "Refresh list",
        "prev": "Back",
        "next": "Next",
        "refreshing": "Refreshing",
        "copy": "copy",
        "copied": "copied",
        "expand": "Expand message",
        "collapse": "Collapse message",
        "empty": "No messages",
        "pick": "Choose a message",
        "no_subject": "(no subject)",
        "tz": "MSK",
        "outlook": "Outlook",
        "spam": "Spam",
        "recovery": "Recovery",
    },
}


def ui_lang():
    try:
        lang = getattr(g, "lang", None)
    except RuntimeError:
        return "ru"
    return lang if lang in TEXT else "ru"

TOKEN_URL = "https://login.microsoftonline.com/common/oauth2/v2.0/token"
LIVE_TOKEN_URL = "https://login.live.com/oauth20_token.srf"
LIVE_SCOPES = ("", "wl.imap wl.offline_access", "wl.offline_access")
OUTLOOK_IMAP = "outlook.office365.com"
FIRSTMAIL_IMAP = "imap.firstmail.ltd"
IMAP_SCOPES = (
    "https://outlook.office.com/IMAP.AccessAsUser.All offline_access",
    "https://outlook.office365.com/IMAP.AccessAsUser.All offline_access",
    "https://outlook.office.com/IMAP.AccessAsUser.All",
    "https://outlook.office365.com/IMAP.AccessAsUser.All",
)
OUTLOOK_HOSTS = ("outlook.office365.com", "imap-mail.outlook.com")
GRAPH_ROOT = "https://graph.microsoft.com/v1.0"
GRAPH_SCOPES = (
    "offline_access User.Read Mail.Read",
    "https://graph.microsoft.com/Mail.Read https://graph.microsoft.com/User.Read offline_access",
)
GRAPH_SELECT = "id,parentFolderId,from,subject,receivedDateTime,bodyPreview,body,internetMessageId"
GRAPH_PREVIEW = "id,parentFolderId,from,subject,receivedDateTime,bodyPreview,internetMessageId"
FATAL_TOKEN_ERRORS = {"invalid_grant", "interaction_required", "invalid_client"}
MAX_ACCOUNTS = 5
MAX_MESSAGES = 12
LINK_ID = re.compile(
    r"^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$",
    re.I,
)
STORE_LOCK = threading.Lock()
HTTP = requests.Session()

PAGE = """
<!doctype html>
<html lang="{{ lang }}">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <meta name="color-scheme" content="dark">
  <meta name="referrer" content="no-referrer">
  <title>{{ t.title }}</title>
  <style>
        :root {
          color-scheme: dark;
          --bg: #070707;
          --surface: #141414;
          --surface-2: rgba(255, 255, 255, 0.04);
          --surface-3: rgba(255, 255, 255, 0.085);
          --border: rgba(255, 255, 255, 0.08);
          --border-strong: rgba(255, 255, 255, 0.24);
          --rim: inset 0 1px 0 rgba(255, 255, 255, 0.08);
          --text: #ececec;
          --text-muted: #909090;
          --text-dim: #626262;
          --accent: #f2f2f2;
          --accent-soft: #d4d4d4;
          --accent-ink: #111111;
        }
        * { box-sizing: border-box; }
        html, body {
          height: 100dvh;
          margin: 0;
          overflow: hidden;
          background: var(--bg);
          color: var(--text);
          font: 14px/1.4 "Segoe UI", system-ui, -apple-system, sans-serif;
          -webkit-font-smoothing: antialiased;
        }
        .langs {
          position: fixed;
          top: clamp(10px, 1.3vh, 16px);
          right: clamp(12px, 1.6vw, 22px);
          display: flex;
          gap: 4px;
          z-index: 10;
          padding: 4px;
          background: var(--surface);
          border: 1px solid var(--border);
          border-radius: 999px;
        }
        button.lang {
          border: 0;
          width: 30px;
          height: 30px;
          padding: 0;
          display: grid;
          place-items: center;
          border-radius: 50%;
          background: transparent;
          color: var(--text-muted);
          font: inherit;
          font-size: 0.72rem;
          font-weight: 700;
          letter-spacing: 0.02em;
          cursor: pointer;
          transition: background-color 0.18s ease, color 0.18s ease, transform 0.15s ease;
        }
        button.lang:hover { color: var(--text); transform: scale(1.05); }
        button.lang.active {
          background: var(--accent);
          color: var(--accent-ink);
          box-shadow: 0 2px 10px rgba(255, 255, 255, 0.28);
        }
        main {
          width: 100%;
          max-width: 1540px;
          height: 100dvh;
          margin: 0 auto;
          padding: clamp(10px, 1.3vh, 16px) clamp(12px, 1.6vw, 22px) 68px;
          display: flex;
          flex-direction: column;
          gap: 10px;
          overflow: hidden;
        }
        h1 {
          margin: 0;
          padding-right: 96px;
          font-size: clamp(1.15rem, 1.5vw, 1.4rem);
          font-weight: 600;
          letter-spacing: -0.03em;
          color: var(--text);
          line-height: 1.2;
          flex: none;
        }
        p.note {
          margin: -6px 0 0;
          padding-right: 96px;
          color: var(--text-muted);
          font-size: 0.8rem;
          white-space: nowrap;
          overflow: hidden;
          text-overflow: ellipsis;
          flex: none;
        }
        form.panel, section.box {
          background: var(--surface);
          border: 1px solid var(--border);
          border-radius: 28px;
          padding: 14px 16px;
        }
        form.panel {
          align-self: flex-start;
          width: min(380px, 100%);
          flex: none;
          padding: 8px;
          border-radius: 16px;
          display: flex;
          flex-direction: column;
          gap: 6px;
        }
        body.entry main {
          justify-content: center;
          align-items: center;
        }
        body.entry h1 {
          padding-right: 0;
          text-align: center;
        }
        body.entry .gate {
          width: min(440px, 100%);
          display: flex;
          flex-direction: column;
          align-items: stretch;
          gap: 12px;
        }
        body.entry form.panel {
          align-self: stretch;
          width: 100%;
          padding: 16px;
          border-radius: 22px;
          gap: 12px;
        }
        body.entry form.panel textarea {
          min-height: 96px;
          max-height: 160px;
          padding: 12px 14px;
          font-size: 13px;
        }
        body.entry .gate .tools { justify-content: center; }
        body.entry .gate .share { text-align: center; }
        body.entry form.panel button.submit {
          min-width: 148px;
          padding: 8px 20px;
        }
        form.panel.dock {
          position: absolute;
          width: 1px;
          height: 1px;
          margin: 0;
          padding: 0;
          overflow: hidden;
          border: 0;
          opacity: 0;
          pointer-events: none;
        }
        form.panel textarea {
          min-height: 42px;
          max-height: 72px;
          padding: 8px 10px;
          border-radius: 12px;
          font-size: 12px;
          line-height: 1.35;
        }
        form.panel .tools { margin-top: 0; }
        form.panel button.submit { margin-top: 0; padding: 5px 12px; }
        section.box { margin-top: 0; }
        section.box:not(:has(article.mail)):not(:has(p.empty)) {
          display: flex;
          align-items: center;
          gap: 12px;
          padding: 7px 10px 7px 18px;
          border-radius: 999px;
          flex: none;
        }
        section.box:not(:has(article.mail)):not(:has(p.empty)) h2 {
          margin: 0;
          font-size: 0.8rem;
          font-weight: 600;
          white-space: nowrap;
          color: var(--text-muted);
        }
        section.box:not(:has(article.mail)):not(:has(p.empty)) a.share {
          flex: 1;
          min-width: 0;
          margin: 0;
          white-space: nowrap;
          overflow: hidden;
          text-overflow: ellipsis;
          font-size: 0.8rem;
          color: var(--text-muted);
          text-decoration: none;
        }
        section.box:not(:has(article.mail)):not(:has(p.empty)) a.share:hover {
          color: var(--accent);
        }
        section.box:not(:has(article.mail)):not(:has(p.empty)) .tools {
          margin-top: 0;
          flex: none;
        }
        section.box:has(.stage),
        section.box:has(p.empty) {
          flex: 1;
          min-height: 0;
          display: flex;
          flex-direction: column;
          gap: 8px;
          overflow: hidden;
        }
        .stage {
          flex: 1;
          min-height: 0;
          display: grid;
          grid-template-columns: 1fr 1fr;
          gap: 10px;
        }
        .mail-list {
          min-width: 0;
          min-height: 0;
          display: grid;
          grid-template-columns: 1fr 1fr;
          grid-template-rows: repeat(5, minmax(0, 1fr));
          gap: 8px;
          overflow: hidden;
        }
        .read {
          min-width: 0;
          min-height: 0;
          display: flex;
          flex-direction: column;
          border: 1px solid var(--border);
          border-radius: 22px;
          background: #101010;
          overflow: hidden;
        }
        .read-empty {
          margin: auto;
          color: var(--text-dim);
          font-size: 0.84rem;
        }
        .read-view {
          flex: 1;
          min-height: 0;
          display: flex;
        }
        .read-view iframe.letter,
        .read-view pre.body {
          flex: 1;
          width: 100%;
          height: 100%;
          min-height: 0;
          border: 0;
          border-radius: 0;
          background: #fff;
        }
        .letter-hold { display: none; }
        textarea {
          width: 100%;
          min-height: 42px;
          border: 1px solid var(--border);
          border-radius: 22px;
          background: var(--surface-2);
          color: var(--text);
          padding: 14px 18px;
          font: 13px/1.45 ui-monospace, Consolas, monospace;
          resize: vertical;
        }
        textarea::placeholder { color: var(--text-dim); }
        textarea:focus {
          outline: none;
          background: rgba(255, 255, 255, 0.06);
          border-color: var(--border-strong);
        }
        button.submit {
          margin-top: 10px;
          border: 0;
          border-radius: 999px;
          background: var(--accent);
          color: var(--accent-ink);
          padding: 7px 16px;
          font: inherit;
          font-size: 0.78rem;
          font-weight: 650;
          cursor: pointer;
          box-shadow: 0 2px 12px rgba(255, 255, 255, 0.22);
          transition: opacity 0.15s ease, transform 0.15s ease, box-shadow 0.15s ease;
        }
        button.submit:hover:not(:disabled) {
          opacity: 0.92;
          transform: translateY(-1px);
          box-shadow: 0 4px 16px rgba(255, 255, 255, 0.34);
        }
        button.submit:active:not(:disabled) { transform: translateY(0); }
        button.submit:disabled {
          background: var(--surface-3);
          color: var(--text-dim);
          box-shadow: none;
          cursor: default;
        }
        button:focus-visible, summary:focus-visible, a:focus-visible {
          outline: 2px solid rgba(255, 255, 255, 0.55);
          outline-offset: 2px;
        }
        h2 {
          margin: 0;
          font-size: 0.94rem;
          font-weight: 600;
          color: var(--text);
        }
        .box-head {
          display: flex;
          align-items: center;
          justify-content: space-between;
          gap: 10px;
          padding: 0 4px;
        }
        .box-head h2 { margin: 0; min-width: 0; overflow-wrap: anywhere; }
        .box-head button.submit { margin-top: 0; padding: 6px 15px; flex: none; }
        p.empty { margin: 8px 4px; color: var(--text-muted); }
        .tools { display: flex; gap: 8px; align-items: center; flex-wrap: wrap; margin-top: 10px; }
        .tools button.submit { margin-top: 0; }
        button.refresh {
          margin-top: 0;
          white-space: nowrap;
          background: #2f6fed;
          color: #fff;
        }
        button.refresh:hover:not(:disabled) { background: #4b82f3; }
        .pager {
          position: fixed;
          left: 50%;
          bottom: 14px;
          transform: translateX(-50%);
          display: flex;
          gap: 12px;
          z-index: 20;
        }
        button.page-btn {
          width: 44px;
          height: 44px;
          border: 0;
          border-radius: 50%;
          background: var(--accent);
          color: var(--accent-ink);
          font: inherit;
          font-size: 1.35rem;
          font-weight: 700;
          line-height: 1;
          cursor: pointer;
        }
        button.page-btn:disabled {
          background: var(--surface-3);
          color: var(--text-dim);
          cursor: default;
        }
        a.mark {
          position: fixed;
          right: 18px;
          bottom: 16px;
          z-index: 20;
          color: var(--text-dim);
          font-size: 0.72rem;
          font-weight: 650;
          letter-spacing: 0.14em;
          text-decoration: none;
        }
        a.mark:hover { color: var(--text); }
        a.share {
          display: block;
          margin: 6px 4px 0;
          color: var(--text);
          font-weight: 500;
          word-break: break-all;
        }
        article.mail {
          background: var(--surface-2);
          border: 1px solid var(--border);
          border-radius: 22px;
          padding: 8px 11px;
          margin-top: 0;
          min-width: 0;
          min-height: 0;
          display: flex;
          flex-direction: column;
          justify-content: center;
          gap: 3px;
          overflow: hidden;
          box-shadow: var(--rim);
          cursor: pointer;
          transition: border-color 0.18s ease, background-color 0.18s ease;
        }
        article.mail:has(.codes) {
          display: grid;
          grid-template-columns: auto minmax(0, 1fr);
          align-content: center;
          align-items: center;
          column-gap: 8px;
          row-gap: 3px;
        }
        article.mail:has(.codes) .codes {
          grid-column: 1;
          grid-row: 1 / span 4;
          flex-direction: column;
          align-items: flex-start;
          justify-content: center;
        }
        article.mail:has(.codes) .who,
        article.mail:has(.codes) h3,
        article.mail:has(.codes) .preview {
          grid-column: 2;
          min-width: 0;
        }
        article.mail:hover,
        article.mail.selected {
          border-color: rgba(255, 255, 255, 0.72);
          background: rgba(255, 255, 255, 0.06);
        }
        article.notion {
          border-color: rgba(255, 255, 255, 0.36);
          background: rgba(255, 255, 255, 0.045);
        }
        .badge {
          background: var(--accent);
          color: var(--accent-ink);
          border-radius: 999px;
          padding: 1px 8px;
          font-size: 0.65rem;
          font-weight: 700;
          letter-spacing: 0.03em;
          flex: none;
        }
        .preview {
          margin: 0;
          color: var(--text-muted);
          font-size: 0.74rem;
          line-height: 1.3;
          white-space: nowrap;
          overflow: hidden;
          text-overflow: ellipsis;
        }
        .notion-count {
          justify-self: start;
          margin: 0 4px;
          padding: 2px 10px;
          border-radius: 999px;
          background: var(--surface-3);
          border: 1px solid var(--border);
          color: var(--text-muted);
          font-size: 0.72rem;
          font-weight: 600;
        }
        .who {
          display: flex;
          gap: 6px;
          align-items: center;
          flex-wrap: nowrap;
          min-width: 0;
          color: var(--text-muted);
          font-size: 0.73rem;
        }
        .who::before {
          content: "";
          width: 7px;
          height: 7px;
          border-radius: 50%;
          background: rgba(255, 255, 255, 0.28);
          flex: none;
        }
        article.notion .who::before {
          background: var(--accent);
          box-shadow: 0 0 8px rgba(255, 255, 255, 0.65);
        }
        .who > span:not(.badge):not(.source) {
          min-width: 0;
          overflow: hidden;
          text-overflow: ellipsis;
          white-space: nowrap;
          color: var(--text-dim);
          font-size: 0.7rem;
        }
        .from {
          color: var(--text);
          font-size: 0.82rem;
          font-weight: 600;
          white-space: nowrap;
          overflow: hidden;
          text-overflow: ellipsis;
          max-width: 48%;
          flex: none;
        }
        .source { display: none; }
        time {
          margin-left: auto;
          white-space: nowrap;
          color: var(--text-dim);
          font-size: 0.69rem;
          padding: 1px 7px;
          border-radius: 999px;
          background: rgba(255, 255, 255, 0.04);
          flex: none;
        }
        h3 {
          margin: 0;
          font-size: 0.83rem;
          font-weight: 600;
          letter-spacing: -0.01em;
          color: var(--text);
          white-space: nowrap;
          overflow: hidden;
          text-overflow: ellipsis;
        }
        .codes {
          display: flex;
          flex-wrap: nowrap;
          align-items: center;
          gap: 6px;
          margin: 0;
          min-width: 0;
          overflow-x: auto;
          scrollbar-width: none;
        }
        .codes::-webkit-scrollbar { display: none; }
        button.chip {
          display: inline-flex;
          align-items: center;
          gap: 6px;
          border: 1px solid rgba(255, 255, 255, 0.34);
          background: rgba(0, 0, 0, 0.35);
          color: var(--accent-soft);
          border-radius: 999px;
          padding: 2px 2px 2px 9px;
          font: inherit;
          cursor: pointer;
          flex: none;
          max-width: 100%;
          min-width: 0;
          transition: background-color 0.15s ease, border-color 0.15s ease;
        }
        button.chip:hover {
          border-color: var(--accent);
          background: rgba(255, 255, 255, 0.1);
        }
        button.chip .chip-value {
          font-family: ui-monospace, Consolas, monospace;
          font-size: 0.8rem;
          font-weight: 700;
          letter-spacing: 0.05em;
          color: var(--accent-soft);
        }
        button.chip .chip-action {
          background: var(--accent);
          color: var(--accent-ink);
          border-radius: 999px;
          padding: 3px 8px;
          font-size: 0.67rem;
          font-weight: 700;
        }
        button.chip.copied {
          background: var(--accent);
          border-color: var(--accent);
          color: var(--accent-ink);
        }
        button.chip.copied .chip-value { color: var(--accent-ink); }
        button.chip.copied .chip-action {
          background: var(--bg);
          color: var(--accent);
        }
        pre.body {
          background: #141414;
          color: var(--text);
          filter: none;
          white-space: pre-wrap;
          word-break: break-word;
          margin: 0;
          padding: 18px 20px;
          overflow: auto;
        }
        @media (max-height: 760px) {
          .preview { display: none; }
        }
        @media (max-width: 900px) {
          .stage { grid-template-columns: 1fr; grid-template-rows: minmax(0, 1fr) minmax(180px, 38%); }
          .mail-list { grid-template-rows: repeat(5, minmax(72px, 1fr)); overflow: auto; }
        }
        @media (max-width: 540px) {
          h1 {
            min-height: 36px;
            display: flex;
            align-items: center;
          }
          p.note { display: none; }
          section.box:not(:has(article.mail)):not(:has(p.empty)) {
            flex-wrap: wrap;
            gap: 6px;
            border-radius: 20px;
            padding: 10px 14px;
          }
          .box-head h2 {
            font-size: 0.84rem;
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
          }
          .mail-list { grid-template-columns: 1fr; }
          article.mail {
            min-height: max-content;
            padding: 10px 12px;
            gap: 4px 6px;
          }
          time { display: none; }
        }
      
  </style>
</head>
<body class="{% if show_form and not results %}entry{% endif %}" data-copied="{{ t.copied }}" data-copy="{{ t['copy'] }}" data-opening="{{ t.opening }}" data-linking="{{ t.linking }}" data-refreshing="{{ t.refreshing }}"{% if stream_id %} data-stream="{{ stream_id }}"{% endif %}>
<div class="langs">
  <button type="button" class="lang{% if lang == 'ru' %} active{% endif %}" data-lang="ru">RU</button>
  <button type="button" class="lang{% if lang == 'en' %} active{% endif %}" data-lang="en">EN</button>
</div>
<main>
  <h1 data-i18n="title">{{ t.title }}</h1>
  {% if show_form or share_url %}
  <div class="gate">
    {% if show_form %}
    <form class="panel{% if results %} dock{% endif %}" method="post" action="{{ '/link' if link_mode else '/' }}" id="mail-form">
      <input type="hidden" name="lang" value="{{ lang }}">
      <textarea id="accounts" name="accounts" data-i18n-placeholder="placeholder" placeholder="{{ t.placeholder }}" required>{{ accounts }}</textarea>
      {% if not results %}
      <div class="tools">
        {% if link_mode %}
        <button class="submit" type="submit" name="action" value="link" data-i18n="link">{{ t.link }}</button>
        {% else %}
        <button class="submit" type="submit" name="action" value="open" data-i18n="open">{{ t.open }}</button>
        {% endif %}
      </div>
      {% endif %}
    </form>
    {% endif %}
    {% if share_url %}
    <section class="box">
      <h2 data-i18n="link_ready">{{ t.link_ready }}</h2>
      <a class="share" href="{{ share_url }}">{{ share_url }}</a>
      <div class="tools">
        <button type="button" class="submit refresh" data-code="{{ share_url }}" data-i18n="copy_link" onclick="copyCode(this)">{{ t.copy_link }}</button>
      </div>
    </section>
    {% endif %}
  </div>
  {% endif %}
  {% macro letters(items) %}
    {% for msg in items %}
    <article class="mail{% if msg.notion %} notion{% endif %}" data-uid="{{ msg.uid }}">
      <div class="who">
        {% if msg.notion %}<span class="badge">Notion</span>{% endif %}
        <strong class="from">{{ msg.from_name or msg.from_addr or msg.from }}</strong>
        {% if msg.from_name and msg.from_addr %}<span>{{ msg.from_addr }}</span>{% endif %}
        <span class="source" data-source="{{ msg.source }}">{{ t[msg.source] }}</span>
        <time>{{ msg.date }}</time>
      </div>
      <h3{% if msg.subject == t.no_subject %} data-i18n="no_subject"{% endif %}>{{ msg.subject }}</h3>
      {% if msg.preview %}<p class="preview">{{ msg.preview }}</p>{% endif %}
      {% if msg.codes %}
      <div class="codes">
        {% for code in msg.codes %}
        <button type="button" class="chip" data-code="{{ code }}" onclick="copyCode(this)">
          <span class="chip-value">{{ code }}</span>
          <span class="chip-action" data-i18n="copy">{{ t['copy'] }}</span>
        </button>
        {% endfor %}
      </div>
      {% endif %}
      <div class="letter-hold">
        {% if msg.html %}
        <iframe class="letter" sandbox="allow-same-origin allow-popups allow-popups-to-escape-sandbox" srcdoc="{{ msg.html }}"></iframe>
        {% else %}
        <pre class="body">{{ msg.text }}</pre>
        {% endif %}
      </div>
    </article>
    {% endfor %}
  {% endmacro %}
  {% for block in results %}
  <section class="box" data-email="{{ block.email }}">
    <div class="box-head">
      <h2>{{ block.email }}</h2>
      {% if reader %}
      <button type="button" class="submit refresh reload-mail" data-i18n="refresh">{{ t.refresh }}</button>
      {% elif show_form %}
      <button class="submit refresh" type="submit" form="mail-form" name="action" value="open" data-i18n="refresh">{{ t.refresh }}</button>
      {% endif %}
    </div>
    {% set notion_count = block.messages | selectattr('notion') | list | length %}
    {% set spam_count = block.messages | selectattr('source', 'equalto', 'spam') | list | length %}
    {% if notion_count %}<p class="notion-count">Notion: {{ notion_count }}</p>{% endif %}
    {% if spam_count %}<p class="notion-count" data-spam-count="{{ spam_count }}">{{ t.spam }}: {{ spam_count }}</p>{% endif %}
    <div class="stage">
      <div class="mail-list">
        {% if block.messages %}
          {{ letters(block.messages) }}
        {% else %}
          <p class="empty" data-i18n="empty">{{ t.empty }}</p>
        {% endif %}
      </div>
      <aside class="read">
        <p class="read-empty" data-i18n="pick">{{ t.pick }}</p>
        <div class="read-view" hidden></div>
      </aside>
    </div>
  </section>
  {% endfor %}
  {% if results %}
  <nav class="pager">
    <button type="button" class="page-btn" id="page-prev" aria-label="{{ t.prev }}">‹</button>
    <button type="button" class="page-btn" id="page-next" aria-label="{{ t.next }}">›</button>
  </nav>
  {% endif %}
</main>
<a class="mark" href="https://funpay.com/users/16210908/" target="_blank" rel="noopener">ROLLSON</a>
<script>
async function copyCode(btn) {
  const code = btn.dataset.code || "";
  try {
    await navigator.clipboard.writeText(code);
  } catch (err) {
    const area = document.createElement("textarea");
    area.value = code;
    document.body.appendChild(area);
    area.select();
    document.execCommand("copy");
    area.remove();
  }
  const labelNode = btn.querySelector(".chip-action") || btn;
  const key = labelNode.dataset.i18n || "copy";
  const pack = currentPack();
  btn.classList.add("copied");
  labelNode.textContent = pack.copied;
  setTimeout(() => {
    btn.classList.remove("copied");
    labelNode.textContent = currentPack()[key] || currentPack().copy;
  }, 1400);
}
function currentPack() {
  const lang = document.documentElement.lang || "ru";
  return I18N[lang] || I18N.ru;
}
const mailForm = document.getElementById("mail-form");
if (mailForm) {
  mailForm.addEventListener("submit", function (event) {
    const clicked = event.submitter;
    if (clicked && clicked.name === "action") {
      const hidden = document.createElement("input");
      hidden.type = "hidden";
      hidden.name = "action";
      hidden.value = clicked.value;
      mailForm.appendChild(hidden);
    }
    document.querySelectorAll("button.submit").forEach(function (button) {
      button.disabled = true;
    });
    const labels = document.body.dataset;
    if (!clicked) return;
    if (clicked.value === "link") clicked.textContent = labels.linking;
    else clicked.textContent = clicked.classList.contains("refresh") ? labels.refreshing : labels.opening;
  });
}
function showLetter(card) {
  const stage = card.closest(".stage");
  if (!stage) return;
  const view = stage.querySelector(".read-view");
  const empty = stage.querySelector(".read-empty");
  const sitting = view.firstElementChild;
  if (sitting) {
    const owner = stage.querySelector("article.mail.selected .letter-hold");
    if (owner) owner.appendChild(sitting);
  }
  stage.querySelectorAll("article.mail.selected").forEach(function (item) {
    item.classList.remove("selected");
  });
  const letter = card.querySelector(".letter-hold > *");
  if (letter) view.appendChild(letter);
  card.classList.add("selected");
  empty.hidden = true;
  view.hidden = false;
}
document.addEventListener("click", function (event) {
  const card = event.target.closest("article.mail");
  if (!card) return;
  showLetter(card);
});
document.querySelectorAll("button.reload-mail").forEach(function (reloadMail) {
  reloadMail.addEventListener("click", function () {
    document.querySelectorAll("button.submit").forEach(function (button) {
      button.disabled = true;
    });
    reloadMail.textContent = document.body.dataset.refreshing;
    location.reload();
  });
});
const PAGE_SIZE = 10;
let mailPage = 0;
function mailCards() {
  return Array.from(document.querySelectorAll("article.mail"));
}
function showMailPage() {
  const items = mailCards();
  const pages = Math.max(1, Math.ceil(items.length / PAGE_SIZE));
  if (mailPage > pages - 1) mailPage = pages - 1;
  if (mailPage < 0) mailPage = 0;
  items.forEach(function (card, index) {
    card.hidden = index < mailPage * PAGE_SIZE || index >= (mailPage + 1) * PAGE_SIZE;
  });
  const prev = document.getElementById("page-prev");
  const next = document.getElementById("page-next");
  if (prev) prev.disabled = mailPage === 0;
  if (next) next.disabled = mailPage >= pages - 1 || items.length === 0;
  const selected = document.querySelector("article.mail.selected");
  if (!selected || selected.hidden) {
    const first = items.find(function (card) { return !card.hidden; });
    if (first) showLetter(first);
  }
}
const pagePrev = document.getElementById("page-prev");
const pageNext = document.getElementById("page-next");
if (pagePrev) pagePrev.addEventListener("click", function () { mailPage -= 1; showMailPage(); });
if (pageNext) pageNext.addEventListener("click", function () { mailPage += 1; showMailPage(); });
showMailPage();
function addLiveCard(msg) {
  let box = null;
  document.querySelectorAll("section.box[data-email]").forEach(function (section) {
    if (section.dataset.email === msg.email) box = section;
  });
  if (!box) {
    const only = document.querySelectorAll("section.box[data-email]");
    if (only.length === 1) box = only[0];
  }
  if (!box) return;
  const uid = msg.uid || "";
  if (uid && box.querySelector("article[data-uid='" + CSS.escape(uid) + "']")) return;
  const empty = box.querySelector("p.empty");
  if (empty) empty.remove();
  const article = document.createElement("article");
  article.className = "mail" + (msg.notion ? " notion" : "");
  article.dataset.uid = uid;
  const who = document.createElement("div");
  who.className = "who";
  if (msg.notion) {
    const badge = document.createElement("span");
    badge.className = "badge";
    badge.textContent = "Notion";
    who.appendChild(badge);
  }
  const from = document.createElement("strong");
  from.className = "from";
  from.textContent = msg.from || msg.addr || "";
  who.appendChild(from);
  if (msg.addr) {
    const addr = document.createElement("span");
    addr.textContent = msg.addr;
    who.appendChild(addr);
  }
  const time = document.createElement("time");
  time.textContent = msg.date || "";
  who.appendChild(time);
  article.appendChild(who);
  const heading = document.createElement("h3");
  heading.textContent = msg.subject || "";
  article.appendChild(heading);
  if (msg.preview) {
    const preview = document.createElement("p");
    preview.className = "preview";
    preview.textContent = msg.preview;
    article.appendChild(preview);
  }
  const pack = currentPack();
  if (msg.codes && msg.codes.length) {
    const codes = document.createElement("div");
    codes.className = "codes";
    msg.codes.forEach(function (code) {
      const button = document.createElement("button");
      button.type = "button";
      button.className = "chip";
      button.dataset.code = code;
      button.addEventListener("click", function () { copyCode(button); });
      const value = document.createElement("span");
      value.className = "chip-value";
      value.textContent = code;
      const action = document.createElement("span");
      action.className = "chip-action";
      action.dataset.i18n = "copy";
      action.textContent = pack.copy;
      button.appendChild(value);
      button.appendChild(action);
      codes.appendChild(button);
    });
    article.appendChild(codes);
  }
  const hold = document.createElement("div");
  hold.className = "letter-hold";
  if (msg.html) {
    const frame = document.createElement("iframe");
    frame.className = "letter";
    frame.setAttribute("sandbox", "allow-same-origin allow-popups allow-popups-to-escape-sandbox");
    frame.srcdoc = msg.html;
    hold.appendChild(frame);
  } else {
    const pre = document.createElement("pre");
    pre.className = "body";
    pre.textContent = msg.text || "";
    hold.appendChild(pre);
  }
  article.appendChild(hold);
  const list = box.querySelector(".mail-list");
  const emptyNote = list && list.querySelector("p.empty");
  if (emptyNote) emptyNote.remove();
  if (list && list.firstElementChild) list.insertBefore(article, list.firstElementChild);
  else if (list) list.appendChild(article);
  mailPage = 0;
  showMailPage();
  showLetter(article);
  playArrive();
}
let audioCtx = null;
function unlockAudio() {
  const Ctx = window.AudioContext || window.webkitAudioContext;
  if (!Ctx) return;
  if (!audioCtx) audioCtx = new Ctx();
  if (audioCtx.state === "suspended") audioCtx.resume();
}
document.addEventListener("pointerdown", unlockAudio);
function playArrive() {
  unlockAudio();
  if (!audioCtx || audioCtx.state !== "running") return;
  const now = audioCtx.currentTime;
  [740, 988].forEach(function (freq, index) {
    const osc = audioCtx.createOscillator();
    const gain = audioCtx.createGain();
    osc.type = "sine";
    osc.frequency.value = freq;
    const start = now + index * 0.11;
    gain.gain.setValueAtTime(0.0001, start);
    gain.gain.exponentialRampToValueAtTime(0.18, start + 0.02);
    gain.gain.exponentialRampToValueAtTime(0.0001, start + 0.16);
    osc.connect(gain);
    gain.connect(audioCtx.destination);
    osc.start(start);
    osc.stop(start + 0.17);
  });
}
if (document.body.dataset.stream && window.EventSource) {
  const source = new EventSource("/read_code/stream?uuid=" + encodeURIComponent(document.body.dataset.stream));
  source.onmessage = function (event) {
    try { addLiveCard(JSON.parse(event.data)); } catch (err) {}
  };
  source.addEventListener("stop", function () { source.close(); });
}
const I18N = {{ texts|tojson }};
function applyLang(lang) {
  const pack = I18N[lang] || I18N.ru;
  document.documentElement.lang = lang;
  document.title = pack.title;
  document.querySelectorAll("[data-i18n]").forEach(function (node) {
    const key = node.dataset.i18n;
    if (node.classList.contains("chip-action") && node.closest("button.chip") && node.closest("button.chip").classList.contains("copied")) {
      node.textContent = pack.copied;
      return;
    }
    if (pack[key] != null) node.textContent = pack[key];
  });
  document.querySelectorAll("[data-i18n-placeholder]").forEach(function (node) {
    const key = node.getAttribute("data-i18n-placeholder");
    if (pack[key] != null) node.placeholder = pack[key];
  });
  document.querySelectorAll("[data-source]").forEach(function (node) {
    if (pack[node.dataset.source]) node.textContent = pack[node.dataset.source];
  });
  document.querySelectorAll("time").forEach(function (node) {
    node.textContent = node.textContent.replace(/\\s(?:МСК|MSK)\\s*$/, " " + pack.tz);
  });
  document.querySelectorAll("[data-spam-count]").forEach(function (node) {
    node.textContent = pack.spam + ": " + node.dataset.spamCount;
  });
  document.body.dataset.copied = pack.copied;
  document.body.dataset.copy = pack.copy;
  document.body.dataset.opening = pack.opening;
  document.body.dataset.linking = pack.linking;
  document.body.dataset.refreshing = pack.refreshing;
  document.querySelectorAll("button.lang").forEach(function (item) {
    item.classList.toggle("active", item.dataset.lang === lang);
  });
  document.cookie = "lang=" + lang + ";path=/;max-age=31536000;samesite=lax";
  const hidden = document.querySelector("input[name=lang]");
  if (hidden) hidden.value = lang;
}
document.querySelectorAll("button.lang").forEach(function (button) {
  button.addEventListener("click", function () {
    applyLang(button.dataset.lang);
  });
});
</script>
</body>
</html>
"""


def is_live_token(value):
    token = value or ""
    return token.startswith("M.") or "MsaArtifacts" in token


def parse_account(line):
    parts = [part.strip() for part in line.strip().split(":")]
    if len(parts) < 4 or "@" not in parts[0] or not parts[-1] or not parts[-2]:
        raise ValueError(
            "Нужен формат email:password:refresh token:client id или строка с recovery email"
        )
    email_addr = parts[0]
    client_id = parts[-1]
    refresh_token = parts[-2]
    middle = parts[1:-2]
    recovery_at = next((i for i, part in enumerate(middle) if "@" in part), None)
    if recovery_at is None:
        password = ":".join(middle)
        if not password or not refresh_token:
            raise ValueError("Пустой пароль или refresh token")
        return {
            "email": email_addr,
            "password": password,
            "recovery_email": "",
            "recovery_password": "",
            "refresh_token": refresh_token,
            "client_id": client_id,
            "live": True,
        }
    password = ":".join(middle[:recovery_at])
    recovery_email = middle[recovery_at]
    recovery_password = ":".join(middle[recovery_at + 1 :])
    if not password or not recovery_password:
        raise ValueError("Пустой пароль ящика или recovery")
    return {
        "email": email_addr,
        "password": password,
        "recovery_email": recovery_email,
        "recovery_password": recovery_password,
        "refresh_token": refresh_token,
        "client_id": client_id,
        "live": is_live_token(refresh_token),
    }


def decode_mime(value):
    if not value:
        return ""
    chunks = []
    for part, charset in decode_header(value):
        if isinstance(part, bytes):
            chunks.append(part.decode(charset or "utf-8", errors="replace"))
        else:
            chunks.append(part)
    return "".join(chunks)


CODE_LABEL = re.compile(
    r"(?i)(?<![A-Za-zА-Яа-яЁё])"
    r"(?<!zip )(?<!postal )(?<!error )(?<!status )(?<!country )(?<!area )(?<!bar )"
    r"(?:verification code|security code|login code|confirmation code|authentication code|"
    r"sign[- ]in code|one[- ]time password|one[- ]time code|one[- ]time pin|"
    r"passcode|otp|pin|код подтверждения|одноразовый код|код безопасности|код доступа|"
    r"проверочный код|пароль|password|код(?:а|у|ом|е)?|code)"
    r"(?![A-Za-zА-Яа-яЁё])"
)
CODE_NEAR = re.compile(
    r"(?<!\d)(\d{4,8})(?!\d)"
    r"|(?<![A-Za-z0-9])([A-Za-z]-\d{3,6})(?!\d)"
    r"|(?<![A-Za-z0-9])((?=[A-Za-z0-9]*[A-Za-z])(?=[A-Za-z0-9]*\d)[A-Za-z0-9]{5,8})(?![A-Za-z0-9])"
)
CODE_SPACED = re.compile(r"(?<!\d)(\d{2,4}(?:[ \u00a0]\d{2,4}){1,2})")
CODE_HYPHEN = re.compile(r"(?<!\d)(\d{3})\s*[-‐‑‒–—−]\s*(\d{3})(?!\s*[-‐‑‒–—−]?\d)")


def part_text(part):
    payload = part.get_payload(decode=True)
    if payload is None:
        raw = part.get_payload()
        return raw if isinstance(raw, str) else ""
    return payload.decode(part.get_content_charset() or "utf-8", errors="replace")


def message_bodies(msg):
    plain = None
    html_body = None
    if msg.is_multipart():
        for part in msg.walk():
            disposition = str(part.get("Content-Disposition") or "")
            if "attachment" in disposition.lower():
                continue
            ctype = part.get_content_type()
            if ctype == "text/plain" and plain is None:
                plain = part_text(part)
            elif ctype == "text/html" and html_body is None:
                html_body = part_text(part)
    else:
        body = part_text(msg)
        if msg.get_content_type() == "text/html":
            html_body = body
        else:
            plain = body
    return plain or "", html_body or ""


def html_to_text(html):
    cleaned = re.sub(r"(?is)<(script|style)[^>]*>.*?</\1>", " ", html)
    cleaned = re.sub(r"(?i)<br\s*/?>", "\n", cleaned)
    cleaned = re.sub(r"(?i)</(?:p|div|tr|h\d|li|table|td|th|center|blockquote)>", "\n", cleaned)
    cleaned = re.sub(r"(?i)<(?:p|div|tr|h\d|li|td|th|center|blockquote)\b[^>]*>", "\n", cleaned)
    cleaned = re.sub(r"<[^>]+>", " ", cleaned)
    return unescape(cleaned)


def add_code(found, seen, raw):
    code = re.sub(r"[ \u00a0]+", "", raw or "")
    code = re.sub(r"[‐‑‒–—−]", "-", code)
    if not (4 <= len(code) <= 8) or not re.fullmatch(r"[A-Za-z0-9]+(?:-[A-Za-z0-9]+)?", code):
        return
    digits = re.sub(r"\D", "", code)
    if not digits:
        return
    if digits.isdigit() and len(digits) == 4 and 1990 <= int(digits) <= 2039 and not re.search(r"[A-Za-z]", code):
        return
    key = code.lower()
    bare = re.sub(r"[^A-Za-z0-9]", "", code).lower()
    if re.fullmatch(r"(?:win|wow|arm|aarch|amd|ia|utf|md|sha|base|x)\d{2,4}", bare):
        return
    if key in seen or bare in seen:
        return
    for index, existing in enumerate(found):
        old = re.sub(r"[^A-Za-z0-9]", "", existing).lower()
        if bare == old or bare in old or old in bare:
            if len(bare) > len(old) or (len(bare) == len(old) and re.search(r"[A-Za-z]", code)):
                found[index] = code
                seen.discard(existing.lower())
                seen.add(key)
                seen.add(bare)
            return
    seen.add(key)
    seen.add(bare)
    found.append(code)


def code_lines(text):
    values = []
    for raw_line in text.splitlines():
        line = raw_line.strip().strip("*_>#-–—[]()«»\"'")
        if not line:
            continue
        spaced = CODE_SPACED.fullmatch(line)
        if spaced:
            values.append(spaced.group(1))
            continue
        hyphen = re.fullmatch(r"(\d{3})\s*[-‐‑‒–—−]\s*(\d{3})", line)
        if hyphen:
            values.append(f"{hyphen.group(1)}-{hyphen.group(2)}")
            continue
        if " " in line:
            continue
        if re.fullmatch(r"[A-Za-z]-\d{3,6}|\d{4,8}", line):
            values.append(line)
        elif re.fullmatch(r"(?=[A-Za-z]*\d)(?=\d*[A-Za-z])[A-Za-z0-9]{5,8}", line):
            values.append(line)
    return values


def candidates_near(window):
    runs = [match.span() for match in re.finditer(r"(?<!\d)(?:\d[ \u00a0]?){9,}(?!\d)", window)]

    def buried(span):
        return any(span[0] >= start and span[1] <= end for start, end in runs)

    six = [f"{match.group(1)}-{match.group(2)}" for match in CODE_HYPHEN.finditer(window)]
    other = []
    for match in CODE_NEAR.finditer(window):
        if buried(match.span()):
            continue
        value = next(group for group in match.groups() if group)
        if re.fullmatch(r"\d{6}", value):
            six.append(value)
        else:
            other.append(value)
    spaced = []
    for match in CODE_SPACED.finditer(window):
        if buried(match.span()) or re.match(r"[ \u00a0]\d", window[match.end() :]):
            continue
        spaced.append(match.group(1))
    return six + code_lines(window) + spaced + other


def take_code(found, seen, values):
    before = len(found)
    for value in values:
        add_code(found, seen, value)
        if len(found) > before:
            return True
    return False


def extract_codes(*chunks):
    text = "\n".join(chunk for chunk in chunks if chunk)
    text = re.sub(r"https?://\S+", " ", text)
    text = text.replace("\u00a0", " ")
    text = re.sub(r"\b[A-Z]{2}\s+\d{5}(?:-\d{4})?\b", " ", text)
    found = []
    seen = set()
    labeled = False
    for match in CODE_LABEL.finditer(text):
        labeled = True
        window = text[match.end() : match.end() + 400]
        before = text[max(0, match.start() - 48) : match.start()]
        if take_code(found, seen, candidates_near(window) or candidates_near(before)):
            if len(found) >= 3:
                break
    for match in CODE_HYPHEN.finditer(text):
        add_code(found, seen, f"{match.group(1)}-{match.group(2)}")
        if len(found) >= 4:
            return found
    if not found:
        take_code(found, seen, code_lines(text))
    elif labeled:
        for value in code_lines(text):
            if re.fullmatch(r"\d{6}", re.sub(r"\D", "", value)):
                add_code(found, seen, value)
    return found[:4]


def sanitize_html(html):
    cleaned = re.sub(r"(?is)<(script|iframe|object|embed|form|meta|link)\b[^>]*>.*?</\1>", "", html)
    cleaned = re.sub(r"(?is)<(script|iframe|object|embed|form|meta|link)\b[^>]*/?>", "", cleaned)
    cleaned = re.sub(r"(?is)\son[a-z]+\s*=\s*(\"[^\"]*\"|'[^']*'|[^\s>]+)", "", cleaned)
    cleaned = re.sub(r"(?is)(href|src)\s*=\s*(['\"])\s*javascript:[^'\"]*\2", r"\1=\2#\2", cleaned)
    return cleaned


def inline_related_images(msg, html):
    for part in msg.walk():
        cid = part.get("Content-ID")
        payload = part.get_payload(decode=True) if cid else None
        if not cid or not payload or len(payload) > 400_000:
            continue
        token = cid.strip().strip("<>")
        mime = part.get_content_type() or "application/octet-stream"
        uri = f"data:{mime};base64,{base64.b64encode(payload).decode()}"
        html = html.replace(f"cid:{token}", uri)
    return html


def wrap_html(html_body):
    safe = sanitize_html(html_body or "")
    return (
        "<!doctype html><html><head><meta charset='utf-8'>"
        "<base target='_blank'>"
        "<style>body{margin:0;padding:16px;font:15px/1.5 Segoe UI,system-ui,sans-serif;"
        "color:#1a1a1a;background:#fff;overflow-wrap:anywhere}"
        "img{max-width:100%;height:auto} a{color:#1a1a1a}</style></head><body>"
        f"{safe}</body></html>"
    )


def letter_fields(raw_from, name, addr, subject, when, plain, visible, html_body, preview, uid):
    preview = preview or " ".join((plain or visible).split())[:180]
    blob = " ".join([raw_from, name or "", addr or "", subject, preview]).lower()
    return {
        "from": raw_from,
        "from_name": name,
        "from_addr": addr,
        "subject": subject,
        "date": format_date(when),
        "text": plain or visible,
        "html": wrap_html(html_body) if html_body else "",
        "preview": preview,
        "notion": "notion" in blob,
        "uid": (uid or f"{addr}|{subject}|{when}").strip(),
        "codes": extract_codes(subject, plain, visible),
    }


def present_message(msg):
    plain, html_body = message_bodies(msg)
    visible = html_to_text(html_body) if html_body else plain
    raw_from = decode_mime(msg.get("From"))
    name, addr = parseaddr(raw_from)
    if html_body:
        html_body = inline_related_images(msg, html_body)
    subject = decode_mime(msg.get("Subject")) or TEXT[ui_lang()]["no_subject"]
    return letter_fields(
        raw_from, name, addr, subject, msg.get("Date"), plain, visible, html_body, "",
        msg.get("Message-ID"),
    )


def graph_sender(item):
    sender = ((item or {}).get("from") or {}).get("emailAddress") or {}
    name = sender.get("name") or ""
    addr = sender.get("address") or ""
    if name and addr:
        raw_from = f"{name} <{addr}>"
    else:
        raw_from = addr or name
    return raw_from, name, addr


def looks_notion(item):
    raw_from, name, addr = graph_sender(item)
    blob = " ".join([raw_from, name, addr, item.get("subject") or "", item.get("bodyPreview") or ""]).lower()
    return "notion" in blob


def present_graph_message(item):
    raw_from, name, addr = graph_sender(item)
    body = item.get("body") or {}
    content = body.get("content") or ""
    preview = item.get("bodyPreview") or ""
    if (body.get("contentType") or "").lower() == "html":
        html_body = content
        plain = ""
        visible = html_to_text(html_body) if html_body else preview
    else:
        html_body = ""
        plain = content or preview
        visible = plain
    subject = item.get("subject") or TEXT[ui_lang()]["no_subject"]
    return letter_fields(
        raw_from, name, addr, subject, item.get("receivedDateTime"),
        plain, visible, html_body, preview, item.get("internetMessageId") or item.get("id"),
    )


MSK = timezone(timedelta(hours=3))


def format_date(value):
    if not value:
        return ""
    moment = None
    try:
        moment = parsedate_to_datetime(value)
    except (TypeError, ValueError, IndexError, OverflowError):
        moment = None
    if moment is None:
        try:
            moment = datetime.fromisoformat(str(value).replace("Z", "+00:00"))
        except ValueError:
            return str(value)
    if moment.tzinfo is None:
        moment = moment.replace(tzinfo=timezone.utc)
    return moment.astimezone(MSK).strftime("%Y-%m-%d %H:%M") + " " + TEXT[ui_lang()]["tz"]


def close_imap(imap):
    if imap is None:
        return
    try:
        imap.logout()
    except Exception:
        try:
            imap.shutdown()
        except Exception:
            return


def mailbox_name(item):
    text = item.decode("utf-8", "replace") if isinstance(item, bytes) else str(item)
    match = re.search(r'\)\s+"(?:[^"]*)"\s+(?:"([^"]*)"|(\S+))\s*$', text)
    if not match:
        return ""
    return match.group(1) if match.group(1) is not None else match.group(2)


def quote_mailbox(name):
    if str(name).upper() == "INBOX":
        return "INBOX"
    return '"' + str(name).replace("\\", "\\\\").replace('"', '\\"') + '"'


SKIP_FOLDER = (
    "sent", "draft", "deleted", "trash", "outbox", "calendar", "contact",
    "tasks", "notes", "journal", "sync issue", "conflict", "local failure",
    "server failure", "rss", "conversation history", "scheduled",
    "отправлен", "черновик", "удален", "удалён", "корзин",
)
KEEP_FOLDER = ("archive", "clutter", "notion", "архив")


def folder_role(name, junk):
    key = name.lower()
    if key == "inbox":
        return "inbox"
    if junk or any(word in key for word in ("junk", "spam", "bulk", "нежелатель", "спам")):
        return "junk"
    if any(word in key for word in SKIP_FOLDER):
        return "skip"
    if any(word in key for word in KEEP_FOLDER):
        return "keep"
    return "other"


def listed_mailboxes(imap):
    boxes = []
    seen = set()
    try:
        status, data = imap.list()
    except (imaplib.IMAP4.error, OSError):
        status, data = "NO", []
    if status != "OK":
        return [("INBOX", False), ("Junk", True)]
    for item in data or []:
        if not item:
            continue
        text = item.decode("utf-8", "replace") if isinstance(item, bytes) else str(item)
        name = mailbox_name(item)
        key = name.lower()
        if not name or key in seen:
            continue
        seen.add(key)
        junk = "\\junk" in text.lower() or any(word in key for word in ("junk", "spam", "bulk", "нежелатель", "спам"))
        boxes.append((name, junk))
    if "inbox" not in seen:
        boxes.insert(0, ("INBOX", False))
    if not any(junk for _, junk in boxes):
        boxes.append(("Junk", True))
    return boxes


def header_has_notion(raw):
    if not raw:
        return False
    if b"notion" in raw.lower():
        return True
    try:
        text = decode_mime(raw.decode("utf-8", "replace"))
    except Exception:
        return False
    return "notion" in text.lower()


def parse_header_fetch(data):
    found = []
    for part in data or []:
        if isinstance(part, tuple) and len(part) >= 2 and part[1]:
            prefix = part[0] if isinstance(part[0], (bytes, bytearray)) else str(part[0]).encode()
            raw = part[1] if isinstance(part[1], (bytes, bytearray)) else str(part[1]).encode()
        elif isinstance(part, (bytes, bytearray)):
            prefix = raw = part
        else:
            continue
        match = re.match(rb"\s*(\d+)", prefix)
        if match and header_has_notion(raw):
            found.append(match.group(1))
    return found


def mailbox_count(data):
    try:
        return int(data[0])
    except (TypeError, ValueError, IndexError):
        return 0


def notion_ids_in_window(imap, count, window):
    if count <= 0 or window <= 0:
        return []
    start = max(1, count - window + 1)
    try:
        status, data = imap.fetch(f"{start}:{count}", "(BODY.PEEK[HEADER.FIELDS (FROM SUBJECT)])")
    except (imaplib.IMAP4.error, OSError):
        return []
    if status != "OK":
        return []
    return parse_header_fetch(data)


def read_mailbox(imap, mailbox, recent_limit, window):
    try:
        status, data = imap.select(quote_mailbox(mailbox), readonly=True)
    except (imaplib.IMAP4.error, OSError):
        return []
    if status != "OK":
        return []
    count = mailbox_count(data)
    if count <= 0 and window > 0:
        count = len(search_ids(imap, "ALL"))
    notion = []
    if window > 0:
        notion = notion_ids_in_window(imap, count, window)
        searched = search_ids(imap, "OR", "FROM", "notion", "SUBJECT", "notion")
        if len(searched) <= 25:
            notion.extend(searched)
    recent = []
    if recent_limit and count:
        start = max(1, count - recent_limit + 1)
        recent = [str(num).encode() for num in range(start, count + 1)]
    ordered = []
    seen = set()
    for num in notion + recent:
        token = num if isinstance(num, bytes) else str(num).encode()
        if token in seen:
            continue
        seen.add(token)
        ordered.append(token)
    if len(ordered) > 40:
        recent_set = set(recent)
        kept_recent = [num for num in ordered if num in recent_set]
        room = max(0, 40 - len(kept_recent))
        kept_notion = [num for num in ordered if num not in recent_set][-room:]
        ordered = kept_notion + kept_recent
    return fetch_ids(imap, ordered)


def search_ids(imap, *criteria):
    try:
        status, data = imap.search(None, *criteria)
    except (imaplib.IMAP4.error, OSError):
        return []
    if status != "OK" or not data or not data[0]:
        return []
    return data[0].split()


def fetch_ids(imap, ids):
    messages = []
    for num in ids:
        try:
            status, msg_data = imap.fetch(num, "(RFC822)")
        except imaplib.IMAP4.error:
            continue
        if status != "OK" or not msg_data or not isinstance(msg_data[0], tuple):
            continue
        messages.append(present_message(email.message_from_bytes(msg_data[0][1])))
    return messages


def read_recent(imap, mailbox, limit):
    try:
        status, _ = imap.select(mailbox, readonly=True)
    except (imaplib.IMAP4.error, OSError):
        return []
    if status != "OK":
        return []
    ids = search_ids(imap, "ALL")[-limit:]
    return fetch_ids(imap, list(reversed(ids)))


def read_inbox(imap, limit):
    return read_recent(imap, "INBOX", limit)


def request_token(account, scope, url=TOKEN_URL):
    data = {
        "client_id": account["client_id"],
        "refresh_token": account["refresh_token"],
        "grant_type": "refresh_token",
    }
    if scope:
        data["scope"] = scope
    for attempt in range(2):
        try:
            response = HTTP.post(url, data=data, timeout=25)
        except requests.RequestException:
            time.sleep(0.4)
            continue
        try:
            payload = response.json()
        except ValueError:
            payload = {}
        token = payload.get("access_token")
        if token:
            return token, False
        if payload.get("error") in FATAL_TOKEN_ERRORS:
            return "", True
        break
    return "", False


def access_token_for(account):
    for scope in IMAP_SCOPES:
        token, fatal = request_token(account, scope)
        if token:
            return token
        if fatal:
            return ""
    token, _fatal = request_token(account, "")
    return token


def live_token_for(account):
    for scope in LIVE_SCOPES:
        token, _fatal = request_token(account, scope, LIVE_TOKEN_URL)
        if token:
            return token
    return ""


def pop_messages(email_addr, token, limit):
    server = poplib.POP3_SSL("outlook.office365.com", 995, timeout=25)
    try:
        auth = base64.b64encode(
            f"user={email_addr}\x01auth=Bearer {token}\x01\x01".encode()
        ).decode()
        server._shortcmd("AUTH XOAUTH2")
        server._shortcmd(auth)
        _response, items, _octets = server.list()
        count = len(items or [])
        start = max(1, count - limit + 1)
        messages = []
        for number in range(count, start - 1, -1):
            _resp, lines, _size = server.retr(number)
            raw = b"\n".join(lines)
            messages.append(present_message(email.message_from_bytes(raw)))
        return messages
    finally:
        try:
            server.quit()
        except Exception:
            pass


def graph_token_for(account):
    for scope in GRAPH_SCOPES:
        token, _fatal = request_token(account, scope)
        if token:
            return token
    return ""


def graph_get(token, path, params=None, search=False):
    headers = {"Authorization": f"Bearer {token}", "Accept": "application/json"}
    if search:
        headers["ConsistencyLevel"] = "eventual"
    try:
        response = HTTP.get(GRAPH_ROOT + path, headers=headers, params=params, timeout=25)
    except requests.RequestException:
        return None
    if response.status_code == 401:
        return None
    if response.status_code != 200:
        return {}
    try:
        return response.json()
    except ValueError:
        return {}


def graph_list(token, folder, top, full):
    params = {
        "$top": str(top),
        "$select": GRAPH_SELECT if full else GRAPH_PREVIEW,
        "$orderby": "receivedDateTime desc",
    }
    path = f"/me/mailFolders/{folder}/messages"
    data = graph_get(token, path, params)
    if data is None:
        return None
    if "value" not in data:
        params.pop("$orderby")
        data = graph_get(token, path, params)
        if data is None:
            return None
    return data.get("value") or []


def graph_search_notion(token):
    data = graph_get(
        token,
        "/me/messages",
        {"$search": '"notion"', "$top": "20", "$select": GRAPH_SELECT, "$count": "true"},
        search=True,
    )
    if not data:
        return []
    return data.get("value") or []


def graph_one(token, message_id):
    data = graph_get(
        token,
        f"/me/messages/{quote(str(message_id), safe='')}",
        {"$select": GRAPH_SELECT},
    )
    if not data or not data.get("id"):
        return None
    return data


def graph_messages(token, limit, quick=False):
    inbox_folder = graph_get(token, "/me/mailFolders/inbox", {"$select": "id"})
    if inbox_folder is None:
        return None
    inbox_id = inbox_folder.get("id")
    junk_id = (graph_get(token, "/me/mailFolders/junkemail", {"$select": "id"}) or {}).get("id")
    archive_id = None if quick else (graph_get(token, "/me/mailFolders/archive", {"$select": "id"}) or {}).get("id")
    inbox_items = graph_list(token, "inbox", limit, True)
    if inbox_items is None:
        return None
    junk_items = graph_list(token, "junkemail", limit, True) or []
    extras = []
    if quick:
        archive_id = None
    if archive_id:
        extras.extend(graph_list(token, "archive", 40, False) or [])
    other = 0
    folders = [] if quick else (graph_get(token, "/me/mailFolders", {"$top": "40", "$select": "id,displayName"}) or {}).get("value") or []
    for folder in folders:
        folder_id = folder.get("id")
        if not folder_id or folder_id in {inbox_id, junk_id, archive_id}:
            continue
        role = folder_role(folder.get("displayName") or "", False)
        if role == "skip":
            continue
        if role != "keep":
            if other >= 4:
                continue
            other += 1
        extras.extend(graph_list(token, quote(folder_id, safe=""), 30, False) or [])
    inbox_out = []
    spam_out = []
    seen = set()

    def add(item, spam):
        if not item:
            return
        if not (item.get("body") or {}).get("content") and looks_notion(item) and item.get("id"):
            item = graph_one(token, item["id"]) or item
        key = (item.get("internetMessageId") or item.get("id") or "").strip()
        if not key or key in seen:
            return
        seen.add(key)
        message = present_graph_message(item)
        in_junk = bool(junk_id and item.get("parentFolderId") == junk_id)
        if spam or in_junk:
            spam_out.append(message)
        else:
            inbox_out.append(message)

    for item in inbox_items:
        add(item, False)
    for item in junk_items:
        add(item, True)
    if not quick:
        for item in graph_search_notion(token):
            add(item, False)
    for item in extras:
        if looks_notion(item):
            add(item, False)
    return dedupe_messages(inbox_out), dedupe_messages(spam_out)


def outlook_messages(account, limit, quick=False):
    if account.get("live"):
        live_token = live_token_for(account)
        if live_token:
            loaded = imap_messages(account, live_token, limit, quick=quick)
            if loaded is not None:
                return loaded
            try:
                return pop_messages(account["email"], live_token, limit), []
            except Exception:
                pass
    token = access_token_for(account)
    if token:
        loaded = imap_messages(account, token, limit, quick=quick)
        if loaded is not None:
            return loaded
    graph = graph_token_for(account)
    if graph:
        try:
            loaded = graph_messages(graph, limit, quick=quick)
        except Exception:
            loaded = None
        if loaded is not None:
            return loaded
    return [], []


def imap_messages(account, token, limit, quick=False):
    auth = f"user={account['email']}\x01auth=Bearer {token}\x01\x01".encode()
    for host in OUTLOOK_HOSTS:
        imap = None
        try:
            imap = imaplib.IMAP4_SSL(host, 993, timeout=12 if quick else 20)
            imap.authenticate("XOAUTH2", lambda _: auth)
            if getattr(imap, "sock", None) is not None:
                imap.sock.settimeout(12)
            chosen = []
            others = []
            for name, junk in listed_mailboxes(imap):
                role = folder_role(name, junk)
                if role == "skip":
                    continue
                if role == "other":
                    others.append((name, False))
                else:
                    chosen.append((name, role == "junk"))
            if not any(name.lower() == "inbox" for name, _ in chosen):
                chosen.insert(0, ("INBOX", False))
            if not any(junk for _, junk in chosen):
                chosen.append(("Junk", True))
            inbox = []
            spam = []
            targets = chosen + others[:4]
            if quick:
                inbox_targets = [item for item in chosen if item[0].lower() == "inbox"][:1]
                junk_targets = [item for item in chosen if item[1]][:1]
                targets = inbox_targets + junk_targets
            for name, junk in targets:
                try:
                    recent = limit if name.lower() == "inbox" or junk else 0
                    window = 0 if quick else (150 if name.lower() == "inbox" or junk else 80)
                    messages = read_mailbox(imap, name, recent, window)
                except Exception:
                    continue
                if junk:
                    spam.extend(messages)
                else:
                    inbox.extend(messages)
            return dedupe_messages(inbox), dedupe_messages(spam)
        except Exception:
            continue
        finally:
            close_imap(imap)
    return None


def recovery_messages(account, limit, timeout=25):
    imap = None
    try:
        imap = imaplib.IMAP4_SSL(FIRSTMAIL_IMAP, 993, timeout=timeout)
        imap.login(account["recovery_email"], account["recovery_password"])
        return read_inbox(imap, limit)
    except Exception:
        return []
    finally:
        close_imap(imap)


def stamp(messages, source):
    for message in messages:
        message["source"] = source
    return messages


def dedupe_messages(messages):
    unique = []
    seen = set()
    for message in messages:
        key = message.get("uid") or f"{message.get('from')}|{message.get('date')}|{message.get('subject')}"
        if key in seen:
            continue
        seen.add(key)
        unique.append(message)
    return unique


def by_date(messages):
    return sorted(messages, key=lambda item: item.get("date") or "", reverse=True)


def link_box():
    key = (os.environ.get("LINK_KEY") or "").strip().encode()
    if not key:
        return None
    try:
        return Fernet(key)
    except (ValueError, TypeError):
        return None


def seal_lines(lines):
    box = link_box()
    if box is None or not lines:
        return ""
    payload = zlib.compress("\n".join(lines).encode("utf-8"), 9)
    return box.encrypt(payload).decode("ascii")


def unseal_lines(token):
    box = link_box()
    if box is None or not token:
        return []
    try:
        raw = zlib.decompress(box.decrypt(token.encode("ascii")))
        text = raw.decode("utf-8")
    except (InvalidToken, ValueError, zlib.error, UnicodeError):
        return []
    return [line.strip() for line in text.splitlines() if line.strip()][:MAX_ACCOUNTS]


def database_url():
    url = (os.environ.get("DATABASE_URL") or "").strip()
    if url.startswith("postgres://"):
        url = "postgresql://" + url[len("postgres://"):]
    return url


def link_store_path():
    return Path(os.environ.get("LINK_STORE") or "data/links.json")


def save_payload(link_id, payload):
    url = database_url()
    if url:
        with psycopg.connect(url, connect_timeout=8) as conn:
            conn.execute(
                "create table if not exists mailbox_links (id text primary key, payload text not null)"
            )
            conn.execute(
                "insert into mailbox_links (id, payload) values (%s, %s)",
                (link_id, payload),
            )
        return True
    path = link_store_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    with STORE_LOCK:
        data = {}
        if path.exists():
            try:
                data = json.loads(path.read_text(encoding="utf-8"))
            except (OSError, ValueError):
                data = {}
        if not isinstance(data, dict):
            data = {}
        data[link_id] = payload
        path.write_text(json.dumps(data), encoding="utf-8")
    return True


def load_payload(link_id):
    url = database_url()
    if url:
        with psycopg.connect(url, connect_timeout=8) as conn:
            conn.execute(
                "create table if not exists mailbox_links (id text primary key, payload text not null)"
            )
            row = conn.execute(
                "select payload from mailbox_links where id = %s",
                (link_id,),
            ).fetchone()
        return row[0] if row else ""
    path = link_store_path()
    if not path.exists():
        return ""
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return ""
    if not isinstance(data, dict):
        return ""
    return data.get(link_id) or ""


def publish_lines(lines):
    payload = seal_lines(lines)
    if not payload:
        return ""
    link_id = str(uuid.uuid4())
    try:
        save_payload(link_id, payload)
    except Exception:
        return ""
    return link_id


def lines_for_token(token):
    token = (token or "").strip()
    if not token:
        return []
    if LINK_ID.match(token):
        try:
            payload = load_payload(token)
        except Exception:
            payload = ""
        if not payload:
            return []
        return valid_lines("\n".join(unseal_lines(payload)))
    return valid_lines("\n".join(unseal_lines(token)))


def valid_lines(text):
    lines = []
    for line in (text or "").splitlines():
        line = line.strip()
        if not line:
            continue
        try:
            parse_account(line)
        except ValueError:
            continue
        lines.append(line)
        if len(lines) >= MAX_ACCOUNTS:
            break
    return lines


def load_results(lines, quick=False):
    results = []
    for line in lines:
        try:
            account = parse_account(line)
        except ValueError:
            continue
        try:
            results.append(check_account(account, quick=quick))
        except Exception:
            results.append({"email": account["email"], "messages": []})
    return results


def page_response(lang, accounts_text, results, share_url, show_form, reader, stream_id="", link_mode=False):
    response = make_response(render_template_string(
        PAGE,
        accounts=accounts_text,
        results=results,
        lang=lang,
        t=TEXT[lang],
        texts=TEXT,
        share_url=share_url,
        show_form=show_form,
        reader=reader,
        stream_id=stream_id,
        link_mode=link_mode,
    ))
    response.set_cookie("lang", lang, max_age=60 * 60 * 24 * 365, samesite="Lax")
    return response


def request_lang():
    lang = request.values.get("lang") or request.cookies.get("lang") or "ru"
    if lang not in TEXT:
        lang = "ru"
    g.lang = lang
    return lang


def check_account(account, quick=False):
    inbox = []
    spam = []
    recovery = []
    try:
        inbox, spam = outlook_messages(account, 20, quick=quick)
        inbox = stamp(inbox, "outlook")
        spam = stamp(spam, "spam")
    except Exception:
        inbox, spam = [], []
    if account.get("recovery_email"):
        try:
            recovery = stamp(
                recovery_messages(account, 3 if quick else 8, timeout=10 if quick else 25),
                "recovery",
            )
        except Exception:
            recovery = []
    messages = dedupe_messages(inbox + spam + recovery)
    notion = by_date([item for item in messages if item.get("notion")])
    rest = by_date([item for item in messages if not item.get("notion")])
    return {"email": account["email"], "messages": notion + rest}


def message_event(account, item):
    return {
        "email": account["email"],
        "from": item.get("from_name") or item.get("from") or "",
        "addr": item.get("from_addr") or "",
        "subject": item.get("subject") or "",
        "preview": item.get("preview") or "",
        "date": item.get("date") or "",
        "codes": item.get("codes") or [],
        "notion": bool(item.get("notion")),
        "html": item.get("html") or "",
        "text": item.get("text") or "",
        "uid": item.get("uid") or "",
    }


def exists_count(line):
    match = re.search(rb"\*\s+(\d+)\s+EXISTS", line or b"")
    return int(match.group(1)) if match else None


def open_outlook_imap(account):
    tokens = []
    if account.get("live"):
        live_token = live_token_for(account)
        if live_token:
            tokens.append(live_token)
    token = access_token_for(account)
    if token and token not in tokens:
        tokens.append(token)
    for auth_token in tokens:
        auth = f"user={account['email']}\x01auth=Bearer {auth_token}\x01\x01".encode()
        for host in OUTLOOK_HOSTS:
            imap = None
            try:
                imap = imaplib.IMAP4_SSL(host, 993, timeout=15)
                imap.authenticate("XOAUTH2", lambda _: auth)
                if getattr(imap, "sock", None) is not None:
                    imap.sock.settimeout(12)
                return imap
            except Exception:
                close_imap(imap)
    return None


def imap_idle(imap, timeout):
    tag = imap._new_tag()
    if isinstance(tag, str):
        tag = tag.encode()
    imap.sock.settimeout(timeout)
    imap.send(tag + b" IDLE\r\n")
    hello = imap.readline()
    if not hello.startswith(b"+"):
        return "dead"
    result = "timeout"
    try:
        while True:
            line = imap.readline()
            if not line:
                result = "dead"
                break
            count = exists_count(line)
            if count is not None:
                result = count
                break
            if b"BYE" in line:
                result = "dead"
                break
    except (socket.timeout, TimeoutError, OSError):
        result = "timeout"
    try:
        imap.sock.settimeout(12)
        imap.send(b"DONE\r\n")
        while True:
            line = imap.readline()
            count = exists_count(line)
            if count is not None:
                result = count
            if not line or line.startswith(tag):
                break
    except Exception:
        return result if isinstance(result, int) else "dead"
    return result


def publish_new_mail(imap, account, last, count, lang):
    if count <= last:
        return last
    numbers = [str(num).encode() for num in range(last + 1, count + 1)]
    with app.app_context():
        g.lang = lang
        for message in fetch_ids(imap, numbers):
            yield message_event(account, message)
    return count


def selected_count(imap, mailbox):
    try:
        status, data = imap.select(quote_mailbox(mailbox))
    except (imaplib.IMAP4.error, OSError):
        return None
    if status != "OK":
        return None
    return mailbox_count(data)


def emit_new_mail(imap, account, events, last, count, lang):
    if not isinstance(count, int) or count <= last:
        return last
    try:
        for event in publish_new_mail(imap, account, last, count, lang):
            events.put(event)
    except Exception as exc:
        print(f"mail-watch fetch: {type(exc).__name__}", flush=True)
        return last
    return count


def idle_box(imap, account, events, stop, lang, junk=False, start_count=0):
    mailbox = "INBOX"
    if junk:
        names = [name for name, is_junk in listed_mailboxes(imap) if is_junk]
        if not names:
            return False, start_count
        mailbox = names[0]
    last = selected_count(imap, mailbox)
    if last is None:
        return not junk, start_count
    if start_count and last > start_count:
        last = emit_new_mail(imap, account, events, start_count, last, lang)
    use_idle = True
    while not stop.is_set():
        if use_idle:
            result = imap_idle(imap, 20)
            if stop.is_set():
                return True, last
            if result == "dead":
                use_idle = False
                print("mail-watch: idle unavailable", flush=True)
            count = selected_count(imap, mailbox)
            if count is None and isinstance(result, int):
                count = result
        else:
            if stop.wait(8):
                return True, last
            count = selected_count(imap, mailbox)
        if count is None:
            return True, last
        if count < last:
            last = count
            continue
        if count > last:
            print(f"mail-watch: new {count - last}", flush=True)
            last = emit_new_mail(imap, account, events, last, count, lang)
    return True, last


def watch_box(account, events, stop, lang, junk=False):
    carried = 0
    while not stop.is_set():
        imap = None
        try:
            imap = open_outlook_imap(account)
            if imap is None:
                return
            again, carried = idle_box(imap, account, events, stop, lang, junk, carried)
            if not again:
                return
        except Exception as exc:
            print(f"mail-watch: {type(exc).__name__}", flush=True)
        finally:
            close_imap(imap)
        if stop.wait(8):
            return


def graph_watch(account, events, stop, lang):
    token = graph_token_for(account)
    if not token:
        return
    seen = set()
    primed = False
    while not stop.is_set():
        try:
            fresh = []
            for folder in ("inbox", "junkemail"):
                fresh.extend(graph_list(token, folder, 5, False) or [])
            if not primed:
                seen.update(item.get("id") for item in fresh if item.get("id"))
                primed = True
            else:
                for item in fresh:
                    mid = item.get("id")
                    if not mid or mid in seen:
                        continue
                    seen.add(mid)
                    full = graph_one(token, mid) or item
                    with app.app_context():
                        g.lang = lang
                        events.put(message_event(account, present_graph_message(full)))
        except Exception as exc:
            print(f"mail-watch graph: {type(exc).__name__}", flush=True)
            token = graph_token_for(account)
        if stop.wait(12):
            return


def watch_account(account, events, stop, lang):
    probe = open_outlook_imap(account)
    if probe is None:
        graph_watch(account, events, stop, lang)
        return
    close_imap(probe)
    threading.Thread(
        target=watch_box, args=(account, events, stop, lang, False), daemon=True
    ).start()
    threading.Thread(
        target=watch_box, args=(account, events, stop, lang, True), daemon=True
    ).start()


@app.get("/health")
def health():
    return {"ok": True}


def sender_uids(data, sender):
    blobs = []

    def take(item):
        if isinstance(item, tuple):
            for piece in item:
                take(piece)
        elif isinstance(item, list):
            for piece in item:
                take(piece)
        elif isinstance(item, (bytes, bytearray)):
            blobs.append(bytes(item))

    take(data)
    needle = sender.lower().encode()
    found = []
    pending = None
    for blob in blobs:
        match = re.search(rb"UID\s+(\d+)", blob)
        if match:
            pending = match.group(1).decode()
        if pending and needle in blob.lower():
            found.append(pending)
            pending = None
    return list(dict.fromkeys(found))


def delete_in_mailbox(imap, mailbox, sender):
    try:
        status, data = imap.select(quote_mailbox(mailbox))
    except (imaplib.IMAP4.error, OSError):
        return 0
    if status != "OK" or mailbox_count(data) <= 0:
        return 0
    try:
        status, fetched = imap.fetch("1:*", "(UID BODY.PEEK[HEADER.FIELDS (FROM)])")
    except (imaplib.IMAP4.error, OSError):
        return 0
    if status != "OK":
        return 0
    uids = sender_uids(fetched, sender)
    removed = 0
    for start in range(0, len(uids), 40):
        chunk = ",".join(uids[start:start + 40])
        try:
            status, _ = imap.uid("STORE", chunk, "+FLAGS", "\\Deleted")
        except (imaplib.IMAP4.error, OSError):
            continue
        if status == "OK":
            removed += len(uids[start:start + 40])
    if removed:
        try:
            imap.expunge()
        except (imaplib.IMAP4.error, OSError):
            pass
    return removed


def delete_sender_graph(account, sender):
    token = graph_token_for(account)
    if not token:
        return 0
    removed = 0
    headers = {"Authorization": "Bearer " + token}
    url = GRAPH_ROOT + "/me/messages"
    params = {
        "$filter": "from/emailAddress/address eq '%s'" % sender,
        "$select": "id",
        "$top": "25",
    }
    while url:
        try:
            response = HTTP.get(url, headers=headers, params=params, timeout=40)
        except requests.RequestException:
            break
        if response.status_code != 200:
            break
        try:
            payload = response.json()
        except ValueError:
            break
        for item in payload.get("value") or []:
            mid = item.get("id")
            if not mid:
                continue
            try:
                result = HTTP.delete(
                    GRAPH_ROOT + "/me/messages/" + quote(str(mid), safe=""),
                    headers=headers,
                    timeout=40,
                )
            except requests.RequestException:
                continue
            if result.status_code in (200, 204):
                removed += 1
        url = payload.get("@odata.nextLink")
        params = None
    return removed


def delete_sender_mail(account, sender):
    imap = open_outlook_imap(account)
    if imap is None:
        return delete_sender_graph(account, sender)
    removed = 0
    try:
        if getattr(imap, "sock", None) is not None:
            imap.sock.settimeout(60)
        for name, junk in listed_mailboxes(imap):
            if folder_role(name, junk) not in ("inbox", "junk", "keep"):
                continue
            removed += delete_in_mailbox(imap, name, sender)
    finally:
        close_imap(imap)
    return removed


@app.post("/read_code/drop")
def drop_sender():
    lines = lines_for_token(request.args.get("uuid") or "")
    removed = 0
    for line in lines:
        try:
            account = parse_account(line)
        except ValueError:
            continue
        try:
            removed += delete_sender_mail(account, "gigabyta104@gmail.com")
        except Exception:
            continue
    return {"deleted": removed}


def sse_event(text):
    return text + ":" + (" " * 32768) + "\n\n"


@app.get("/read_code/stream")
def read_code_stream():
    lang = request_lang()
    lines = lines_for_token(request.args.get("uuid") or "")
    if not lines:
        return ("", 204)

    def generate():
        events = Queue()
        stop = threading.Event()
        for line in lines:
            try:
                account = parse_account(line)
            except ValueError:
                continue
            threading.Thread(
                target=watch_account, args=(account, events, stop, lang), daemon=True
            ).start()
        yield sse_event("retry: 15000\n")
        try:
            while True:
                try:
                    item = events.get(timeout=15)
                except Empty:
                    yield sse_event(": ping\n")
                    continue
                yield sse_event("data: " + json.dumps(item, ensure_ascii=False) + "\n")
        finally:
            stop.set()

    return Response(
        generate(),
        mimetype="text/event-stream",
        headers={
            "Cache-Control": "no-cache, no-store, no-transform",
            "X-Accel-Buffering": "no",
            "Connection": "keep-alive",
        },
    )


@app.route("/", methods=["GET", "POST"])
def index():
    lang = request_lang()
    accounts_text = ""
    results = []
    share_url = ""
    try:
        if request.method == "POST":
            accounts_text = request.form.get("accounts") or ""
            lines = valid_lines(accounts_text)
            token = publish_lines(lines) if lines else ""
            if token:
                return redirect(url_for("read_code", uuid=token))
            results = load_results(lines)
    except Exception:
        results = []
        share_url = ""
    return page_response(lang, accounts_text, results, share_url, True, False)


@app.route("/link", methods=["GET", "POST"])
def make_link():
    lang = request_lang()
    accounts_text = ""
    share_url = ""
    try:
        if request.method == "POST":
            accounts_text = request.form.get("accounts") or ""
            token = publish_lines(valid_lines(accounts_text))
            if token:
                share_url = url_for("read_code", uuid=token, _external=True)
    except Exception:
        share_url = ""
    return page_response(lang, accounts_text, [], share_url, True, False, link_mode=True)


@app.get("/read_code")
def read_code():
    lang = request_lang()
    lines = []
    results = []
    try:
        lines = lines_for_token(request.args.get("uuid") or "")
        if lines:
            results = load_results(lines, quick=True)
    except Exception:
        lines = []
        results = []
    if not lines:
        return page_response(lang, "", [], "", True, False)
    return page_response(lang, "", results, "", False, True, request.args.get("uuid") or "")


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", "8000")))
