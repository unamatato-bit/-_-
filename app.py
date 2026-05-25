#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
АС «ПожРиск-Check» — Веб-интерфейс
====================================
Запуск: python app.py
Затем откройте браузер: http://localhost:5000
"""

import os
import sys
import json
import tempfile
import traceback
from pathlib import Path
from datetime import datetime

from flask import Flask, request, jsonify, send_file, send_from_directory
from flask import render_template_string

# Импортируем ядро чекера из того же каталога
sys.path.insert(0, os.path.dirname(__file__))
from checker import (
    DocumentParser, RuleEngine, ParsedReport,
    ReportFormatter, load_rules, SEVERITY_LABELS
)

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50 MB

RULES_DIR  = Path(__file__).parent / 'rules'
OUTPUT_DIR = Path(__file__).parent / 'output'
OUTPUT_DIR.mkdir(exist_ok=True)

RULES_OPTIONS = {
    'rules_1140_buildings.yaml': 'Здания Ф1–Ф4 — Приказ МЧС №1140',
}

# ─────────────────────────────────────────────────────────────────────────────
# HTML — одностраничное приложение
# ─────────────────────────────────────────────────────────────────────────────

HTML = r"""<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>ПожРиск-Check</title>
<style>
  :root {
    --bg:       #0f1117;
    --surface:  #1a1d27;
    --surface2: #222636;
    --border:   #2e3348;
    --accent:   #4f7cff;
    --accent2:  #38d9a9;
    --danger:   #ff5c5c;
    --warn:     #ffb347;
    --text:     #e8eaf0;
    --muted:    #7b82a0;
    --font:     'IBM Plex Sans', 'Segoe UI', system-ui, sans-serif;
    --mono:     'IBM Plex Mono', 'Courier New', monospace;
  }
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body { background: var(--bg); color: var(--text); font-family: var(--font);
         font-size: 14px; min-height: 100vh; }

  /* HEADER */
  .header { display: flex; align-items: center; gap: 14px;
            padding: 18px 32px; border-bottom: 1px solid var(--border); }
  .logo-mark { width: 36px; height: 36px; background: var(--accent);
               border-radius: 8px; display: flex; align-items: center;
               justify-content: center; font-size: 18px; flex-shrink: 0; }
  .logo-text { font-size: 17px; font-weight: 600; letter-spacing: -0.3px; }
  .logo-sub  { font-size: 11px; color: var(--muted); margin-top: 1px; }
  .header-right { margin-left: auto; font-size: 12px; color: var(--muted); }

  /* LAYOUT */
  .main { display: grid; grid-template-columns: 340px 1fr;
          gap: 0; min-height: calc(100vh - 65px); }
  .sidebar { border-right: 1px solid var(--border); padding: 24px 20px;
             display: flex; flex-direction: column; gap: 20px; }
  .content { padding: 24px 28px; overflow-y: auto; }

  /* SECTIONS */
  .sec-label { font-size: 10px; font-weight: 600; letter-spacing: 0.1em;
               color: var(--muted); text-transform: uppercase; margin-bottom: 10px; }

  /* DROP ZONE */
  .drop-zone { border: 1.5px dashed var(--border); border-radius: 12px;
               padding: 28px 16px; text-align: center; cursor: pointer;
               transition: all 0.2s; background: var(--surface); }
  .drop-zone:hover, .drop-zone.drag { border-color: var(--accent);
               background: rgba(79,124,255,0.07); }
  .drop-icon { font-size: 32px; margin-bottom: 10px; opacity: 0.5; }
  .drop-zone:hover .drop-icon, .drop-zone.drag .drop-icon { opacity: 1; }
  .drop-title { font-size: 13px; font-weight: 500; color: var(--text); }
  .drop-sub { font-size: 11px; color: var(--muted); margin-top: 4px; }
  #fileInput { display: none; }

  /* FILE LIST */
  .file-list { display: flex; flex-direction: column; gap: 6px; }
  .file-item { display: flex; align-items: center; gap: 8px;
               background: var(--surface); border: 1px solid var(--border);
               border-radius: 8px; padding: 8px 12px; }
  .file-ext { font-size: 10px; font-weight: 700; padding: 2px 6px;
              border-radius: 4px; flex-shrink: 0; }
  .ext-docx { background: #1a3a6b; color: #7eb8ff; }
  .ext-pdf  { background: #4a1515; color: #ff9090; }
  .file-name { flex: 1; font-size: 12px; font-weight: 500;
               white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
  .file-size { font-size: 11px; color: var(--muted); flex-shrink: 0; }
  .file-del  { cursor: pointer; color: var(--muted); font-size: 16px;
               padding: 0 2px; transition: color 0.15s; flex-shrink: 0; }
  .file-del:hover { color: var(--danger); }

  /* SETTINGS */
  .field { display: flex; flex-direction: column; gap: 5px; }
  .field label { font-size: 11px; color: var(--muted); font-weight: 500; }
  select, input[type=text] {
    background: var(--surface2); border: 1px solid var(--border);
    color: var(--text); border-radius: 7px; padding: 8px 10px;
    font-size: 12px; font-family: var(--font); width: 100%;
    outline: none; transition: border-color 0.15s; }
  select:focus, input:focus { border-color: var(--accent); }

  /* BUTTONS */
  .btn { border: none; border-radius: 8px; padding: 10px 20px;
         font-size: 13px; font-weight: 600; cursor: pointer;
         transition: all 0.15s; display: flex; align-items: center;
         gap: 8px; justify-content: center; width: 100%; }
  .btn-primary { background: var(--accent); color: #fff; }
  .btn-primary:hover { background: #6b8fff; transform: translateY(-1px); }
  .btn-primary:disabled { background: var(--surface2); color: var(--muted);
                           cursor: not-allowed; transform: none; }
  .btn-secondary { background: var(--surface2); color: var(--text);
                   border: 1px solid var(--border); }
  .btn-secondary:hover { border-color: var(--accent); color: var(--accent); }

  /* SPINNER */
  .spinner { width: 18px; height: 18px; border: 2px solid rgba(255,255,255,0.2);
             border-top-color: #fff; border-radius: 50%;
             animation: spin 0.7s linear infinite; }
  @keyframes spin { to { transform: rotate(360deg); } }

  /* STATS ROW */
  .stats-grid { display: grid; grid-template-columns: repeat(4,1fr); gap: 10px;
                margin-bottom: 20px; }
  .stat-card { background: var(--surface); border: 1px solid var(--border);
               border-radius: 10px; padding: 14px 16px; }
  .stat-val { font-size: 28px; font-weight: 700; line-height: 1; }
  .stat-lbl { font-size: 11px; color: var(--muted); margin-top: 4px; }
  .s-total .stat-val { color: var(--text); }
  .s-pass  .stat-val { color: var(--accent2); }
  .s-fail  .stat-val { color: var(--danger); }
  .s-warn  .stat-val { color: var(--warn); }

  /* PROGRESS */
  .prog-wrap { margin-bottom: 20px; }
  .prog-head { display: flex; justify-content: space-between;
               font-size: 12px; color: var(--muted); margin-bottom: 6px; }
  .prog-track { height: 5px; background: var(--surface2);
                border-radius: 99px; overflow: hidden; }
  .prog-fill { height: 100%; background: var(--accent2);
               border-radius: 99px; transition: width 0.6s ease; }

  /* FILTER BAR */
  .filter-bar { display: flex; gap: 6px; margin-bottom: 14px; flex-wrap: wrap; }
  .filter-btn { border: 1px solid var(--border); background: var(--surface);
                color: var(--muted); border-radius: 6px; padding: 4px 12px;
                font-size: 11px; cursor: pointer; transition: all 0.15s;
                font-weight: 500; }
  .filter-btn:hover { border-color: var(--accent); color: var(--text); }
  .filter-btn.active { background: var(--accent); border-color: var(--accent);
                       color: #fff; }

  /* RESULT ROWS */
  .result-table { display: flex; flex-direction: column; gap: 4px; }
  .rrow { display: grid; grid-template-columns: 20px 200px 1fr 90px;
          gap: 10px; align-items: start; padding: 10px 14px;
          border-radius: 8px; border: 1px solid transparent;
          font-size: 12px; transition: background 0.1s; }
  .rrow:hover { background: var(--surface2); }
  .rrow.r-critical { border-color: rgba(255,92,92,0.3);
                     background: rgba(255,92,92,0.05); }
  .rrow.r-major    { border-color: rgba(255,179,71,0.3);
                     background: rgba(255,179,71,0.04); }
  .rrow.r-pass     { border-color: rgba(56,217,169,0.2);
                     background: rgba(56,217,169,0.03); }
  .rrow.r-skip     { opacity: 0.45; }
  .rrow.hidden     { display: none; }
  .rrow-icon { font-size: 14px; padding-top: 1px; }
  .rrow.r-critical .rrow-icon { color: var(--danger); }
  .rrow.r-major    .rrow-icon { color: var(--warn); }
  .rrow.r-pass     .rrow-icon { color: var(--accent2); }
  .rrow.r-skip     .rrow-icon { color: var(--muted); }
  .rrow-id  { font-family: var(--mono); font-size: 11px; color: var(--muted);
              padding-top: 1px; word-break: break-all; }
  .rrow-desc { color: var(--text); line-height: 1.45; }
  .rrow-comment { font-size: 11px; color: var(--muted); margin-top: 3px; }
  .sev-badge { display: inline-block; font-size: 10px; font-weight: 600;
               padding: 2px 8px; border-radius: 99px; white-space: nowrap; }
  .sev-critical { background: rgba(255,92,92,0.15); color: #ff9090; }
  .sev-major    { background: rgba(255,179,71,0.15); color: #ffb347; }
  .sev-warning  { background: rgba(100,100,130,0.3); color: #9fa3c0; }
  .sev-pass     { background: rgba(56,217,169,0.12); color: var(--accent2); }
  .sev-skip     { background: rgba(100,100,130,0.2); color: var(--muted); }

  /* EMPTY / PLACEHOLDER */
  .placeholder { display: flex; flex-direction: column; align-items: center;
                 justify-content: center; height: 50vh; gap: 12px;
                 color: var(--muted); text-align: center; }
  .placeholder-icon { font-size: 48px; opacity: 0.2; }
  .placeholder-title { font-size: 15px; font-weight: 500; color: var(--text);
                        opacity: 0.4; }
  .placeholder-sub { font-size: 12px; max-width: 260px; line-height: 1.6; }

  /* DOWNLOAD BAR */
  .dl-bar { display: flex; gap: 8px; margin-bottom: 18px; }
  .dl-btn { display: flex; align-items: center; gap: 6px; padding: 7px 14px;
            border: 1px solid var(--border); border-radius: 7px;
            background: var(--surface); color: var(--text); font-size: 12px;
            cursor: pointer; text-decoration: none; transition: all 0.15s;
            font-weight: 500; }
  .dl-btn:hover { border-color: var(--accent); color: var(--accent); }

  /* META */
  .meta-row { display: flex; gap: 16px; flex-wrap: wrap;
              margin-bottom: 16px; font-size: 12px; color: var(--muted); }
  .meta-chip { background: var(--surface2); border: 1px solid var(--border);
               border-radius: 5px; padding: 3px 9px; color: var(--text); }
  .meta-chip.chip-info { background: rgba(79,124,255,0.1);
                          border-color: rgba(79,124,255,0.3); color: #8ab4ff; }

  /* ERROR BOX */
  .err-box { background: rgba(255,92,92,0.08); border: 1px solid rgba(255,92,92,0.3);
             border-radius: 10px; padding: 16px 18px; color: #ff9090;
             font-size: 13px; line-height: 1.6; }

  /* SCROLLBAR */
  ::-webkit-scrollbar { width: 5px; }
  ::-webkit-scrollbar-track { background: transparent; }
  ::-webkit-scrollbar-thumb { background: var(--border); border-radius: 99px; }
</style>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link href="https://fonts.googleapis.com/css2?family=IBM+Plex+Sans:wght@400;500;600&family=IBM+Plex+Mono&display=swap" rel="stylesheet">
</head>
<body>

<div class="header">
  <div class="logo-mark">🔥</div>
  <div>
    <div class="logo-text">ПожРиск-Check</div>
    <div class="logo-sub">Автоматизированная проверка отчётов по пожарному риску</div>
  </div>
  <div class="header-right">СП 505 · Приказ №1140 · ФЗ-123</div>
</div>

<div class="main">
  <!-- SIDEBAR -->
  <div class="sidebar">

    <div>
      <div class="sec-label">1. Загрузите отчёт</div>
      <div class="drop-zone" id="dropZone"
           onclick="document.getElementById('fileInput').click()"
           ondragover="onDrag(event,'over')"
           ondragleave="onDrag(event,'leave')"
           ondrop="onDrag(event,'drop')">
        <div class="drop-icon">📄</div>
        <div class="drop-title">Перетащите файл сюда</div>
        <div class="drop-sub">или нажмите для выбора · DOCX / PDF</div>
      </div>
      <input type="file" id="fileInput" accept=".docx,.pdf" onchange="addFiles(this.files)">
    </div>

    <div id="fileListWrap" style="display:none">
      <div class="sec-label">Файлы для проверки</div>
      <div class="file-list" id="fileList"></div>
    </div>

    <div>
      <div class="sec-label">2. Настройки</div>
      <div style="display:flex;flex-direction:column;gap:10px">
        <div class="field">
          <label>Набор правил</label>
          <select id="ruleSet">
            <option value="rules_1140_buildings.yaml">Здания Ф1–Ф4 · Приказ №1140</option>
          </select>
        </div>
      </div>
    </div>

    <div style="margin-top:auto;display:flex;flex-direction:column;gap:8px">
      <button class="btn btn-primary" id="runBtn" onclick="runCheck()" disabled>
        <span id="btnIcon">▶</span>
        <span id="btnText">Запустить проверку</span>
      </button>
      <button class="btn btn-secondary" id="clearBtn"
              onclick="clearAll()" style="display:none">
        ✕ Очистить
      </button>
    </div>

  </div>

  <!-- CONTENT -->
  <div class="content" id="content">
    <div class="placeholder">
      <div class="placeholder-icon">🔍</div>
      <div class="placeholder-title">Загрузите отчёт для проверки</div>
      <div class="placeholder-sub">Перетащите DOCX или PDF-файл в панель слева, выберите набор правил и нажмите «Запустить проверку»</div>
    </div>
  </div>
</div>

<script>
var files = [];
var lastResult = null;
var activeFilter = 'all';

function onDrag(e, type) {
  e.preventDefault();
  var z = document.getElementById('dropZone');
  if (type === 'over')  z.classList.add('drag');
  if (type === 'leave') z.classList.remove('drag');
  if (type === 'drop')  { z.classList.remove('drag'); addFiles(e.dataTransfer.files); }
}

function addFiles(flist) {
  for (var i = 0; i < flist.length; i++) {
    var f = flist[i];
    var ext = f.name.split('.').pop().toLowerCase();
    if (ext !== 'docx' && ext !== 'pdf') continue;
    if (!files.find(function(x){ return x.name === f.name; })) files.push(f);
  }
  renderFiles();
}

function renderFiles() {
  var list = document.getElementById('fileList');
  var wrap = document.getElementById('fileListWrap');
  list.innerHTML = '';
  wrap.style.display = files.length ? 'block' : 'none';
  files.forEach(function(f, i) {
    var ext  = f.name.split('.').pop().toLowerCase();
    var size = f.size > 1048576 ? (f.size/1048576).toFixed(1)+' МБ' : Math.round(f.size/1024)+' КБ';
    var d = document.createElement('div');
    d.className = 'file-item';
    d.innerHTML =
      '<span class="file-ext ext-'+ext+'">'+ext.toUpperCase()+'</span>' +
      '<span class="file-name" title="'+f.name+'">'+f.name+'</span>' +
      '<span class="file-size">'+size+'</span>' +
      '<span class="file-del" onclick="removeFile('+i+')">✕</span>';
    list.appendChild(d);
  });
  document.getElementById('runBtn').disabled = files.length === 0;
}

function removeFile(i) { files.splice(i, 1); renderFiles(); }

function clearAll() {
  files = []; lastResult = null;
  renderFiles();
  document.getElementById('clearBtn').style.display = 'none';
  document.getElementById('content').innerHTML =
    '<div class="placeholder">' +
    '<div class="placeholder-icon">🔍</div>' +
    '<div class="placeholder-title">Загрузите отчёт для проверки</div>' +
    '<div class="placeholder-sub">Перетащите DOCX или PDF-файл в панель слева, выберите набор правил и нажмите «Запустить проверку»</div>' +
    '</div>';
}

function runCheck() {
  if (files.length === 0) return;
  var btn = document.getElementById('runBtn');
  btn.disabled = true;
  document.getElementById('btnIcon').innerHTML = '<div class="spinner"></div>';
  document.getElementById('btnText').textContent = 'Проверяем...';
  document.getElementById('content').innerHTML =
    '<div class="placeholder"><div class="spinner" style="width:36px;height:36px;border-width:3px"></div>' +
    '<div class="placeholder-title" style="margin-top:16px">Анализируем отчёт...</div>' +
    '<div class="placeholder-sub">Проверяем '+files.length+' файл(ов) по 51 правилу</div></div>';

  var fd = new FormData();
  files.forEach(function(f){ fd.append('files', f); });
  fd.append('rules', document.getElementById('ruleSet').value);

  fetch('/check', { method: 'POST', body: fd })
    .then(function(r){ return r.json(); })
    .then(function(data) {
      lastResult = data;
      renderResults(data);
      btn.disabled = false;
      document.getElementById('btnIcon').textContent = '▶';
      document.getElementById('btnText').textContent = 'Запустить повторно';
      document.getElementById('clearBtn').style.display = 'flex';
    })
    .catch(function(err) {
      document.getElementById('content').innerHTML =
        '<div class="err-box">⚠ Ошибка при проверке: '+err.message+'<br>Убедитесь, что сервер запущен и файл не повреждён.</div>';
      btn.disabled = false;
      document.getElementById('btnIcon').textContent = '▶';
      document.getElementById('btnText').textContent = 'Запустить проверку';
    });
}

function renderResults(data) {
  if (data.error) {
    document.getElementById('content').innerHTML =
      '<div class="err-box">⚠ ' + data.error + '</div>';
    return;
  }

  var findings = data.findings;
  var total   = findings.filter(function(f){ return f.status !== 'SKIP'; }).length;
  var passes  = findings.filter(function(f){ return f.status === 'PASS'; }).length;
  var fails   = findings.filter(function(f){ return f.status === 'FAIL'; }).length;
  var warns   = findings.filter(function(f){ return f.status === 'WARNING'; }).length;
  var crits   = findings.filter(function(f){ return f.status==='FAIL' && f.severity==='critical'; }).length;
  var pct     = total > 0 ? Math.round(passes / total * 100) : 0;

  var html = '';

  // meta
  html += '<div class="meta-row">';
  html += '<span>Файл: <span class="meta-chip">'+data.filename+'</span></span>';
  if (data.func_classes && data.func_classes.length)
    html += '<span>ФПО: ' + data.func_classes.map(function(c){ return '<span class="meta-chip chip-info">'+c+'</span>'; }).join(' ') + '</span>';
  if (data.risk_values && data.risk_values.length)
    html += '<span>Q<sub>в</sub>: <span class="meta-chip chip-info">'+data.risk_values.join(', ')+'</span></span>';
  html += '</div>';

  // stats
  html += '<div class="stats-grid">';
  html += '<div class="stat-card s-total"><div class="stat-val">'+total+'</div><div class="stat-lbl">правил проверено</div></div>';
  html += '<div class="stat-card s-pass"><div class="stat-val">'+passes+'</div><div class="stat-lbl">пройдено</div></div>';
  html += '<div class="stat-card s-fail"><div class="stat-val">'+fails+'</div><div class="stat-lbl">ошибок</div></div>';
  html += '<div class="stat-card s-warn"><div class="stat-val">'+warns+'</div><div class="stat-lbl">предупреждений</div></div>';
  html += '</div>';

  // progress
  html += '<div class="prog-wrap">';
  html += '<div class="prog-head"><span>Выполнение требований</span><span>'+pct+'%</span></div>';
  html += '<div class="prog-track"><div class="prog-fill" style="width:'+pct+'%"></div></div>';
  html += '</div>';

  // download
  if (data.xlsx_path) {
    html += '<div class="dl-bar">';
    html += '<a class="dl-btn" href="/download?path='+encodeURIComponent(data.xlsx_path)+'">⬇ Скачать XLSX</a>';
    if (data.json_path)
      html += '<a class="dl-btn" href="/download?path='+encodeURIComponent(data.json_path)+'">⬇ Скачать JSON</a>';
    html += '</div>';
  }

  // filter bar
  html += '<div class="filter-bar">';
  html += '<button class="filter-btn active" data-f="all"    onclick="setFilter(this,\'all\')">Все ('+total+')</button>';
  html += '<button class="filter-btn"        data-f="fail"   onclick="setFilter(this,\'fail\')">Ошибки ('+fails+')</button>';
  html += '<button class="filter-btn"        data-f="crit"   onclick="setFilter(this,\'crit\')">Критичные ('+crits+')</button>';
  html += '<button class="filter-btn"        data-f="pass"   onclick="setFilter(this,\'pass\')">Пройдено ('+passes+')</button>';
  html += '</div>';

  // results table
  html += '<div class="result-table" id="resultTable">';
  findings.forEach(function(f) {
    var cls  = f.status === 'FAIL' ? (f.severity === 'critical' ? 'r-critical' : 'r-major')
             : f.status === 'PASS' ? 'r-pass'
             : f.status === 'SKIP' ? 'r-skip' : 'r-warn';
    var icon = f.status === 'FAIL' ? '✗' : f.status === 'PASS' ? '✓'
             : f.status === 'WARNING' ? '⚠' : '–';
    var sevLabel = f.status === 'PASS' ? 'OK'
                 : f.status === 'SKIP' ? 'н/п'
                 : f.status === 'WARNING' ? 'внимание'
                 : (f.severity === 'critical' ? 'критично'
                    : f.severity === 'major'  ? 'важно' : f.severity);
    var sevCls = f.status === 'PASS' ? 'sev-pass'
               : f.status === 'SKIP' ? 'sev-skip'
               : f.status === 'WARNING' ? 'sev-warning'
               : (f.severity === 'critical' ? 'sev-critical' : 'sev-major');
    var dfil = 'all';
    if (f.status === 'FAIL') dfil = f.severity === 'critical' ? 'crit fail' : 'fail';
    else if (f.status === 'PASS') dfil = 'pass';

    html += '<div class="rrow '+cls+'" data-filter="'+dfil+'">';
    html += '<div class="rrow-icon">'+icon+'</div>';
    html += '<div class="rrow-id">'+f.rule_id+'</div>';
    html += '<div><div class="rrow-desc">'+escHtml(f.description)+'</div>';
    if (f.comment) html += '<div class="rrow-comment">→ '+escHtml(f.comment)+'</div>';
    if (f.reference) html += '<div class="rrow-comment" style="opacity:0.6">📎 '+escHtml(f.reference)+'</div>';
    html += '</div>';
    html += '<div><span class="sev-badge '+sevCls+'">'+sevLabel+'</span></div>';
    html += '</div>';
  });
  html += '</div>';

  document.getElementById('content').innerHTML = html;
  activeFilter = 'all';
}

function setFilter(btn, f) {
  activeFilter = f;
  document.querySelectorAll('.filter-btn').forEach(function(b){ b.classList.remove('active'); });
  btn.classList.add('active');
  document.querySelectorAll('.rrow').forEach(function(row) {
    var df = row.getAttribute('data-filter') || '';
    var show = f === 'all' || df.split(' ').indexOf(f) !== -1;
    row.classList.toggle('hidden', !show);
  });
}

function escHtml(s) {
  return (s||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
}
</script>
</body>
</html>
"""

# ─────────────────────────────────────────────────────────────────────────────
# ROUTES
# ─────────────────────────────────────────────────────────────────────────────

@app.route('/')
def index():
    return render_template_string(HTML)


@app.route('/check', methods=['POST'])
def check():
    uploaded = request.files.getlist('files')
    rules_name = request.form.get('rules', 'rules_1140_buildings.yaml')

    if not uploaded:
        return jsonify({'error': 'Файл не выбран'}), 400

    rules_path = RULES_DIR / rules_name
    if not rules_path.exists():
        return jsonify({'error': f'Файл правил не найден: {rules_name}'}), 400

    results = []
    for upload in uploaded:
        suffix = Path(upload.filename).suffix.lower()
        if suffix not in ('.docx', '.pdf'):
            continue

        # Сохраняем во временный файл
        with tempfile.NamedTemporaryFile(suffix=suffix, delete=False) as tmp:
            upload.save(tmp.name)
            tmp_path = tmp.name

        try:
            rules_cfg = load_rules(str(rules_path))
            parser    = DocumentParser()
            report    = parser.parse(tmp_path)
            report.source_file = upload.filename

            engine   = RuleEngine(rules_cfg)
            findings = engine.run(report)

            # Сохраняем XLSX и JSON
            stem     = Path(upload.filename).stem
            ts       = datetime.now().strftime('%Y%m%d_%H%M%S')
            xlsx_out = str(OUTPUT_DIR / f'{stem}_{ts}.xlsx')
            json_out = str(OUTPUT_DIR / f'{stem}_{ts}.json')

            ReportFormatter.to_xlsx(findings, report, xlsx_out)
            ReportFormatter.to_json(findings, report, json_out)

            # Сериализуем findings
            f_list = []
            for f in findings:
                f_list.append({
                    'rule_id':     f.rule_id,
                    'group':       f.group,
                    'description': f.description,
                    'severity':    f.severity,
                    'status':      f.status,
                    'comment':     f.comment,
                    'excerpt':     f.excerpt,
                    'reference':   f.reference,
                })

            fails = [f for f in findings if f.status == 'FAIL']
            passes= [f for f in findings if f.status == 'PASS']

            results.append({
                'filename':    upload.filename,
                'func_classes': report.func_classes,
                'risk_values': [f'{v:.2e}' for v in report.risk_values],
                'findings':    f_list,
                'summary': {
                    'total':    len([x for x in findings if x.status != 'SKIP']),
                    'pass':     len(passes),
                    'fail':     len(fails),
                    'critical': len([x for x in fails if x.severity == 'critical']),
                    'warning':  len([f for f in findings if f.status == 'WARNING']),
                },
                'xlsx_path': xlsx_out,
                'json_path': json_out,
            })

        except Exception as e:
            results.append({
                'filename': upload.filename,
                'error': str(e) + '\n' + traceback.format_exc()
            })
        finally:
            try:
                os.unlink(tmp_path)
            except Exception:
                pass

    if not results:
        return jsonify({'error': 'Нет подходящих файлов (нужны .docx или .pdf)'}), 400

    # Если один файл — возвращаем напрямую
    if len(results) == 1:
        return jsonify(results[0])

    return jsonify({'batch': results})


@app.route('/download')
def download():
    path = request.args.get('path', '')
    p = Path(path)
    if not p.exists() or not str(p).startswith(str(OUTPUT_DIR)):
        return 'Файл не найден', 404
    return send_file(str(p), as_attachment=True, download_name=p.name)


if __name__ == '__main__':
    print()
    print('='*55)
    print('  АС «ПожРиск-Check» — Веб-интерфейс')
    print('='*55)
    print()
    print('  Откройте браузер и перейдите по адресу:')
    print()
    print('      http://localhost:5000')
    print()
    print('  Для остановки нажмите Ctrl+C')
    print('='*55)
    print()
    app.run(host='0.0.0.0', port=5000, debug=False)
