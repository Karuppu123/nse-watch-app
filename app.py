import os
import re
import csv
import io
import time
import logging
from concurrent.futures import ThreadPoolExecutor
import requests
from requests.adapters import HTTPAdapter
import openpyxl
from flask import Flask, render_template_string, jsonify, request

logging.basicConfig(level=logging.ERROR)
app = Flask(__name__)

SESSION = requests.Session()
SESSION.headers.update({
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
    "Accept-Language": "en-US,en;q=0.9",
})
ADAPTER = HTTPAdapter(pool_connections=30, pool_maxsize=30)
SESSION.mount("https://", ADAPTER)

CACHE = {}
ALL_NSE_CACHE = []
IGNORE_WORDS = {"SYMBOL", "SYMBOLS", "STOCK", "STOCKS", "TICKER", "NAME", "COMPANY", "SR", "NO", "S.NO", "SL"}

HTML_PAGE = """<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>NSE Live Watchlist</title>
    <link rel="manifest" href="/manifest.json">
    <style>
        body { font-family: system-ui, -apple-system, sans-serif; background: linear-gradient(135deg, #eef2ff 0%, #e0f2fe 100%); color: #1e293b; margin: 0; padding: 16px; min-height: 100vh; }
        .wrap { max-width: 980px; margin: 0 auto; }
        .card { background: #ffffff; border-radius: 14px; box-shadow: 0 2px 10px rgba(15,23,42,0.06); border: 1px solid #e2e8f0; padding: 16px; margin-bottom: 14px; }
        .top { display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 10px; }
        h1 { margin: 0; font-size: 22px; color: #3730a3; }
        #status { margin: 4px 0 0; font-size: 12px; color: #64748b; }
        .controls { display: flex; flex-wrap: wrap; gap: 6px; }
        input[type="text"] { padding: 8px 12px; border: 1px solid #cbd5e1; border-radius: 8px; font-size: 14px; width: 130px; }
        button { border: none; border-radius: 8px; padding: 8px 12px; font-size: 13px; font-weight: 600; cursor: pointer; }
        .btn-add { background: #4f46e5; color: #fff; }
        .btn-all { background: #059669; color: #fff; }
        .btn-xl { background: #0284c7; color: #fff; }
        .btn-na { background: #fef3c7; color: #b45309; border: 1px solid #fde68a; }
        .btn-ref { background: #f1f5f9; color: #334155; border: 1px solid #cbd5e1; }
        .btn-del { background: #e11d48; color: #fff; }
        .bar { display: flex; flex-wrap: wrap; justify-content: space-between; gap: 8px; margin-bottom: 12px; }
        .tab { background: #fff; color: #475569; border: 1px solid #cbd5e1; }
        .tab.active { background: #4f46e5; color: #fff; border-color: #4f46e5; }
        .tbl-wrap { background: #fff; border-radius: 14px; box-shadow: 0 2px 10px rgba(15,23,42,0.06); border: 1px solid #e2e8f0; overflow-x: auto; }
        table { width: 100%; border-collapse: collapse; font-size: 14px; white-space: nowrap; }
        th { background: #f8fafc; color: #64748b; font-size: 11px; text-transform: uppercase; padding: 12px; text-align: right; border-bottom: 1px solid #e2e8f0; }
        th:nth-child(1), th:nth-child(2), td:nth-child(1), td:nth-child(2) { text-align: left; }
        td { padding: 12px; text-align: right; border-bottom: 1px solid #f1f5f9; }
        tr:hover { background: #f8fafc; }
        .up { color: #059669; background: #ecfdf5; padding: 3px 8px; border-radius: 6px; font-weight: 600; font-size: 12px; }
        .dn { color: #e11d48; background: #fff1f2; padding: 3px 8px; border-radius: 6px; font-weight: 600; font-size: 12px; }
        .hidden { display: none; }
        .more-bar { text-align: center; padding: 14px; }
    </style>
</head>
<body>
<div class="wrap">
    <div class="card top">
        <div>
            <h1>NSE Live Watchlist</h1>
            <p id="status">Loading live prices...</p>
        </div>
        <div class="controls">
            <input id="symIn" type="text" placeholder="Add e.g. TCS" onkeydown="if(event.key==='Enter')addStock()">
            <button class="btn-add" onclick="addStock()">Add</button>
            <button class="btn-all" onclick="loadAllNSE()">Load All NSE</button>
            <input id="xlIn" type="file" accept=".xlsx,.xls" class="hidden" onchange="uploadExcel()">
            <button class="btn-xl" onclick="document.getElementById('xlIn').click()">Upload Excel</button>
            <button class="btn-na" onclick="cleanNA()">Clean N/A</button>
            <button class="btn-ref" onclick="resetList()">Reset Default</button>
            <button class="btn-ref" onclick="fetchPrices()">↻ Refresh</button>
        </div>
    </div>

    <div class="bar">
        <div class="controls">
            <input id="searchIn" type="text" placeholder="Search 3000+..." oninput="visibleLimit=200;render()">
            <button id="t-all" class="tab active" onclick="setTab('all')">All</button>
            <button id="t-gain" class="tab" onclick="setTab('gain')">▲ Gainers</button>
            <button id="t-loss" class="tab" onclick="setTab('loss')">▼ Losers</button>
            <button id="remBtn" class="btn-del hidden" onclick="removeSel()">Remove (<span id="selCnt">0</span>)</button>
        </div>
        <div class="controls">
            <button class="tab" onclick="setSort('symbol')">Sort A-Z</button>
            <button class="tab" onclick="setSort('pct_change')">Sort %</button>
            <button class="tab" onclick="setSort('price')">Sort Price</button>
        </div>
    </div>

    <div class="tbl-wrap">
        <table>
            <thead>
                <tr>
                    <th style="width:30px"><input id="selAll" type="checkbox" onchange="toggleAll(this)"></th>
                    <th>Symbol</th>
                    <th>Price (₹)</th>
                    <th>Day High</th>
                    <th>Day Low</th>
                    <th>Change</th>
                    <th style="text-align:center">Del</th>
                </tr>
            </thead>
            <tbody id="tbody"></tbody>
        </table>
        <div id="moreWrap" class="more-bar hidden">
            <button class="btn-ref" onclick="visibleLimit+=200;render()">Load More (+200)</button>
            <button class="btn-ref" onclick="visibleLimit=99999;render()">Show All (<span id="totMatch">0</span>)</button>
        </div>
    </div>
</div>
<script>
const DEFAULTS = ['RELIANCE','TCS','INFY','HDFCBANK','ICICIBANK','SBIN','BHARTIARTL','ITC','LT','TATAMOTORS'];
let list = JSON.parse(localStorage.getItem('nse_list')) || [...DEFAULTS];
let data = [], tab = 'all', sField = null, sDir = 'desc', sel = new Set(), busy = false, visibleLimit = 200;
const save = () => localStorage.setItem('nse_list', JSON.stringify(list));

function setTab(t) {
    tab = t; visibleLimit = 200;
    ['all','gain','loss'].forEach(k => document.getElementById('t-'+k).className = k===t ? 'tab active' : 'tab');
    render();
}
function setSort(f) { sDir = (sField===f && sDir==='desc') ? 'asc' : 'desc'; sField = f; visibleLimit = 200; render(); }
function toggleRow(s, cb) { cb.checked ? sel.add(s) : sel.delete(s); updSel(); }
function toggleAll(m) { document.querySelectorAll('.rcb').forEach(cb => { cb.checked = m.checked; m.checked ? sel.add(cb.dataset.s) : sel.delete(cb.dataset.s); }); updSel(); }
function updSel() { document.getElementById('selCnt').innerText = sel.size; document.getElementById('remBtn').classList.toggle('hidden', sel.size===0); }

function render() {
    const q = (document.getElementById('searchIn')?.value || '').trim().toUpperCase();
    let rows = [...data];
    if (q) rows = rows.filter(x => x.symbol.includes(q));
    if (tab==='gain') rows = rows.filter(x => x.price!=='N/A' && x.pct_change>0);
    if (tab==='loss') rows = rows.filter(x => x.price!=='N/A' && x.pct_change<0);
    if (sField) rows.sort((a,b) => sField==='symbol' ? (sDir==='asc'?a.symbol.localeCompare(b.symbol):b.symbol.localeCompare(a.symbol)) : (sDir==='desc'?(b[sField]==='N/A'?-999:b[sField])-(a[sField]==='N/A'?-999:a[sField]):(a[sField]==='N/A'?999:a[sField])-(b[sField]==='N/A'?999:b[sField])));
    
    const total = rows.length;
    const shown = rows.slice(0, visibleLimit);
    document.getElementById('totMatch').innerText = total;
    document.getElementById('moreWrap').classList.toggle('hidden', total <= visibleLimit);

    document.getElementById('tbody').innerHTML = shown.length ? shown.map(s => {
        const chk = `<td><input type="checkbox" class="rcb" data-s="${s.symbol}" ${sel.has(s.symbol)?'checked':''} onchange="toggleRow('${s.symbol}',this)"></td>`;
        const del = `<td style="text-align:center"><button style="background:none;color:#94a3b8" onclick="remOne('${s.symbol}')">✕</button></td>`;
        if (s.price==='N/A') return `<tr style="color:#94a3b8">${chk}<td><b>${s.symbol}</b></td><td>N/A</td><td>-</td><td>-</td><td>-</td>${del}</tr>`;
        const isUp = s.change >= 0, sg = isUp ? '+' : '';
        return `<tr>${chk}<td><b>${s.symbol}</b></td><td><b>₹${s.price.toFixed(2)}</b></td><td style="color:#059669">₹${s.day_high.toFixed(2)} (${s.high_pct}%)</td><td style="color:#e11d48">₹${s.day_low.toFixed(2)} (${s.low_pct}%)</td><td><span class="${isUp?'up':'dn'}">${sg}${s.change.toFixed(2)} (${sg}${s.pct_change}%)</span></td>${del}</tr>`;
    }).join('') : `<tr><td colspan="7" style="text-align:center;color:#94a3b8;padding:24px;">No stocks found.</td></tr>`;
}

async function fetchPrices() {
    if (busy || !list.length) return;
    busy = true;
    document.getElementById('status').innerText = `Updating ${list.length} NSE stocks...`;
    try {
        const chunks = [];
        for (let i = 0; i < list.length; i += 50) chunks.push(list.slice(i, i + 50));
        let results = [];
        for (const chunk of chunks) {
            const res = await fetch('/api/prices', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ symbols: chunk })
            });
