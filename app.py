"""
IACT Dhivehi Studio v2.5 — All-in-One Single-File PWA (Backend + Frontend + Gemini OCR + Mobile Install)

Install packages (1 line):
  pip install fastapi "uvicorn[standard]" python-multipart pymupdf python-docx httpx pillow pydantic

Run locally / Termux:
  python app.py
  Open: http://127.0.0.1:8000

Deploy on Render (single file, no Netlify/render.yaml needed):
  Build Command: pip install fastapi "uvicorn[standard]" python-multipart pymupdf python-docx httpx pillow pydantic
  Start Command: uvicorn app:app --host 0.0.0.0 --port $PORT
  Env Var (for OCR): GEMINI_API_KEY=<your-key>
"""

from fastapi import FastAPI, UploadFile, File, Query, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import HTMLResponse, JSONResponse, StreamingResponse, Response
from functools import lru_cache
from pydantic import BaseModel, Field
from typing import Literal
from urllib.parse import urlparse
import asyncio
import base64
import binascii
import io
import os
import re

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
import fitz  # PyMuPDF
import httpx
from PIL import Image, ImageDraw

app = FastAPI(title="IACT Dhivehi Studio Engine (All-in-One PWA)", version="2.5.0")

raw_origins = os.getenv("ALLOWED_ORIGINS", "*").strip()
allowed_origins = ["*"] if raw_origins == "*" else [o.strip() for o in raw_origins.split(",") if o.strip()]

app.add_middleware(
    CORSMiddleware,
    allow_origins=allowed_origins,
    allow_methods=["*"],
    allow_headers=["*"],
)

MAX_FILE_SIZE = 15 * 1024 * 1024
MAX_EXPORT_IMAGES = 15
MAX_TOTAL_IMAGE_BYTES = 20 * 1024 * 1024
CHUNK_SIZE = 64 * 1024

GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "").strip()
GEMINI_MODEL = os.getenv("GEMINI_MODEL", "gemini-2.5-flash").strip()

ALLOWED_IMAGE_HOSTS = {
    "upload.wikimedia.org",
    "commons.wikimedia.org",
}

ALLOWED_OCR_MIME = {
    "image/png",
    "image/jpeg",
    "image/jpg",
    "image/webp",
    "application/pdf",
}

DV_TO_EN_MAP = {
    "މޫދު": "maldives ocean beach",
    "ރުއް": "palm trees tropical",
    "މާ": "flowers nature",
    "ކޮފީ": "coffee cup aesthetic",
    "އޮފީސް": "modern office desk",
    "މިސްކިތް": "islamic architecture mosque",
    "ރަށް": "maldives island aerial",
    "ދިދަ": "maldives flag",
    "ބޯޓު": "maldives dhoni boat",
}

PWA_MANIFEST = {
    "name": "IACT ދިވެހި ސްޓޫޑިއޯ",
    "short_name": "IACT ސްޓޫޑިއޯ",
    "description": "ފޮޓޯ، ލިޔުން (PDF/Word)، އަދި ސްކޭން OCR އެއްތަނަކުން",
    "lang": "dv",
    "dir": "rtl",
    "start_url": "/",
    "scope": "/",
    "display": "standalone",
    "background_color": "#071F17",
    "theme_color": "#071F17",
    "orientation": "any",
    "icons": [
        {"src": "/icon-192.png", "sizes": "192x192", "type": "image/png", "purpose": "any maskable"},
        {"src": "/icon-512.png", "sizes": "512x512", "type": "image/png", "purpose": "any maskable"},
    ],
}

SW_JS = r"""const CACHE_NAME = "iact-dhivehi-studio-v2-5";
const APP_SHELL = ["/", "/manifest.json", "/icon-192.png", "/icon-512.png"];

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => cache.addAll(APP_SHELL)).catch(() => {})
  );
  self.skipWaiting();
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k)))
    )
  );
  self.clients.claim();
});

self.addEventListener("fetch", (event) => {
  const req = event.request;
  const url = new URL(req.url);

  // Never cache API calls or non-GET requests (Zero-Retention privacy)
  if (req.method !== "GET" || url.pathname.startsWith("/api/")) {
    return;
  }

  // Network-first for HTML shell, fallback to cache when offline
  event.respondWith(
    fetch(req)
      .then((res) => {
        if (res && res.status === 200 && url.origin === self.location.origin) {
          const copy = res.clone();
          caches.open(CACHE_NAME).then((cache) => cache.put(req, copy));
        }
        return res;
      })
      .catch(() => caches.match(req).then((cached) => cached || caches.match("/")))
  );
});"""

HTML_UI = r"""<!DOCTYPE html>
<html lang="dv" dir="rtl">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <meta name="theme-color" content="#071F17" />
  <meta name="mobile-web-app-capable" content="yes" />
  <meta name="apple-mobile-web-app-capable" content="yes" />
  <meta name="apple-mobile-web-app-status-bar-style" content="black-translucent" />
  <meta name="apple-mobile-web-app-title" content="IACT ސްޓޫޑިއޯ" />
  <link rel="manifest" href="/manifest.json" />
  <link rel="icon" type="image/png" sizes="192x192" href="/icon-192.png" />
  <link rel="apple-touch-icon" href="/icon-192.png" />
  <title>IACT ދިވެހި ސްޓޫޑިއޯ v2.5 (PWA)</title>
  <script src="https://cdn.tailwindcss.com"></script>
  <style>
    :root { --studio-font: system-ui, -apple-system, 'Faruma', 'MV Faseyha', 'MV Boli', sans-serif; }
    body { font-family: var(--studio-font); background: #071F17; color: #F8FAFC; }
    #docEditor { font-family: var(--studio-font); }
    .card { background: #0D2F24; border: 1px solid #1B4D3E; }
    .tab-active { background: #F59E0B; color: #020617; font-weight: 700; }
  </style>
</head>
<body class="min-h-screen p-3 md:p-6 pb-20 lg:pb-6">

  <!-- މަތީ ބާރ -->
  <header class="max-w-6xl mx-auto flex flex-wrap justify-between items-center gap-3 pb-4 border-b border-emerald-900">
    <div>
      <h1 class="text-xl md:text-2xl font-bold text-amber-400">IACT ދިވެހި ސްޓޫޑިއޯ <span class="text-xs text-emerald-300">v2.5</span></h1>
      <p class="text-xs text-emerald-200">ފޮޓޯ، ލިޔުން، ސްކޭން OCR، އަދި މޮބައިލް PWA އެޕް</p>
    </div>
    <div class="flex flex-wrap gap-2 text-xs md:text-sm">
      <button id="installBtn" onclick="installPWA()" class="hidden px-3 py-2 rounded-lg bg-amber-400 text-slate-950 font-bold hover:bg-amber-300">އެޕް އިންސްޓޯލްކުރޭ 📲</button>
      <button onclick="openCamera()" class="px-3 py-2 rounded-lg bg-amber-500 text-slate-950 font-semibold hover:bg-amber-400">ފޮޓޯ ނަގާ</button>
      <label class="px-3 py-2 rounded-lg bg-emerald-700 hover:bg-emerald-600 cursor-pointer">
        ފޮޓޯ ލާ
        <input type="file" accept="image/*" class="hidden" onchange="loadPhoto(event)" />
      </label>
      <label class="px-3 py-2 rounded-lg bg-emerald-800 hover:bg-emerald-700 cursor-pointer">
        PDF / Word ލާ
        <input type="file" accept=".pdf,.docx,.txt,.md,.csv" class="hidden" onchange="uploadDoc(event)" />
      </label>
      <label class="px-3 py-2 rounded-lg bg-orange-600 hover:bg-orange-500 font-semibold cursor-pointer">
        ސްކޭން OCR
        <input type="file" accept="image/*,.pdf" class="hidden" onchange="uploadOCR(event)" />
      </label>
    </div>
  </header>

  <!-- IACT ސާދާ ދިވެހި އަމުރު ބާރ -->
  <section class="max-w-6xl mx-auto mt-4 card rounded-2xl p-3 flex flex-col sm:flex-row gap-2">
    <input id="iactCommandInput" type="text" placeholder="IACT އަމުރު (މިސާލު: މޫދު ފޮޓޯ ހޯދާފައި އަލިކަން ރަނގަޅުކޮށް ލިޔުމަށް ލާ)" class="flex-1 px-3 py-2 rounded-lg bg-slate-950/70 border border-emerald-800 text-xs md:text-sm" />
    <button onclick="runIACTCommand()" class="px-4 py-2 rounded-lg bg-amber-500 text-slate-950 font-bold text-xs md:text-sm hover:bg-amber-400">IACT ހިންގާ</button>
  </section>

  <!-- ސްޓޭޓަސް / އެރަރ މެސެޖް ބާރ -->
  <div id="statusBanner" class="hidden max-w-6xl mx-auto mt-3 px-4 py-2.5 rounded-xl text-xs md:text-sm border"></div>

  <!-- މައިގަނޑު މަސައްކަތުގެ ޖާގަ -->
  <main class="max-w-6xl mx-auto flex flex-col lg:flex-row gap-6 mt-5">

    <!-- 1. ފޮޓޯ އެޑިޓްކުރާ ބައި -->
    <section id="panelPhoto" class="card rounded-2xl p-4 flex-1 flex flex-col gap-4">
      <div class="flex flex-wrap justify-between items-center gap-2">
        <h2 class="text-base font-bold text-amber-300">ފޮޓޯ ބަދަލުކުރާ ސްކްރީން</h2>
        <div class="flex flex-wrap gap-1.5">
          <button onclick="rotatePhoto()" class="text-xs px-2.5 py-1.5 rounded bg-emerald-900 hover:bg-emerald-800">↻ އަނބުރާލާ</button>
          <button onclick="extractTextFromCanvas()" class="text-xs px-2.5 py-1.5 rounded bg-orange-600 hover:bg-orange-500 font-semibold">ލިޔުން ނަގާ (OCR)</button>
          <button onclick="sendPhotoToDoc()" class="text-xs px-3 py-1.5 rounded bg-amber-500 text-slate-950 font-bold hover:bg-amber-400">ލިޔުމަށް ލާ ➔</button>
          <button onclick="downloadCanvas()" class="text-xs px-3 py-1.5 rounded bg-emerald-600 hover:bg-emerald-500">ފޮޓޯ ނެރޭ</button>
        </div>
      </div>

      <!-- ކެމެރާ ޕްރިވިއު -->
      <div id="cameraBox" class="hidden flex-col gap-2">
        <video id="video" autoplay playsinline class="w-full rounded-xl border border-amber-400"></video>
        <div class="flex gap-2">
          <button onclick="capturePhoto()" class="flex-1 py-2 rounded-lg bg-amber-500 text-slate-950 font-bold">ފޮޓޯ ކެޕްޗަރކުރޭ</button>
          <button onclick="closeCamera()" class="px-4 py-2 rounded-lg bg-red-700 text-white">ބަންދުކުރޭ</button>
        </div>
      </div>

      <!-- ފޮޓޯ ކެންވަސް -->
      <div class="bg-slate-950/60 rounded-xl p-2 flex items-center justify-center min-h-[240px]">
        <canvas id="photoCanvas" class="max-w-full rounded-lg"></canvas>
      </div>

      <!-- އަލިކަމާއި ކުލަ ކޮންޓްރޯލް -->
      <div class="grid grid-cols-2 gap-3 text-xs">
        <label class="flex flex-col gap-1">
          <span>އަލިކަން (Brightness)</span>
          <input id="brightness" type="range" min="50" max="150" value="100" oninput="scheduleFilterRender()" class="accent-amber-400" />
        </label>
        <label class="flex flex-col gap-1">
          <span>ކުލަ ގަދަކަން (Contrast)</span>
          <input id="contrast" type="range" min="50" max="150" value="100" oninput="scheduleFilterRender()" class="accent-amber-400" />
        </label>
      </div>
      <button onclick="resetFilters()" class="self-start text-xs text-emerald-300 underline">އަސްލު ކުލައަށް ރުޖޫޢަކުރޭ</button>

      <!-- އިންޓަނެޓުން ފޮޓޯ ހޯދުން -->
      <div class="pt-3 border-t border-emerald-900">
        <div class="flex gap-2">
          <input id="searchQuery" type="text" placeholder="އިންޓަނެޓުން ފޮޓޯ ހޯދާ (މިސާލު: މޫދު، މާ، ކޮފީ)" class="flex-1 px-3 py-2 rounded-lg bg-slate-950/70 border border-emerald-800 text-xs" />
          <button onclick="searchWebImages()" class="px-4 py-2 rounded-lg bg-amber-500 text-slate-950 font-semibold text-xs">ހޯދާ</button>
        </div>
        <div id="searchResults" class="grid grid-cols-4 gap-2 mt-3"></div>
      </div>
    </section>

    <!-- 2. ޑޮކިއުމަންޓް އެޑިޓްކުރާ ބައި -->
    <section id="panelDoc" class="card rounded-2xl p-4 flex-1 flex flex-col gap-3">
      <div class="flex flex-wrap justify-between items-center gap-2">
        <h2 class="text-base font-bold text-amber-300">ލިޔުން (PDF / Word)</h2>
        <div class="flex flex-wrap gap-1.5 text-xs">
          <select id="fontSelect" onchange="changeFont(this.value)" class="px-2 py-1.5 rounded bg-emerald-950 border border-emerald-700 text-amber-200 text-xs">
            <option value="system">ފޯނުގެ ފޮންޓް (އަސްލު)</option>
            <option value="Faruma">Faruma</option>
            <option value="MV Faseyha">MV Faseyha</option>
            <option value="MV Waheed">MV Waheed</option>
            <option value="MV Boli">MV Boli</option>
          </select>
          <label class="px-2.5 py-1.5 rounded bg-emerald-900 hover:bg-emerald-800 cursor-pointer" title="އަމިއްލަ ފޮންޓް ފައިލް ލާ">
            ފޮންޓް ލާ
            <input type="file" accept=".ttf,.otf,.woff,.woff2" class="hidden" onchange="loadCustomFont(event)" />
          </label>
          <button onclick="undoDoc()" class="px-2.5 py-1.5 rounded bg-emerald-900 hover:bg-emerald-800">↩ ފަހަތަށް</button>
          <button onclick="redoDoc()" class="px-2.5 py-1.5 rounded bg-emerald-900 hover:bg-emerald-800">↪ ކުރިއަށް</button>
          <button onclick="loadLetterTemplate()" class="px-2.5 py-1.5 rounded bg-emerald-800 hover:bg-emerald-700">ރަސްމީ ސިޓީ</button>
          <button onclick="openSignModal()" class="px-2.5 py-1.5 rounded bg-emerald-700 hover:bg-emerald-600">ސޮއިލާ ✍</button>
          <button onclick="exportWord()" class="px-2.5 py-1.5 rounded bg-blue-600 hover:bg-blue-500">Word</button>
          <button onclick="printDoc()" class="px-2.5 py-1.5 rounded bg-amber-500 text-slate-950 font-semibold">PDF</button>
        </div>
      </div>

      <div id="docEditor" contenteditable="true" oninput="onDocInput()" class="flex-1 min-h-[380px] p-4 rounded-xl bg-white text-slate-900 leading-8 outline-none shadow-inner overflow-y-auto" dir="rtl">
        <h2 style="font-size: 20px; font-weight: bold;">ބިސްމިﷲ އައްރަޙްމާނިއްރަޙީމް</h2>
        <p>މިތަނުގައި ސީދާ ދިވެހިން ލިޔެ، ނުވަތަ PDF/Word/ސްކޭން ފައިލެއް ލައިގެން ބަދަލުކުރެވޭނެއެވެ. ލިޔާ ކޮންމެ އެއްޗެއް އޮޓޮމެޓިކުން ރައްކާވާނެއެވެ.</p>
      </div>
      <div id="saveStatus" class="text-[11px] text-emerald-300 text-left">އޮޓޯ-ސޭވް: ތައްޔާރު</div>
    </section>

  </main>

  <!-- ޑިޖިޓަލް ސޮއި މޮޑަލް -->
  <div id="signModal" class="hidden fixed inset-0 bg-black/70 items-center justify-center p-4 z-50">
    <div class="card rounded-2xl p-4 w-full max-w-md flex flex-col gap-3">
      <h3 class="text-base font-bold text-amber-400">ސްކްރީނުގައި ސޮއިކުރޭ</h3>
      <canvas id="signCanvas" width="380" height="160" class="bg-white rounded-xl w-full touch-none cursor-crosshair"></canvas>
      <div class="flex justify-between gap-2 text-xs">
        <button onclick="clearSign()" class="px-3 py-2 rounded-lg bg-emerald-900">ފޮހެލާ</button>
        <div class="flex gap-2">
          <button onclick="closeSignModal()" class="px-3 py-2 rounded-lg bg-slate-700">ކެންސަލް</button>
          <button onclick="insertSignToDoc()" class="px-4 py-2 rounded-lg bg-amber-500 text-slate-950 font-bold">ލިޔުމަށް ލާ</button>
        </div>
      </div>
    </div>
  </div>

  <!-- ފޯނުގެ ތިރީ ޓެބް ބާރ -->
  <nav class="lg:hidden fixed bottom-0 inset-x-0 bg-[#071F17] border-t border-emerald-900 p-2 flex gap-2 z-40">
    <button id="tabPhoto" onclick="switchTab('photo')" class="flex-1 py-2 rounded-lg text-sm tab-active">ފޮޓޯ ސްކްރީން</button>
    <button id="tabDoc" onclick="switchTab('doc')" class="flex-1 py-2 rounded-lg text-sm bg-emerald-900">ލިޔުން ސްކްރީން</button>
  </nav>

  <script>
    const urlParams = new URLSearchParams(window.location.search);
    const API_BASE = (urlParams.get("api") || "").replace(/\/$/, "");

    const MAX_BYTES = 15 * 1024 * 1024;
    const MAX_CANVAS_DIM = 1400;

    const canvas = document.getElementById("photoCanvas");
    const ctx = canvas.getContext("2d");
    const docEditor = document.getElementById("docEditor");

    let activeImage = null;
    let rotationDeg = 0;
    let cameraStream = null;
    let activeMobileTab = "photo";
    let filterRafId = null;
    let deferredInstallPrompt = null;

    // PWA Service Worker & Install Prompt
    if ("serviceWorker" in navigator) {
      window.addEventListener("load", () => {
        navigator.serviceWorker.register("/sw.js").catch(() => {});
      });
    }

    window.addEventListener("beforeinstallprompt", (e) => {
      e.preventDefault();
      deferredInstallPrompt = e;
      document.getElementById("installBtn").classList.remove("hidden");
    });

    window.addEventListener("appinstalled", () => {
      deferredInstallPrompt = null;
      document.getElementById("installBtn").classList.add("hidden");
      showBanner("IACT ދިވެހި ސްޓޫޑިއޯ ފޯނަށް އިންސްޓޯލްކުރެވިއްޖެ ✓", "info");
    });

    async function installPWA() {
      if (!deferredInstallPrompt) return;
      deferredInstallPrompt.prompt();
      const choice = await deferredInstallPrompt.userChoice;
      if (choice.outcome === "accepted") {
        document.getElementById("installBtn").classList.add("hidden");
      }
      deferredInstallPrompt = null;
    }

    const docHistory = [];
    let historyIndex = -1;
    let historyTimer = null;

    function pushHistory(html) {
      if (historyIndex >= 0 && docHistory[historyIndex] === html) return;
      docHistory.splice(historyIndex + 1);
      docHistory.push(html);
      if (docHistory.length > 40) docHistory.shift();
      historyIndex = docHistory.length - 1;
    }

    function undoDoc() {
      if (historyIndex > 0) {
        historyIndex--;
        docEditor.innerHTML = sanitizeHTML(docHistory[historyIndex]);
        autoSave(false);
      }
    }

    function redoDoc() {
      if (historyIndex < docHistory.length - 1) {
        historyIndex++;
        docEditor.innerHTML = sanitizeHTML(docHistory[historyIndex]);
        autoSave(false);
      }
    }

    function sanitizeHTML(rawHtml) {
      const template = document.createElement("template");
      template.innerHTML = rawHtml;
      const blockedTags = ["SCRIPT", "IFRAME", "OBJECT", "EMBED", "LINK", "META", "STYLE"];
      template.content.querySelectorAll(blockedTags.join(",")).forEach(el => el.remove());
      template.content.querySelectorAll("*").forEach(el => {
        [...el.attributes].forEach(attr => {
          const name = attr.name.toLowerCase();
          const val = (attr.value || "").trim().toLowerCase();
          if (name.startsWith("on") || val.startsWith("javascript:")) {
            el.removeAttribute(attr.name);
          }
          if (el.tagName === "IMG" && name === "src" && !val.startsWith("data:image/")) {
            el.removeAttribute("src");
          }
        });
      });
      return template.innerHTML;
    }

    function showBanner(msg, type = "info") {
      const banner = document.getElementById("statusBanner");
      banner.classList.remove("hidden", "bg-red-950/80", "border-red-500", "text-red-200", "bg-emerald-950/80", "border-emerald-500", "text-emerald-200");
      if (type === "error") {
        banner.classList.add("bg-red-950/80", "border-red-500", "text-red-200");
      } else {
        banner.classList.add("bg-emerald-950/80", "border-emerald-500", "text-emerald-200");
      }
      banner.innerText = msg;
    }

    function applyResponsivePanels() {
      const pPhoto = document.getElementById("panelPhoto");
      const pDoc = document.getElementById("panelDoc");
      const tPhoto = document.getElementById("tabPhoto");
      const tDoc = document.getElementById("tabDoc");
      if (window.innerWidth >= 1024) {
        pPhoto.classList.remove("hidden");
        pDoc.classList.remove("hidden");
      } else {
        const showPhoto = activeMobileTab === "photo";
        pPhoto.classList.toggle("hidden", !showPhoto);
        pDoc.classList.toggle("hidden", showPhoto);
        tPhoto.classList.toggle("tab-active", showPhoto);
        tDoc.classList.toggle("tab-active", !showPhoto);
      }
    }

    let selectedWordFont = "Faruma";
    let customFontFaceCss = "";

    function changeFont(choice) {
      const root = document.documentElement;
      if (choice === "system") {
        root.style.setProperty("--studio-font", "system-ui, -apple-system, 'Faruma', 'MV Faseyha', 'MV Boli', sans-serif");
        selectedWordFont = "Faruma";
      } else {
        root.style.setProperty("--studio-font", `'${choice}', system-ui, -apple-system, 'Faruma', 'MV Boli', sans-serif`);
        selectedWordFont = choice;
      }
      try { localStorage.setItem("iact_font_choice", choice); } catch (e) {}
    }

    async function loadCustomFont(e) {
      const file = e.target.files[0];
      e.target.value = "";
      if (!file) return;
      try {
        const buf = await file.arrayBuffer();
        const fontName = "CustomDhivehiFont";
        const face = new FontFace(fontName, buf);
        await face.load();
        document.fonts.add(face);
        document.documentElement.style.setProperty("--studio-font", `'${fontName}', system-ui, sans-serif`);
        // Build data URL for PDF print window as well
        const reader = new FileReader();
        reader.onload = () => {
          customFontFaceCss = `@font-face { font-family: '${fontName}'; src: url('${reader.result}'); }`;
        };
        reader.readAsDataURL(file);
        showBanner(`އަމިއްލަ ފޮންޓް (${file.name}) ލޯޑުކުރެވިއްޖެ ✓`, "info");
      } catch (err) {
        showBanner("ފޮންޓް ފައިލް ލޯޑުކުރުމުގައި މައްސަލައެއް ދިމާވެއްޖެ.", "error");
      }
    }

    window.addEventListener("DOMContentLoaded", () => {
      const saved = localStorage.getItem("iact_saved_doc");
      if (saved) docEditor.innerHTML = sanitizeHTML(saved);
      const savedFont = localStorage.getItem("iact_font_choice");
      if (savedFont && document.getElementById("fontSelect")) {
        document.getElementById("fontSelect").value = savedFont;
        changeFont(savedFont);
      }
      pushHistory(docEditor.innerHTML);
      applyResponsivePanels();
    });

    window.addEventListener("resize", applyResponsivePanels);

    docEditor.addEventListener("paste", (e) => {
      e.preventDefault();
      const text = (e.clipboardData || window.clipboardData).getData("text/plain");
      document.execCommand("insertText", false, text);
    });

    function onDocInput() {
      clearTimeout(historyTimer);
      historyTimer = setTimeout(() => pushHistory(docEditor.innerHTML), 350);
      autoSave();
    }

    function autoSave(recordHistory = false) {
      if (recordHistory) pushHistory(docEditor.innerHTML);
      try {
        localStorage.setItem("iact_saved_doc", docEditor.innerHTML);
        document.getElementById("saveStatus").innerText = "އޮޓޯ-ސޭވް ކުރެވިއްޖެ ✓";
      } catch (err) {
        document.getElementById("saveStatus").innerText = "އޮޓޯ-ސޭވް ޖާގަ ފުރިއްޖެ (ފޮޓޯ ސައިޒް ބޮޑުވުމުން)";
      }
    }

    function switchTab(tab) {
      activeMobileTab = tab;
      applyResponsivePanels();
    }

    function getBoundedDimensions(w, h) {
      const scale = Math.min(1, MAX_CANVAS_DIM / Math.max(w, h, 1));
      return { width: Math.round(w * scale), height: Math.round(h * scale) };
    }

    function renderImage(img) {
      activeImage = img;
      rotationDeg = 0;
      applyFilters();
    }

    function scheduleFilterRender() {
      if (filterRafId) cancelAnimationFrame(filterRafId);
      filterRafId = requestAnimationFrame(() => {
        applyFilters();
        filterRafId = null;
      });
    }

    function applyFilters() {
      if (!activeImage) return;
      const b = document.getElementById("brightness").value;
      const c = document.getElementById("contrast").value;
      const dims = getBoundedDimensions(activeImage.naturalWidth || activeImage.width || 600, activeImage.naturalHeight || activeImage.height || 400);
      const swap = rotationDeg % 180 !== 0;

      canvas.width = swap ? dims.height : dims.width;
      canvas.height = swap ? dims.width : dims.height;

      ctx.save();
      ctx.clearRect(0, 0, canvas.width, canvas.height);
      ctx.filter = `brightness(${b}%) contrast(${c}%)`;
      ctx.translate(canvas.width / 2, canvas.height / 2);
      ctx.rotate((rotationDeg * Math.PI) / 180);
      ctx.drawImage(activeImage, -dims.width / 2, -dims.height / 2, dims.width, dims.height);
      ctx.restore();
    }

    function rotatePhoto() {
      if (!activeImage) return showBanner("ފުރަތަމަ ފޮޓޯއެއް ލާ ނުވަތަ ނަގާ!", "error");
      rotationDeg = (rotationDeg + 90) % 360;
      applyFilters();
    }

    function resetFilters() {
      document.getElementById("brightness").value = 100;
      document.getElementById("contrast").value = 100;
      rotationDeg = 0;
      applyFilters();
    }

    function loadPhoto(e) {
      const file = e.target.files[0];
      e.target.value = "";
      if (!file) return;
      if (file.size > MAX_BYTES) {
        return showBanner("ފޮޓޯ 15MB އަށްވުރެ ބޮޑު. ކުޑަ ފޮޓޯއެއް ލާ.", "error");
      }
      const objectUrl = URL.createObjectURL(file);
      const img = new Image();
      img.onload = () => {
        renderImage(img);
        URL.revokeObjectURL(objectUrl);
        showBanner("ފޮޓޯ ލޯޑުކުރެވިއްޖެ.", "info");
      };
      img.onerror = () => {
        URL.revokeObjectURL(objectUrl);
        showBanner("ފޮޓޯ ހުޅުވުމުގައި މައްސަލައެއް ދިމާވެއްޖެ.", "error");
      };
      img.src = objectUrl;
    }

    function appendExtractedTextToDoc(text) {
      const lines = text.split(/\n+/).map(l => l.trim()).filter(Boolean);
      if (!lines.length) {
        return showBanner("ފޮޓޯ ނުވަތަ ސްކޭނުން ލިޔުމެއް ނުފެނުނު.", "info");
      }
      lines.forEach(line => {
        const p = document.createElement("p");
        p.textContent = line;
        docEditor.appendChild(p);
      });
      autoSave(true);
      showBanner("OCR އިން ލިޔުން ނަގައި ލިޔުމުގެ ތެރެއަށް ލެވިއްޖެ ✓", "info");
      if (window.innerWidth < 1024) switchTab("doc");
    }

    async function extractTextFromCanvas() {
      if (!activeImage) return showBanner("ފުރަތަމަ ފޮޓޯއެއް ނަގާ ނުވަތަ ލާ!", "error");
      showBanner("Gemini Vision OCR އިން ތާނަ/އިނގިރޭސި ލިޔުން ކިޔަމުން އެބަދޭ...", "info");
      try {
        const dataUrl = canvas.toDataURL("image/jpeg", 0.9);
        const res = await fetch(`${API_BASE}/api/ocr-canvas`, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ data_url: dataUrl })
        });
        const data = await res.json();
        if (!res.ok) return showBanner(data.detail || "OCR ގައި މައްސަލައެއް ދިމާވެއްޖެ.", "error");
        appendExtractedTextToDoc(data.text || "");
      } catch (err) {
        showBanner("ސާވަރާ ގުޅުމުގައި މައްސަލައެއް ދިމާވެއްޖެ.", "error");
      }
    }

    async function uploadOCR(e) {
      const file = e.target.files[0];
      e.target.value = "";
      if (!file) return;
      if (file.size > MAX_BYTES) return showBanner("ފައިލް 15MB އަށްވުރެ ބޮޑު.", "error");
      showBanner("ސްކޭން ފައިލުން OCR ލިޔުން ނަގަމުން އެބަދޭ...", "info");
      try {
        const formData = new FormData();
        formData.append("file", file);
        const res = await fetch(`${API_BASE}/api/ocr`, { method: "POST", body: formData });
        const data = await res.json();
        if (!res.ok) return showBanner(data.detail || "OCR ގައި މައްސަލައެއް ދިމާވެއްޖެ.", "error");
        docEditor.innerHTML = "";
        appendExtractedTextToDoc(data.text || "");
      } catch (err) {
        showBanner("ސާވަރާ ގުޅުމުގައި މައްސަލައެއް ދިމާވެއްޖެ.", "error");
      }
    }

    function sendPhotoToDoc() {
      if (!activeImage) {
        return showBanner("ފުރަތަމަ ފޮޓޯއެއް ލާ ނުވަތަ ނަގާ!", "error");
      }
      const dataUrl = canvas.toDataURL("image/jpeg", 0.85);
      const wrapper = document.createElement("div");
      wrapper.style.textAlign = "center";
      wrapper.style.margin = "12px 0";
      const img = document.createElement("img");
      img.src = dataUrl;
      img.dataset.kind = "image";
      img.style.maxWidth = "100%";
      img.style.maxHeight = "320px";
      img.style.borderRadius = "8px";
      wrapper.appendChild(img);
      docEditor.appendChild(wrapper);
      autoSave(true);
      showBanner("ފޮޓޯ ލިޔުމުގެ ތެރެއަށް ލެވިއްޖެ.", "info");
      if (window.innerWidth < 1024) switchTab("doc");
    }

    async function openCamera() {
      try {
        const box = document.getElementById("cameraBox");
        const video = document.getElementById("video");
        box.classList.remove("hidden");
        box.classList.add("flex");
        cameraStream = await navigator.mediaDevices.getUserMedia({ video: { facingMode: "environment" } });
        video.srcObject = cameraStream;
      } catch (err) {
        closeCamera();
        showBanner("ކެމެރާ ހުޅުވޭނެ ގޮތެއް ނުވި. ކެމެރާ ހުއްދަ ދީފައި އަލުން މަސައްކަތްކުރޭ.", "error");
      }
    }

    function closeCamera() {
      if (cameraStream) {
        cameraStream.getTracks().forEach(t => t.stop());
        cameraStream = null;
      }
      document.getElementById("cameraBox").classList.add("hidden");
      document.getElementById("cameraBox").classList.remove("flex");
    }

    function capturePhoto() {
      const video = document.getElementById("video");
      if (!video.videoWidth || !video.videoHeight) {
        return showBanner("ކެމެރާ އަދި ތައްޔާރެއް ނުވޭ.", "error");
      }
      const dims = getBoundedDimensions(video.videoWidth, video.videoHeight);
      const temp = document.createElement("canvas");
      temp.width = dims.width;
      temp.height = dims.height;
      temp.getContext("2d").drawImage(video, 0, 0, dims.width, dims.height);
      const img = new Image();
      img.onload = () => {
        renderImage(img);
        showBanner("ކެމެރާއިން ފޮޓޯ ނެގިއްޖެ. ލިޔުން ނަގަން 'ލިޔުން ނަގާ (OCR)' ފިތާލާ.", "info");
      };
      img.src = temp.toDataURL("image/jpeg", 0.9);
      closeCamera();
    }

    async function uploadDoc(e) {
      const file = e.target.files[0];
      e.target.value = "";
      if (!file) return;
      if (file.size > MAX_BYTES) {
        return showBanner("ފައިލް 15MB އަށްވުރެ ބޮޑު.", "error");
      }
      showBanner("ފައިލް ކިޔަމުން އެބަދޭ...", "info");
      try {
        const formData = new FormData();
        formData.append("file", file);
        const res = await fetch(`${API_BASE}/api/ingest-document`, { method: "POST", body: formData });
        const data = await res.json();
        if (res.ok && data.status === "ok") {
          docEditor.innerHTML = "";
          data.blocks.forEach(b => {
            b.text.split(/\n+/).forEach(line => {
              const trimmed = line.trim();
              if (!trimmed) return;
              const p = document.createElement("p");
              p.textContent = trimmed;
              docEditor.appendChild(p);
            });
          });
          autoSave(true);
          const extra = data.ocr_used ? " (ސްކޭން OCR މެދުވެރިކޮށް)" : "";
          showBanner(`ފައިލް ކާމިޔާބުކަމާއެކު ލޯޑުކުރެވިއްޖެ${extra}.`, "info");
          if (window.innerWidth < 1024) switchTab("doc");
        } else {
          showBanner(data.detail || data.message || "ފައިލް ލޯޑެއް ނުކުރެވުނު.", "error");
        }
      } catch (err) {
        showBanner("ސާވަރާ ގުޅުމުގައި މައްސަލައެއް ދިމާވެއްޖެ.", "error");
      }
    }

    async function searchWebImages(overrideQuery = null) {
      const q = (overrideQuery ?? document.getElementById("searchQuery").value).trim();
      if (!q) return showBanner("ހޯދަން ބޭނުންވާ ބަހެއް ލިޔޭ.", "error");
      document.getElementById("searchQuery").value = q;
      showBanner("ފޮޓޯ ހޯދަމުން އެބަދޭ...", "info");
      try {
        const res = await fetch(`${API_BASE}/api/search-images?q=${encodeURIComponent(q)}`);
        const data = await res.json();
        if (!res.ok || data.status !== "ok") {
          return showBanner(data.detail || "ފޮޓޯ ހޯދުމުގައި މައްސަލައެއް ދިމާވެއްޖެ.", "error");
        }
        const box = document.getElementById("searchResults");
        box.innerHTML = "";
        if (!data.results.length) {
          return showBanner("އެ ބަހުން ފޮޓޯއެއް ނުފެނުނު.", "info");
        }
        data.results.forEach(item => {
          const imgEl = document.createElement("img");
          imgEl.src = item.thumb;
          imgEl.alt = q;
          imgEl.className = "w-full h-16 object-cover rounded cursor-pointer border border-emerald-700 hover:border-amber-400";
          imgEl.onclick = () => {
            const img = new Image();
            img.onload = () => {
              renderImage(img);
              showBanner("ފޮޓޯ ސްކްރީނަށް ގެނެވިއްޖެ.", "info");
            };
            img.onerror = () => showBanner("ފޮޓޯ ލޯޑެއް ނުކުރެވުނު.", "error");
            img.src = `${API_BASE}/api/proxy-image?url=${encodeURIComponent(item.thumb)}`;
          };
          box.appendChild(imgEl);
        });
        showBanner("ފޮޓޯތައް ފެނިއްޖެ. އެޑިޓްކުރަން ފޮޓޯއަކަށް ފިތާލާ.", "info");
      } catch (err) {
        showBanner("ސާވަރާ ގުޅުމުގައި މައްސަލައެއް ދިމާވެއްޖެ.", "error");
      }
    }

    async function runIACTCommand() {
      const cmd = document.getElementById("iactCommandInput").value.trim();
      if (!cmd) return showBanner("IACT އަމުރެއް ލިޔޭ.", "error");
      showBanner("IACT އަމުރު ދެނެގަންނަނީ...", "info");
      try {
        const res = await fetch(`${API_BASE}/api/iact/plan`, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ command_dv: cmd })
        });
        const plan = await res.json();
        if (!res.ok || !plan.matched) {
          return showBanner("ތިޔަ އަމުރާ ގުޅޭ ޢަމަލެއް ނުފެނުނު. (މިސާލު: މޫދު، އަލިކަން، ލިޔުން ނަގާ، ރަސްމީ ސިޓީ، Word، PDF)", "info");
        }
        for (const action of plan.actions) {
          if (action.module === "image_search") {
            await searchWebImages(action.query_dv);
          } else if (action.module === "photo_engine" && action.op === "filter") {
            document.getElementById("brightness").value = action.brightness;
            document.getElementById("contrast").value = action.contrast;
            applyFilters();
          } else if (action.module === "ocr_engine" && action.op === "ocr_canvas") {
            await extractTextFromCanvas();
          } else if (action.module === "doc_engine" && action.op === "load_template") {
            loadLetterTemplate();
          } else if (action.module === "bridge" && action.op === "send_photo_to_doc") {
            if (activeImage) sendPhotoToDoc();
          } else if (action.module === "exporter" && action.op === "export_pdf") {
            printDoc();
          } else if (action.module === "exporter" && action.op === "export_docx") {
            await exportWord();
          }
        }
        showBanner("IACT އަމުރު ތަންފީޛުކުރެވިއްޖެ ✓", "info");
      } catch (err) {
        showBanner("IACT ސާވަރާ ގުޅުމުގައި މައްސަލައެއް ދިމާވެއްޖެ.", "error");
      }
    }

    function loadLetterTemplate() {
      docEditor.innerHTML = `
        <h2 style="text-align:center; font-size:18px; font-weight:bold;">ބިސްމިﷲ އައްރަޙްމާނިއްރަޙީމް</h2>
        <p style="text-align:left;">ތާރީޚު: ${new Date().toLocaleDateString('en-GB')}</p>
        <p><strong>އިޙްތިރާމް ޤަބޫލުކުރެއްވުން އެދެމެވެ.</strong></p>
        <p>މި ސިޓީއަކީ [މަޢުޟޫޢު މިތަނުގައި ލިޔޭ] އާ ގުޅޭގޮތުން ފޮނުވާ ސިޓީއެކެވެ.</p>
        <p>ވީމާ، މިކަމުގައި ތިޔަ ފަރާތުގެ އެހީތެރިކަން ލިބޭނެކަމަށް އުންމީދުކުރަމެވެ.</p>
        <p><strong>އިޙްތިރާމް ޤަބޫލުކުރެއްވުން އެދި،</strong><br>[ނަން]<br>[ފޯނު ނަންބަރު]</p>
      `;
      autoSave(true);
      showBanner("ރަސްމީ ސިޓީ ޓެމްޕްލޭޓް ލޯޑުކުރެވިއްޖެ.", "info");
    }

    const signCanvas = document.getElementById("signCanvas");
    const sCtx = signCanvas.getContext("2d");
    let signing = false;
    let hasSigned = false;

    function initSignCanvas() {
      const dpr = Math.min(window.devicePixelRatio || 1, 2);
      signCanvas.width = 380 * dpr;
      signCanvas.height = 160 * dpr;
      sCtx.setTransform(dpr, 0, 0, dpr, 0, 0);
      sCtx.lineWidth = 2.5;
      sCtx.lineCap = "round";
      sCtx.strokeStyle = "#0F172A";
      hasSigned = false;
    }

    function getPos(e) {
      const rect = signCanvas.getBoundingClientRect();
      const t = e.touches ? e.touches[0] : e;
      return { x: ((t.clientX - rect.left) / rect.width) * 380, y: ((t.clientY - rect.top) / rect.height) * 160 };
    }
    ["mousedown", "touchstart"].forEach(ev => signCanvas.addEventListener(ev, e => {
      signing = true; hasSigned = true;
      const p = getPos(e); sCtx.beginPath(); sCtx.moveTo(p.x, p.y);
    }));
    ["mousemove", "touchmove"].forEach(ev => signCanvas.addEventListener(ev, e => {
      if (!signing) return; e.preventDefault();
      const p = getPos(e); sCtx.lineTo(p.x, p.y); sCtx.stroke();
    }));
    ["mouseup", "touchend"].forEach(ev => signCanvas.addEventListener(ev, () => signing = false));

    function openSignModal() {
      initSignCanvas();
      document.getElementById("signModal").classList.replace("hidden", "flex");
    }
    function closeSignModal() { document.getElementById("signModal").classList.replace("flex", "hidden"); }
    function clearSign() { initSignCanvas(); }
    function insertSignToDoc() {
      if (!hasSigned) return showBanner("ފުރަތަމަ ސްކްރީނުގައި ސޮއިކުރޭ!", "error");
      const sigUrl = signCanvas.toDataURL("image/png");
      const wrapper = document.createElement("div");
      wrapper.style.marginTop = "12px";
      const img = document.createElement("img");
      img.src = sigUrl;
      img.alt = "Signature";
      img.dataset.kind = "signature";
      img.style.height = "64px";
      wrapper.appendChild(img);
      docEditor.appendChild(wrapper);
      autoSave(true);
      closeSignModal();
      clearSign();
      showBanner("ސޮއި ލިޔުމުގެ ތެރެއަށް ލެވިއްޖެ.", "info");
    }

    function downloadCanvas() {
      if (!activeImage) return showBanner("ޑައުންލޯޑްކުރާނެ ފޮޓޯއެއް ނެތް.", "error");
      const link = document.createElement("a");
      link.download = "iact-photo.png";
      link.href = canvas.toDataURL("image/png");
      link.click();
    }

    function extractOrderedBlocks() {
      const blocks = [];
      function walk(node) {
        if (node.nodeType === Node.TEXT_NODE) {
          const t = node.textContent.trim();
          if (t) blocks.push({ type: "paragraph", content: t });
          return;
        }
        if (node.nodeType !== Node.ELEMENT_NODE) return;
        const tag = node.tagName;
        if (tag === "IMG") {
          if (node.src && node.src.startsWith("data:image/")) {
            const kind = node.dataset.kind === "signature" || node.alt === "Signature" ? "signature" : "image";
            blocks.push({ type: kind, content: node.src });
          }
          return;
        }
        if (/^H[1-6]$/.test(tag)) {
          const t = node.innerText.trim();
          if (t) blocks.push({ type: "heading", content: t });
          return;
        }
        if (tag === "P" || tag === "LI") {
          const hasImg = node.querySelector("img");
          if (!hasImg) {
            const t = node.innerText.trim();
            if (t) blocks.push({ type: "paragraph", content: t });
            return;
          }
        }
        node.childNodes.forEach(walk);
      }
      docEditor.childNodes.forEach(walk);
      return blocks;
    }

    async function exportWord() {
      const blocks = extractOrderedBlocks();
      if (!blocks.length) return showBanner("ނެރޭނެ ލިޔުމެއް ނެތް.", "error");
      showBanner("Word (.docx) ފައިލް ތައްޔާރުކުރަމުން އެބަދޭ...", "info");
      try {
        const res = await fetch(`${API_BASE}/api/export-docx`, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ title: "IACT-Dhivehi-Doc", font_name: selectedWordFont, blocks })
        });
        if (!res.ok) {
          const errData = await res.json().catch(() => ({}));
          return showBanner(errData.detail || "Word ފައިލް ހެދުމުގައި މައްސަލައެއް ދިމާވެއްޖެ.", "error");
        }
        const blob = await res.blob();
        const blobUrl = URL.createObjectURL(blob);
        const link = document.createElement("a");
        link.href = blobUrl;
        link.download = "IACT-Dhivehi-Doc.docx";
        link.click();
        setTimeout(() => URL.revokeObjectURL(blobUrl), 5000);
        showBanner("Word (.docx) ފައިލް ޑައުންލޯޑްކުރެވިއްޖެ.", "info");
      } catch (err) {
        showBanner("ސާވަރާ ގުޅުމުގައި މައްސަލައެއް ދިމާވެއްޖެ.", "error");
      }
    }

    function printDoc() {
      const win = window.open("", "", "width=800,height=900");
      if (!win) return showBanner("ޕޮޕް-އަޕް ވިންޑޯ ހުޅުވޭނެ ގޮތެއް ނުވި.", "error");
      const safeBody = sanitizeHTML(docEditor.innerHTML);
      const activeFont = getComputedStyle(document.documentElement).getPropertyValue("--studio-font") || "system-ui, 'Faruma', 'MV Boli', sans-serif";
      const htmlDoc = `<!DOCTYPE html><html lang="dv" dir="rtl"><head><meta charset="UTF-8"><title>IACT PDF</title><style>${customFontFaceCss} body{font-family:${activeFont};padding:32px;line-height:2;color:#0f172a;}</style></head><body>${safeBody}</body></html>`;
      win.document.open();
      win.document.write(htmlDoc);
      win.document.close();
      win.onload = () => {
        if (win.document.fonts && win.document.fonts.ready) {
          win.document.fonts.ready.then(() => win.print());
        } else {
          setTimeout(() => win.print(), 300);
        }
      };
    }
  </script>
</body>
</html>"""


class DocBlock(BaseModel):
    type: Literal["heading", "paragraph", "image", "signature"]
    content: str = Field(..., max_length=12_000_000)


class DocExportRequest(BaseModel):
    title: str = "IACT-Dhivehi-Doc"
    font_name: str = "Faruma"
    blocks: list[DocBlock] = []


class IACTCommandRequest(BaseModel):
    command_dv: str = Field(..., min_length=1, max_length=500)


class OCRCanvasRequest(BaseModel):
    data_url: str = Field(..., max_length=15_000_000)


@lru_cache(maxsize=4)
def generate_pwa_icon(size: int) -> bytes:
    """Generate crisp cached PNG app icons (192px / 512px) in memory — no extra image files needed."""
    img = Image.new("RGBA", (size, size), (7, 31, 23, 255))
    draw = ImageDraw.Draw(img)
    pad = max(8, size // 14)
    ring_w = max(4, size // 28)
    draw.rounded_rectangle(
        [pad, pad, size - pad, size - pad],
        radius=size // 5,
        fill=(13, 47, 36, 255),
        outline=(245, 158, 11, 255),
        width=ring_w,
    )
    cx, cy = size // 2, size // 2
    r = size // 4
    draw.polygon([(cx, cy - r), (cx + r, cy), (cx, cy + r), (cx - r, cy)], fill=(245, 158, 11, 255))
    r_in = size // 8
    draw.polygon([(cx, cy - r_in), (cx + r_in, cy), (cx, cy + r_in), (cx - r_in, cy)], fill=(7, 31, 23, 255))
    r_dot = max(3, size // 24)
    draw.ellipse([cx - r_dot, cy - r_dot, cx + r_dot, cy + r_dot], fill=(255, 255, 255, 255))
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def apply_rtl_run(run, font_name: str = "Faruma", bold: bool = False, size_pt: int | None = None):
    run.bold = bold
    if size_pt:
        run.font.size = Pt(size_pt)
    run.font.name = font_name
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:cs"), font_name)
    if rPr.find(qn("w:rtl")) is None:
        rPr.append(OxmlElement("w:rtl"))


def apply_rtl_paragraph(paragraph, space_after_pt: int = 6):
    pPr = paragraph._p.get_or_add_pPr()
    if pPr.find(qn("w:bidi")) is None:
        pPr.append(OxmlElement("w:bidi"))
    paragraph.alignment = docx.enum.text.WD_ALIGN_PARAGRAPH.RIGHT
    paragraph.paragraph_format.space_after = Pt(space_after_pt)


def is_safe_image_url(url: str) -> bool:
    try:
        parsed = urlparse(url)
        host = (parsed.hostname or "").lower()
        return parsed.scheme == "https" and any(
            host == allowed or host.endswith("." + allowed)
            for allowed in ALLOWED_IMAGE_HOSTS
        )
    except Exception:
        return False


def has_thaana(text: str) -> bool:
    return bool(re.search(r"[\u0780-\u07BF]", text))


async def read_upload_bounded(file: UploadFile, max_bytes: int = MAX_FILE_SIZE) -> bytes:
    buf = bytearray()
    while True:
        chunk = await file.read(CHUNK_SIZE)
        if not chunk:
            break
        buf.extend(chunk)
        if len(buf) > max_bytes:
            raise HTTPException(status_code=413, detail="ފައިލް 15MB އަށްވުރެ ބޮޑު")
    return bytes(buf)


def decode_data_url_raw(data_url: str) -> tuple[str, bytes]:
    match = re.match(r"^data:image/(png|jpeg|jpg|webp);base64,(.+)$", data_url.strip(), re.IGNORECASE | re.DOTALL)
    if not match:
        raise HTTPException(status_code=400, detail="ސައްޙަ ފޮޓޯ ޑޭޓާއެއް ނޫން")
    fmt = match.group(1).lower()
    mime = "image/jpeg" if fmt in ("jpg", "jpeg") else f"image/{fmt}"
    b64_data = re.sub(r"\s+", "", match.group(2))
    try:
        raw = base64.b64decode(b64_data, validate=True)
    except (binascii.Error, ValueError):
        raise HTTPException(status_code=400, detail="ފޮޓޯ ޑޭޓާ ހަލާކުވެފައި (Invalid Base64)")
    if len(raw) > MAX_FILE_SIZE:
        raise HTTPException(status_code=413, detail="ފޮޓޯ ސައިޒް 15MB އަށްވުރެ ބޮޑު")
    return mime, raw


def decode_and_normalize_image(data_url: str) -> bytes:
    mime, raw = decode_data_url_raw(data_url)
    try:
        with Image.open(io.BytesIO(raw)) as img:
            img.verify()
        if mime == "image/webp":
            with Image.open(io.BytesIO(raw)) as img:
                out = io.BytesIO()
                img.convert("RGBA").save(out, format="PNG")
                return out.getvalue()
        return raw
    except Exception:
        raise HTTPException(status_code=400, detail="ފޮޓޯ ފައިލް ކިޔޭނެ ގޮތެއް ނުވި")


async def call_gemini_ocr(file_bytes: bytes, mime_type: str) -> str:
    api_key = os.getenv("GEMINI_API_KEY", GEMINI_API_KEY).strip()
    if not api_key:
        raise HTTPException(status_code=503, detail="OCR ހިންގުމަށް GEMINI_API_KEY ސެޓްކޮށްފައި ނެތް")

    model = os.getenv("GEMINI_MODEL", GEMINI_MODEL).strip() or "gemini-2.5-flash"
    endpoint = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
    prompt = (
        "You are a high-precision OCR engine specialized in Dhivehi (Thaana script) and English documents. "
        "Transcribe ALL visible text from this image or scanned PDF verbatim. "
        "Preserve every Thaana letter and diacritic (fili) accurately, keep paragraph breaks, "
        "do NOT translate or add remarks, and return ONLY the extracted text."
    )
    payload = {
        "contents": [
            {
                "parts": [
                    {"text": prompt},
                    {"inline_data": {"mime_type": mime_type, "data": base64.b64encode(file_bytes).decode("ascii")}},
                ]
            }
        ],
        "generationConfig": {"temperature": 0.1},
    }

    try:
        async with httpx.AsyncClient(timeout=60.0) as client:
            resp = await client.post(
                endpoint,
                headers={"x-goog-api-key": api_key, "Content-Type": "application/json"},
                json=payload,
            )
    except httpx.TimeoutException:
        raise HTTPException(status_code=504, detail="OCR ޖަވާބު ލިބުން ލަސްވެއްޖެ. އަލުން މަސައްކަތްކުރޭ.")
    except Exception:
        raise HTTPException(status_code=502, detail="Gemini OCR ސާވަރާ ގުޅުމުގައި މައްސަލައެއް ދިމާވެއްޖެ")

    if resp.status_code == 429:
        raise HTTPException(status_code=429, detail="މިވަގުތު OCR ލިމިޓް ފުރިއްޖެ. އިރުކޮޅަކުން އަލުން މަސައްކަތްކުރޭ.")
    if resp.status_code != 200:
        raise HTTPException(status_code=502, detail=f"Gemini OCR އެރަރ ({resp.status_code})")

    candidates = resp.json().get("candidates", [])
    if not candidates:
        return ""
    parts = candidates[0].get("content", {}).get("parts", [])
    return "\n".join(p.get("text", "") for p in parts if p.get("text")).strip()


async def translate_dhivehi_query_to_en(q: str) -> str:
    clean = q.strip()
    if clean in DV_TO_EN_MAP:
        return DV_TO_EN_MAP[clean]
    api_key = os.getenv("GEMINI_API_KEY", GEMINI_API_KEY).strip()
    if not has_thaana(clean) or not api_key:
        return clean

    model = os.getenv("GEMINI_MODEL", GEMINI_MODEL).strip() or "gemini-2.5-flash"
    endpoint = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
    payload = {
        "contents": [{
            "parts": [{
                "text": (
                    f"Translate this Dhivehi stock-photo search term into 2 to 4 concise English keywords "
                    f"suitable for Wikimedia Commons search. Return ONLY the English keywords: {clean}"
                )
            }]
        }],
        "generationConfig": {"temperature": 0.0},
    }
    try:
        async with httpx.AsyncClient(timeout=12.0) as client:
            resp = await client.post(
                endpoint,
                headers={"x-goog-api-key": api_key, "Content-Type": "application/json"},
                json=payload,
            )
            if resp.status_code == 200:
                parts = resp.json().get("candidates", [{}])[0].get("content", {}).get("parts", [])
                en = " ".join(p.get("text", "") for p in parts).strip()
                if en:
                    return re.sub(r"[^A-Za-z0-9\s-]", "", en)[:80].strip() or clean
    except Exception:
        pass
    return clean


def _parse_document_sync(content: bytes, filename: str) -> dict:
    if filename.endswith(".pdf"):
        try:
            with fitz.open(stream=content, filetype="pdf") as pdf_doc:
                if pdf_doc.is_encrypted:
                    raise HTTPException(status_code=400, detail="ޕާސްވޯޑް ޖަހާފައިވާ PDF ފައިލެއް ނުހުޅުވޭނެ")
                blocks = [
                    {"page": i + 1, "text": p.get_text("text").strip()}
                    for i, p in enumerate(pdf_doc)
                    if p.get_text("text").strip()
                ]
            return {"status": "ok", "type": "pdf", "blocks": blocks, "needs_ocr": len(blocks) == 0}
        except HTTPException:
            raise
        except Exception:
            raise HTTPException(status_code=400, detail="PDF ފައިލް ހަލާކުވެފައި ނުވަތަ ކިޔޭނެ ގޮތެއް ނުވި")

    elif filename.endswith(".docx"):
        try:
            word_doc = docx.Document(io.BytesIO(content))
            paragraphs = [p.text.strip() for p in word_doc.paragraphs if p.text.strip()]
            return {"status": "ok", "type": "docx", "blocks": [{"page": 1, "text": "\n".join(paragraphs)}]}
        except Exception:
            raise HTTPException(status_code=400, detail="Word (.docx) ފައިލް ކިޔޭނެ ގޮތެއް ނުވި")

    elif filename.endswith((".txt", ".md", ".csv")):
        text = content.decode("utf-8", errors="ignore").strip()
        return {"status": "ok", "type": "text", "blocks": [{"page": 1, "text": text}]}

    raise HTTPException(status_code=400, detail="މި ފޯމެޓް އަދި ސަޕޯޓެއް ނުކުރޭ")


def _build_docx_sync(req: DocExportRequest) -> bytes:
    document = docx.Document()
    word_font = re.sub(r"[^A-Za-z0-9 _-]", "", (req.font_name or "Faruma").strip())[:40] or "Faruma"
    image_count = 0
    total_image_bytes = 0

    for block in req.blocks:
        if block.type == "heading":
            text = block.content.strip()
            if not text:
                continue
            p = document.add_paragraph()
            apply_rtl_paragraph(p, space_after_pt=8)
            apply_rtl_run(p.add_run(text), font_name=word_font, bold=True, size_pt=16)

        elif block.type == "paragraph":
            for line in [ln.strip() for ln in block.content.splitlines() if ln.strip()]:
                p = document.add_paragraph()
                apply_rtl_paragraph(p, space_after_pt=6)
                apply_rtl_run(p.add_run(line), font_name=word_font, bold=False, size_pt=12)

        elif block.type in ("image", "signature"):
            image_count += 1
            if image_count > MAX_EXPORT_IMAGES:
                raise HTTPException(status_code=400, detail=f"އެއް ލިޔުމެއްގައި އެންމެ ގިނަވެގެން ލެވޭނީ {MAX_EXPORT_IMAGES} ފޮޓޯ")
            img_bytes = decode_and_normalize_image(block.content)
            total_image_bytes += len(img_bytes)
            if total_image_bytes > MAX_TOTAL_IMAGE_BYTES:
                raise HTTPException(status_code=413, detail="ލިޔުމުގައި ހިމެނޭ ފޮޓޯތަކުގެ ޖުމްލަ ސައިޒް މާ ބޮޑު")

            img_p = document.add_paragraph()
            img_p.alignment = (
                docx.enum.text.WD_ALIGN_PARAGRAPH.RIGHT
                if block.type == "signature"
                else docx.enum.text.WD_ALIGN_PARAGRAPH.CENTER
            )
            width = Inches(2.0) if block.type == "signature" else Inches(4.5)
            img_p.add_run().add_picture(io.BytesIO(img_bytes), width=width)

    buf = io.BytesIO()
    document.save(buf)
    return buf.getvalue()


# --- Frontend & PWA Endpoints ---

@app.get("/", response_class=HTMLResponse)
async def serve_studio():
    return HTMLResponse(content=HTML_UI)


@app.get("/manifest.json")
async def serve_manifest():
    return JSONResponse(content=PWA_MANIFEST, media_type="application/manifest+json")


@app.get("/sw.js")
async def serve_sw():
    return Response(
        content=SW_JS,
        media_type="application/javascript",
        headers={"Service-Worker-Allowed": "/", "Cache-Control": "no-cache"},
    )


@app.get("/icon-192.png")
async def serve_icon_192():
    return Response(content=generate_pwa_icon(192), media_type="image/png", headers={"Cache-Control": "public, max-age=86400"})


@app.get("/icon-512.png")
async def serve_icon_512():
    return Response(content=generate_pwa_icon(512), media_type="image/png", headers={"Cache-Control": "public, max-age=86400"})


# --- API Endpoints ---

@app.get("/api/health")
async def health_check():
    ocr_ready = bool(os.getenv("GEMINI_API_KEY", GEMINI_API_KEY).strip())
    return {"status": "ok", "engine": "IACT-DMP", "version": "2.5.0", "pwa": True, "ocr_enabled": ocr_ready}


@app.post("/api/ingest-document")
async def ingest_document(file: UploadFile = File(...)):
    content = await read_upload_bounded(file, MAX_FILE_SIZE)
    filename = (file.filename or "").lower()
    result = await asyncio.to_thread(_parse_document_sync, content, filename)
    if result.get("needs_ocr") and os.getenv("GEMINI_API_KEY", GEMINI_API_KEY).strip():
        ocr_text = await call_gemini_ocr(content, "application/pdf")
        if ocr_text:
            result["blocks"] = [{"page": 1, "text": ocr_text}]
            result["ocr_used"] = True
    return result


@app.post("/api/ocr")
async def ocr_upload(file: UploadFile = File(...)):
    content = await read_upload_bounded(file, MAX_FILE_SIZE)
    mime = (file.content_type or "").lower()
    filename = (file.filename or "").lower()
    if mime not in ALLOWED_OCR_MIME:
        if filename.endswith(".pdf"):
            mime = "application/pdf"
        elif filename.endswith(".png"):
            mime = "image/png"
        elif filename.endswith((".jpg", ".jpeg")):
            mime = "image/jpeg"
        elif filename.endswith(".webp"):
            mime = "image/webp"
        else:
            raise HTTPException(status_code=400, detail="OCR އަށް ލެވޭނީ ފޮޓޯ (JPG/PNG/WebP) ނުވަތަ PDF ފައިލް")
    if mime == "image/jpg":
        mime = "image/jpeg"
    extracted = await call_gemini_ocr(content, mime)
    return {"status": "ok", "text": extracted}


@app.post("/api/ocr-canvas")
async def ocr_canvas(req: OCRCanvasRequest):
    mime, raw = decode_data_url_raw(req.data_url)
    extracted = await call_gemini_ocr(raw, mime)
    return {"status": "ok", "text": extracted}


@app.post("/api/export-docx")
async def export_docx(req: DocExportRequest):
    docx_bytes = await asyncio.to_thread(_build_docx_sync, req)
    safe_title = re.sub(r"[^A-Za-z0-9_-]", "_", req.title.strip() or "IACT-Dhivehi-Doc")
    return StreamingResponse(
        io.BytesIO(docx_bytes),
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": f'attachment; filename="{safe_title}.docx"'},
    )


@app.post("/api/iact/plan")
async def iact_plan(req: IACTCommandRequest):
    cmd = req.command_dv.strip()
    actions = []
    for dv_word, en_word in DV_TO_EN_MAP.items():
        if dv_word in cmd:
            actions.append({"module": "image_search", "op": "search", "query_dv": dv_word, "query_en": en_word})
            break
    if any(k in cmd for k in ("އަލި", "ސާފު", "އަލިކަން")):
        actions.append({"module": "photo_engine", "op": "filter", "brightness": 118, "contrast": 110})
    if any(k in cmd for k in ("ocr", "ލިޔުން ނަގާ", "ސްކޭން", "ކިޔާލާ")):
        actions.append({"module": "ocr_engine", "op": "ocr_canvas"})
    if any(k in cmd for k in ("ސިޓީ", "ރަސްމީ")):
        actions.append({"module": "doc_engine", "op": "load_template", "template": "official_letter"})
    if any(k in cmd for k in ("ލިޔުމަށް", "ޑޮކިއުމަންޓަށް")):
        actions.append({"module": "bridge", "op": "send_photo_to_doc"})
    if "pdf" in cmd.lower() or "ޕީޑީއެފް" in cmd:
        actions.append({"module": "exporter", "op": "export_pdf"})
    elif "word" in cmd.lower() or "ވޯޑް" in cmd:
        actions.append({"module": "exporter", "op": "export_docx"})
    return {"protocol": "IACT-DMP-v1.0", "raw_command": cmd, "actions": actions, "matched": len(actions) > 0}


@app.get("/api/search-images")
async def search_images(q: str = Query(..., min_length=1, max_length=120)):
    en_query = await translate_dhivehi_query_to_en(q)
    url = "https://commons.wikimedia.org/w/api.php"
    params = {
        "action": "query",
        "generator": "search",
        "gsrsearch": f"filetype:bitmap {en_query}",
        "gsrnamespace": 6,
        "gsrlimit": 8,
        "prop": "imageinfo",
        "iiprop": "url|thumburl",
        "iiurlwidth": 600,
        "format": "json",
    }
    try:
        async with httpx.AsyncClient(timeout=15.0) as client:
            resp = await client.get(url, params=params, headers={"User-Agent": "IACT-Dhivehi-Studio/2.5"})
            resp.raise_for_status()
            data = resp.json()
    except Exception:
        raise HTTPException(status_code=502, detail="ފޮޓޯ ހޯދުމުގައި މައްސަލައެއް ދިމާވެއްޖެ")

    results = []
    for _, page in data.get("query", {}).get("pages", {}).items():
        info = page.get("imageinfo", [{}])[0]
        thumb = info.get("thumburl", "")
        full = info.get("url", "")
        if thumb and full and is_safe_image_url(thumb) and is_safe_image_url(full):
            results.append({"thumb": thumb, "full": full})
    return {"status": "ok", "query_en": en_query, "results": results}


@app.get("/api/proxy-image")
async def proxy_image(url: str = Query(...)):
    if not is_safe_image_url(url):
        raise HTTPException(status_code=403, detail="ހުއްދަ ނެތް ޑޮމެއިންއެއްގެ ފޮޓޯއެއް")
    try:
        async with httpx.AsyncClient(timeout=15.0, follow_redirects=False) as client:
            async with client.stream("GET", url, headers={"User-Agent": "IACT-Dhivehi-Studio/2.5"}) as resp:
                if resp.status_code != 200:
                    raise HTTPException(status_code=400, detail="ފޮޓޯ ލޯޑެއް ނުކުރެވުނު")
                content_type = resp.headers.get("content-type", "")
                if not content_type.startswith("image/"):
                    raise HTTPException(status_code=400, detail="ސައްޙަ ފޮޓޯ ފައިލްއެއް ނޫން")
                buf = bytearray()
                async for chunk in resp.aiter_bytes(CHUNK_SIZE):
                    buf.extend(chunk)
                    if len(buf) > MAX_FILE_SIZE:
                        raise HTTPException(status_code=413, detail="ފޮޓޯ ސައިޒް 15MB އަށްވުރެ ބޮޑު")
                return Response(content=bytes(buf), media_type=content_type)
    except HTTPException:
        raise
    except Exception:
        raise HTTPException(status_code=502, detail="ފޮޓޯ ގެނައުމުގައި މައްސަލައެއް ދިމާވެއްޖެ")


if __name__ == "__main__":
    import uvicorn
    port = int(os.getenv("PORT", "8000"))
    uvicorn.run(app, host="0.0.0.0", port=port)
