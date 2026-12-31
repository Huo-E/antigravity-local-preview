import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from '@modelcontextprotocol/ext-apps';
import { renderAsync as renderDocxPreview } from 'docx-preview';
import { init as initPptxPreview } from 'pptx-preview';
import mammoth from 'mammoth/mammoth.browser.min.js';
import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import { z } from 'zod';

const ReadResourceResultSchema = z
  .object({
    contents: z.array(
      z
        .object({
          uri: z.string().optional(),
          mimeType: z.string().optional(),
          blob: z.string().optional(),
          text: z.string().optional(),
        })
        .passthrough(),
    ),
  })
  .passthrough();

const elExtBadge = document.getElementById('ext-badge');
const elFileName = document.getElementById('file-name');
const elFileMeta = document.getElementById('file-meta');
const elSubbar = document.getElementById('subbar');
const elViewport = document.getElementById('viewport');
const elSearchBox = document.getElementById('search-box');
const elSearchInput = document.getElementById('search-input');
const elSearchCount = document.getElementById('search-count');
const elModeSwitch = document.getElementById('mode-switch');
const elBtnModeA = document.getElementById('btn-mode-preview');
const elBtnModeB = document.getElementById('btn-mode-source');
const elZoomControls = document.getElementById('zoom-controls');
const elBtnZoomOut = document.getElementById('btn-zoom-out');
const elBtnZoomIn = document.getElementById('btn-zoom-in');
const elBtnCopy = document.getElementById('btn-copy');

const app = new App({ name: 'Local Preview', version: '1.4.0' }, {});

let currentUri = '';
let lastLoadStamp = 0;
let activeLoadSeq = 0;
let currentExt = '';
let currentPlainText = '';
let docScale = 1;
let htmlRawText = '';
let htmlMode = 'preview';
let docxBytes = null;
let docxMode = 'fidelity'; // 'fidelity' (docx-preview) | 'clean' (mammoth)
let activeDocxHtml = '';
let activeDocxWarnings = [];
let pptxBytes = null;
let pptxMode = 'canvas'; // 'canvas' (pptx-preview) | 'outline' (fast XML outline)
let activePptxInstance = null;
let activeWorkbook = null;
let activeSheetIndex = 0;
let activeSheetShowAll = false;
let activeSlides = [];
let searchMarks = [];
let searchMarkIdx = -1;

function formatBytes(bytes) {
  if (!Number.isFinite(bytes)) return '';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / 1024 / 1024).toFixed(2)} MB`;
}

function getExt(name) {
  const m = String(name || '').toLowerCase().match(/\.([a-z0-9]+)$/);
  return m ? m[1] : '';
}

function base64ToUint8Array(b64) {
  const bin = atob(b64);
  const len = bin.length;
  const out = new Uint8Array(len);
  for (let i = 0; i < len; i++) out[i] = bin.charCodeAt(i);
  return out;
}

function uint8ArrayToBase64(bytes) {
  let bin = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
  }
  return btoa(bin);
}

function decodeTextSmart(bytes) {
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch {
    try {
      return new TextDecoder('gb18030').decode(bytes);
    } catch {
      return new TextDecoder('utf-8').decode(bytes);
    }
  }
}

function escapeHtml(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function highlightText(text, query) {
  const safe = escapeHtml(text);
  if (!query) return safe;
  const escapedQ = query.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  return safe.replace(new RegExp(`(${escapedQ})`, 'gi'), '<mark class="hl">$1</mark>');
}

function showStatus(msg, spinning = true) {
  elViewport.innerHTML = `<div class="status-box">${
    spinning ? '<div class="spinner"></div>' : ''
  }<p>${escapeHtml(msg)}</p></div>`;
}

function showError(title, detail) {
  elViewport.innerHTML = `<div class="status-box"><div class="error-box"><div class="error-title">${escapeHtml(
    title,
  )}</div><div>${escapeHtml(detail)}</div></div></div>`;
}

function resetToolbar(name, ext, sizeBytes) {
  elExtBadge.textContent = (ext || 'file').toUpperCase();
  elExtBadge.className = `badge ${ext}`;
  elFileName.textContent = name || 'Local Preview';
  elFileName.title = name || '';
  elFileMeta.textContent = sizeBytes ? formatBytes(sizeBytes) : '';
  elSubbar.classList.add('hidden');
  elSubbar.innerHTML = '';
  elModeSwitch.classList.add('hidden');
  elSearchBox.classList.add('hidden');
  elSearchInput.value = '';
  elSearchCount.textContent = '';
  elZoomControls.classList.remove('hidden');
  elBtnCopy.classList.remove('hidden');
  currentPlainText = '';
  searchMarks = [];
  searchMarkIdx = -1;
}

function clearHighlightsIn(root) {
  searchMarks = [];
  searchMarkIdx = -1;
  if (!root) return;
  const marks = root.querySelectorAll('mark.hl');
  for (const m of marks) {
    const parent = m.parentNode;
    if (!parent) continue;
    parent.replaceChild(document.createTextNode(m.textContent || ''), m);
    parent.normalize();
  }
}

function scrollToViewportTarget(el, alignCenter = false) {
  if (!el) return;
  const host = el.offsetWidth === 0 && el.offsetHeight === 0 ? el.closest('p, h1, h2, h3, h4, td, tr, section') || el : el;
  const vpRect = elViewport.getBoundingClientRect();
  const tRect = host.getBoundingClientRect();
  const delta = alignCenter
    ? tRect.top - vpRect.top - (vpRect.height - tRect.height) * 0.5
    : tRect.top - vpRect.top - 14;
  elViewport.scrollTo({ top: Math.max(0, elViewport.scrollTop + delta), behavior: 'smooth' });
}

function focusSearchMark(idx) {
  if (!searchMarks.length) {
    elSearchCount.textContent = '';
    return;
  }
  if (searchMarkIdx >= 0 && searchMarks[searchMarkIdx]) {
    searchMarks[searchMarkIdx].classList.remove('active');
  }
  searchMarkIdx = ((idx % searchMarks.length) + searchMarks.length) % searchMarks.length;
  const target = searchMarks[searchMarkIdx];
  target.classList.add('active');
  elSearchCount.textContent = `${searchMarkIdx + 1}/${searchMarks.length}`;
  scrollToViewportTarget(target, true);
}

function applyHighlightsIn(root, query) {
  clearHighlightsIn(root);
  if (!root || !query) {
    elSearchCount.textContent = '';
    return;
  }
  const escapedQ = query.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const re = new RegExp(`(${escapedQ})`, 'gi');
  const tw = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  const nodes = [];
  let t;
  while ((t = tw.nextNode())) {
    if (!t.nodeValue) continue;
    const pEl = t.parentElement;
    const tag = pEl?.tagName?.toLowerCase();
    if (tag === 'style' || tag === 'script' || tag === 'template') continue;
    if (pEl?.closest('.lp-titlepg-defaults')) continue;
    if (re.test(t.nodeValue)) {
      re.lastIndex = 0;
      nodes.push(t);
    }
  }
  for (const tn of nodes) {
    const frag = document.createDocumentFragment();
    let last = 0;
    const text = tn.nodeValue;
    text.replace(re, (match, _g, offset) => {
      if (offset > last) frag.appendChild(document.createTextNode(text.slice(last, offset)));
      const mark = document.createElement('mark');
      mark.className = 'hl';
      mark.textContent = match;
      frag.appendChild(mark);
      searchMarks.push(mark);
      last = offset + match.length;
      return match;
    });
    if (last < text.length) frag.appendChild(document.createTextNode(text.slice(last)));
    tn.parentNode.replaceChild(frag, tn);
  }
  if (searchMarks.length > 0) {
    focusSearchMark(0);
  } else {
    elSearchCount.textContent = '0 处';
  }
}

function updateDocxFidelityZoom() {
  const wrapper = elViewport.querySelector('.docx-hf-wrapper');
  const firstPage = elViewport.querySelector('section.docx-hf');
  if (!wrapper || !firstPage) return;
  wrapper.style.zoom = '1';
  const avail = Math.max(280, elViewport.clientWidth - 28);
  const pageW = firstPage.offsetWidth || 794;
  const fit = pageW > avail ? avail / pageW : 1;
  wrapper.style.zoom = String(+(fit * docScale).toFixed(3));
}

function updatePptxCanvasZoom() {
  const wrapper = elViewport.querySelector('.pptx-preview-wrapper');
  if (!wrapper) return;
  wrapper.style.zoom = '1';
  const firstSlide = wrapper.querySelector('[class*="pptx-preview-slide-wrapper-"]');
  const avail = Math.max(280, elViewport.clientWidth - 28);
  const slideW = firstSlide?.offsetWidth || 960;
  const fit = slideW > avail ? avail / slideW : 1;
  wrapper.style.zoom = String(+(fit * docScale).toFixed(3));
}

const resizeObs = new ResizeObserver(() => {
  if (currentExt === 'docx' && docxMode === 'fidelity') {
    updateDocxFidelityZoom();
  } else if (currentExt === 'pptx' && pptxMode === 'canvas') {
    updatePptxCanvasZoom();
  }
});
resizeObs.observe(elViewport);

// Delegated link click handler inside viewport (DOCX internal bookmarks + external links via MCP App host)
elViewport.addEventListener('click', (e) => {
  const a = e.target?.closest?.('a[href]');
  if (!a) return;
  const rawHref = a.getAttribute('href') || '';
  if (!rawHref) {
    e.preventDefault();
    return;
  }
  if (rawHref.startsWith('#')) {
    e.preventDefault();
    const id = decodeURIComponent(rawHref.slice(1));
    if (!id) return;
    const target =
      elViewport.querySelector(`[id="${CSS.escape(id)}"]`) ||
      elViewport.querySelector(`[name="${CSS.escape(id)}"]`);
    if (target) scrollToViewportTarget(target, false);
    return;
  }
  if (/^https?:\/\//i.test(rawHref)) {
    e.preventDefault();
    if (app.getHostCapabilities()?.openLinks) {
      app.openLink({ url: rawHref }).catch(() => {});
    }
  }
});

function sanitizeHtmlForShadow(rawHtml) {
  const parser = new DOMParser();
  const doc = parser.parseFromString(rawHtml, 'text/html');
  const blockedTags =
    'script,iframe,frame,frameset,object,embed,applet,base,form,meta[http-equiv],link[rel="import"],link[rel="stylesheet"]';
  doc.querySelectorAll(blockedTags).forEach((el) => el.remove());

  const walker = doc.createTreeWalker(doc.documentElement, NodeFilter.SHOW_ELEMENT);
  let node;
  while ((node = walker.nextNode())) {
    const attrs = Array.from(node.attributes);
    for (const attr of attrs) {
      const k = attr.name.toLowerCase();
      const v = attr.value.trim().toLowerCase();
      if (k.startsWith('on')) {
        node.removeAttribute(attr.name);
      } else if (
        (k === 'href' || k === 'src' || k === 'xlink:href' || k === 'action') &&
        (v.startsWith('javascript:') || v.startsWith('vbscript:'))
      ) {
        node.removeAttribute(attr.name);
      } else if ((k === 'src' || k === 'href') && /^https?:\/\//i.test(v) && node.tagName.toLowerCase() !== 'a') {
        node.removeAttribute(attr.name);
      }
    }
    if (node.tagName.toLowerCase() === 'a') {
      node.setAttribute('rel', 'noopener noreferrer');
      node.setAttribute('target', '_blank');
    }
  }

  const styles = Array.from(doc.querySelectorAll('style'))
    .map((s) => s.textContent || '')
    .join('\n');
  const bodyHtml = doc.body ? doc.body.innerHTML : rawHtml;
  return { styles, bodyHtml, plainText: (doc.body?.innerText || '').trim() };
}

// ---------- DOCX High-Fidelity Post-Layout Helpers (Tabs, Leaders, Overflow Pagination, Page Numbers) ----------
function toRoman(num) {
  const n = Math.max(1, Math.floor(num));
  const pairs = [
    [1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'],
    [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'],
    [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I'],
  ];
  let out = '', rem = n;
  for (const [v, sym] of pairs) {
    while (rem >= v) { out += sym; rem -= v; }
  }
  return out;
}

function toAlpha(num) {
  let n = Math.max(1, Math.floor(num));
  let out = '';
  while (n > 0) {
    n--;
    out = String.fromCharCode(65 + (n % 26)) + out;
    n = Math.floor(n / 26);
  }
  return out;
}

function toChineseNum(num) {
  const d = ['零', '一', '二', '三', '四', '五', '六', '七', '八', '九'];
  const n = Math.max(0, Math.floor(num));
  if (n < 10) return d[n];
  if (n < 20) return '十' + (n % 10 ? d[n % 10] : '');
  if (n < 100) return d[Math.floor(n / 10)] + '十' + (n % 10 ? d[n % 10] : '');
  return String(n).split('').map((c) => d[Number(c)] ?? c).join('');
}

function formatWordPageNum(val, sectFmt, instr) {
  let fmt = sectFmt || 'decimal';
  const sw = instr ? instr.match(/\\\*\s*([A-Za-z0-9_-]+)/) : null;
  if (sw && !/^MERGEFORMAT$/i.test(sw[1])) {
    const k = sw[1];
    if (k === 'ROMAN') fmt = 'upperRoman';
    else if (k === 'roman') fmt = 'lowerRoman';
    else if (k === 'ALPHABETIC') fmt = 'upperLetter';
    else if (k === 'alphabetic') fmt = 'lowerLetter';
    else if (/^ArabicDash$/i.test(k)) fmt = 'numberInDash';
    else if (/^CHINESENUM/i.test(k)) fmt = 'chineseCounting';
    else if (/^Arabic$/i.test(k)) fmt = 'decimal';
  }
  switch (fmt) {
    case 'upperRoman': return toRoman(val);
    case 'lowerRoman': return toRoman(val).toLowerCase();
    case 'upperLetter': return toAlpha(val);
    case 'lowerLetter': return toAlpha(val).toLowerCase();
    case 'decimalZero': return val < 10 ? `0${val}` : String(val);
    case 'numberInDash': return `- ${val} -`;
    case 'chineseCounting':
    case 'chineseCountingThousand':
    case 'ideographDigital':
      return toChineseNum(val);
    default:
      return String(val);
  }
}

function upgradeDocxTabsAndLeaders(bodyEl) {
  const tabSpans = Array.from(bodyEl.querySelectorAll('.docx-hf-tab-stop'));
  if (!tabSpans.length) return;

  const byPara = new Map();
  for (const sp of tabSpans) {
    const p = sp.closest('p');
    if (!p) continue;
    let arr = byPara.get(p);
    if (!arr) { arr = []; byPara.set(p, arr); }
    arr.push(sp);
  }

  for (const [p, spans] of byPara.entries()) {
    let stops = null;
    try {
      const raw = spans[0].dataset.tabs;
      if (raw) stops = JSON.parse(raw);
    } catch {}
    const lastStop = stops?.length ? stops[stops.length - 1] : null;
    const isTocPara = /\bdocx-hf_toc\d*\b/i.test(p.className) || !!p.querySelector('a.lp-toc-link');

    if (
      (lastStop && lastStop.style === 'right' && ((lastStop.leader && lastStop.leader !== 'none') || isTocPara || spans.length === 1)) ||
      (isTocPara && spans.length >= 1)
    ) {
      const lastTabSpan = spans[spans.length - 1];
      const hostRow = lastTabSpan.closest('a.lp-toc-link') || (lastTabSpan.parentElement?.closest('a') ?? p);
      let splitContainer = lastTabSpan;
      while (splitContainer.parentElement && splitContainer.parentElement !== hostRow) {
        splitContainer = splitContainer.parentElement;
      }
      if (splitContainer.parentElement === hostRow) {
        const leadWrap = document.createElement('span');
        leadWrap.className = 'lp-tab-lead-text';
        const leaderEl = document.createElement('span');
        leaderEl.className = 'lp-tab-leader';
        leaderEl.dataset.leader = lastStop?.leader || (isTocPara ? 'dot' : 'none');
        const tailWrap = document.createElement('span');
        tailWrap.className = 'lp-tab-tail';

        const kids = Array.from(hostRow.childNodes);
        const pivot = kids.indexOf(splitContainer);
        for (let i = 0; i < pivot; i++) leadWrap.appendChild(kids[i]);

        if (splitContainer !== lastTabSpan && splitContainer.childNodes.length > 1) {
          const innerKids = Array.from(splitContainer.childNodes);
          const innerIdx = innerKids.indexOf(lastTabSpan);
          if (innerIdx > 0) {
            const leftClone = splitContainer.cloneNode(false);
            for (let k = 0; k < innerIdx; k++) leftClone.appendChild(innerKids[k]);
            leadWrap.appendChild(leftClone);
          }
          if (innerIdx >= 0 && innerIdx < innerKids.length - 1) {
            const rightClone = splitContainer.cloneNode(false);
            for (let k = innerIdx + 1; k < innerKids.length; k++) rightClone.appendChild(innerKids[k]);
            tailWrap.appendChild(rightClone);
          }
          splitContainer.remove();
        } else {
          splitContainer.remove();
        }

        for (let i = pivot + 1; i < kids.length; i++) tailWrap.appendChild(kids[i]);

        hostRow.classList.add('lp-tab-row');
        if (hostRow !== p) p.classList.add('lp-tab-row-p');
        hostRow.append(leadWrap, leaderEl, tailWrap);
        spans.pop();
      }
    }

    if (spans.length > 0) {
      const col = p.closest('article, header, footer') || p.parentElement;
      const colRect = col.getBoundingClientRect();
      const pxToPt = 72 / 96;
      const parsedStops = (stops || [])
        .filter((s) => s.style !== 'clear')
        .map((s) => ({ pos: parseFloat(s.position) || 0, leader: s.leader || 'none', style: s.style || 'left' }))
        .sort((a, b) => a.pos - b.pos);

      for (const sp of spans) {
        if (!sp.isConnected) continue;
        sp.textContent = '';
        sp.style.display = 'inline-block';
        sp.style.width = '0pt';
        const sRect = sp.getBoundingClientRect();
        const curLeftPt = Math.max(0, (sRect.left - colRect.left) * pxToPt);
        let target = parsedStops.find((t) => t.pos > curLeftPt + 0.5);
        if (!target) {
          const step = 36;
          target = { pos: (Math.floor(curLeftPt / step) + 1) * step, leader: 'none', style: 'left' };
        }
        let wPt = target.pos - curLeftPt;
        if (target.style === 'center' || target.style === 'right') {
          const rng = document.createRange();
          rng.setStartAfter(sp);
          rng.setEndAfter(p.lastChild || sp);
          const tailPt = rng.getBoundingClientRect().width * pxToPt;
          wPt = target.pos - curLeftPt - (target.style === 'center' ? tailPt * 0.5 : tailPt);
        }
        sp.style.width = `${Math.max(4, wPt).toFixed(2)}pt`;
        if (target.leader === 'dot' || target.leader === 'middleDot') {
          sp.style.borderBottom = '1px dotted currentColor';
        } else if (target.leader === 'underscore' || target.leader === 'heavy' || target.leader === 'hyphen') {
          sp.style.borderBottom = target.leader === 'hyphen' ? '1px dashed currentColor' : '1px solid currentColor';
        }
      }
    }
  }
}

function cloneHeaderFooterForContinuation(pageEl, kind) {
  const defBox = pageEl.querySelector(':scope > .lp-titlepg-defaults');
  if (defBox) {
    const defEl = defBox.querySelector(`:scope > ${kind}`);
    if (defEl) return defEl.cloneNode(true);
    return null;
  }
  const existing = pageEl.querySelector(`:scope > ${kind}`);
  return existing ? existing.cloneNode(true) : null;
}

function paginateOverflowDocxSections(bodyEl) {
  const wrapper = bodyEl.querySelector('.docx-hf-wrapper') || bodyEl;
  const initialPages = Array.from(wrapper.querySelectorAll(':scope > section.docx-hf'));

  for (const page of initialPages) {
    const cs = getComputedStyle(page);
    const minH = parseFloat(cs.minHeight) || 1122.5;
    const padT = parseFloat(cs.paddingTop) || 96;
    const padB = parseFloat(cs.paddingBottom) || 96;
    const availH = Math.max(240, minH - padT - padB);

    const articles = Array.from(page.querySelectorAll(':scope > article'));
    if (articles.length !== 1) continue;
    const art = articles[0];
    const tolerance = page.dataset.hasLrpb === '1' ? availH * 1.10 : availH * 1.04;
    if (art.offsetHeight <= tolerance) continue;

    let curPage = page;
    let curArt = art;
    let guard = 0;

    while (curArt.offsetHeight > (curPage === page ? tolerance : availH * 1.03) && curArt.children.length > 0 && guard++ < 120) {
      const artTop = curArt.getBoundingClientRect().top;
      const kids = Array.from(curArt.children);
      let splitIdx = -1;

      for (let i = 0; i < kids.length; i++) {
        const kRect = kids[i].getBoundingClientRect();
        const mb = parseFloat(getComputedStyle(kids[i]).marginBottom) || 0;
        if (kRect.bottom - artTop + mb * 0.5 > availH - 2) {
          splitIdx = i;
          break;
        }
      }
      if (splitIdx === -1) break;

      if (splitIdx > 1) {
        const prevEl = kids[splitIdx - 1];
        if (/^p$/i.test(prevEl.tagName) && /\bdocx-hf_(?:1|21|31|heading-?\d)\b/i.test(prevEl.className)) {
          splitIdx--;
        }
      }

      const nextPage = curPage.cloneNode(false);
      delete nextPage.dataset.pgStart;
      const hdrClone = cloneHeaderFooterForContinuation(curPage, 'header');
      if (hdrClone) nextPage.appendChild(hdrClone);
      const nextArt = curArt.cloneNode(false);
      nextPage.appendChild(nextArt);
      const ftrClone = cloneHeaderFooterForContinuation(curPage, 'footer');
      if (ftrClone) nextPage.appendChild(ftrClone);

      const targetEl = kids[splitIdx];
      if (targetEl.tagName === 'TABLE') {
        const rows = Array.from(targetEl.querySelectorAll(':scope > tr, :scope > tbody > tr'));
        let rowSplit = -1;
        for (let r = 0; r < rows.length; r++) {
          if (rows[r].getBoundingClientRect().bottom - artTop > availH + 2) {
            rowSplit = r;
            break;
          }
        }
        if (rowSplit > 0) {
          const contTable = targetEl.cloneNode(false);
          const colGroup = targetEl.querySelector(':scope > colgroup');
          if (colGroup) contTable.appendChild(colGroup.cloneNode(true));
          if (rows[0] && (rows[0].classList.contains('first-row') || rows[0].parentElement?.tagName === 'THEAD') && rowSplit > 1) {
            const hClone = rows[0].cloneNode(true);
            hClone.querySelectorAll('[id]').forEach((n) => n.removeAttribute('id'));
            contTable.appendChild(hClone);
          }
          for (let r = rowSplit; r < rows.length; r++) contTable.appendChild(rows[r]);
          nextArt.appendChild(contTable);
          for (let i = splitIdx + 1; i < kids.length; i++) nextArt.appendChild(kids[i]);
          curPage.after(nextPage);
          curPage = nextPage;
          curArt = nextArt;
          continue;
        }
      }

      if (splitIdx === 0) {
        if (kids.length <= 1) break;
        splitIdx = 1;
      }
      for (let i = splitIdx; i < kids.length; i++) nextArt.appendChild(kids[i]);
      curPage.after(nextPage);
      curPage = nextPage;
      curArt = nextArt;
    }
  }
}

function resolveDocxPageFields(bodyEl) {
  const pages = Array.from(bodyEl.querySelectorAll('section.docx-hf'));
  const totalPages = pages.length;
  if (!totalPages) return 0;

  const sectCounts = new Map();
  for (const p of pages) {
    const sIdx = p.dataset.sectIdx || '0';
    sectCounts.set(sIdx, (sectCounts.get(sIdx) || 0) + 1);
  }

  let prevSect = null;
  let logicalPage = 1;
  for (let i = 0; i < totalPages; i++) {
    const page = pages[i];
    const sIdx = page.dataset.sectIdx || '0';
    const isNewSect = sIdx !== prevSect;
    if (i === 0) {
      logicalPage = page.dataset.pgStart != null ? Number(page.dataset.pgStart) : 1;
    } else if (isNewSect && page.dataset.pgStart != null) {
      logicalPage = Number(page.dataset.pgStart);
    } else {
      logicalPage++;
    }
    prevSect = sIdx;

    const sectFmt = page.dataset.pgFmt || 'decimal';
    const sectTotal = sectCounts.get(sIdx) || totalPages;
    page.dataset.logicalPage = String(logicalPage);

    const fields = page.querySelectorAll('.lp-docx-field');
    for (const f of fields) {
      if (f.closest('.lp-titlepg-defaults')) continue;
      const kind = f.dataset.field;
      const instr = f.dataset.instr || '';
      if (kind === 'PAGE') f.textContent = formatWordPageNum(logicalPage, sectFmt, instr);
      else if (kind === 'NUMPAGES') f.textContent = formatWordPageNum(totalPages, 'decimal', instr);
      else if (kind === 'SECTIONPAGES') f.textContent = formatWordPageNum(sectTotal, 'decimal', instr);
    }
  }
  return totalPages;
}

// ---------- DOCX (High-Fidelity docx-preview + Clean mammoth toggle) ----------
async function renderDocx(bytes, seq = activeLoadSeq) {
  docxBytes = bytes;
  docxMode = 'fidelity';
  activeDocxHtml = '';
  activeDocxWarnings = [];

  elBtnModeA.textContent = '高保真';
  elBtnModeB.textContent = '简洁';
  elBtnModeA.classList.add('active');
  elBtnModeB.classList.remove('active');
  elModeSwitch.classList.remove('hidden');
  elSearchBox.classList.remove('hidden');

  await paintDocxMode(seq);
}

async function paintDocxMode(seq = activeLoadSeq) {
  const localBytes = docxBytes;
  if (!localBytes || seq !== activeLoadSeq) return;
  const query = elSearchInput.value.trim();

  if (docxMode === 'fidelity') {
    elViewport.innerHTML = `<div class="docx-hf-stage"><div id="docx-hf-styles"></div><div id="docx-hf-body"></div></div>`;
    const styleEl = document.getElementById('docx-hf-styles');
    const bodyEl = document.getElementById('docx-hf-body');
    try {
      const ab = localBytes.buffer.slice(localBytes.byteOffset, localBytes.byteOffset + localBytes.byteLength);
      await renderDocxPreview(ab, bodyEl, styleEl, {
        className: 'docx-hf',
        inWrapper: true,
        ignoreWidth: false,
        ignoreHeight: false,
        ignoreFonts: false,
        breakPages: true,
        ignoreLastRenderedPageBreak: false,
        experimental: true,
        trimXmlDeclaration: true,
        useBase64URL: true,
      });
      if (seq !== activeLoadSeq) return;
      bodyEl.querySelectorAll('script,iframe,object,embed').forEach((n) => n.remove());

      const imgs = Array.from(bodyEl.querySelectorAll('img'));
      if (imgs.length) {
        await Promise.allSettled(
          imgs.map((img) => (img.complete ? Promise.resolve() : img.decode?.().catch(() => {}) || Promise.resolve())),
        );
      }
      if (seq !== activeLoadSeq) return;

      upgradeDocxTabsAndLeaders(bodyEl);
      paginateOverflowDocxSections(bodyEl);
      const pages = resolveDocxPageFields(bodyEl);

      bodyEl.querySelectorAll('.lp-titlepg-defaults').forEach((n) => n.remove());
      currentPlainText = (bodyEl.innerText || bodyEl.textContent || '').trim();
      const charCount = currentPlainText.replace(/\s+/g, '').length;
      elFileMeta.textContent = `${formatBytes(localBytes.length)}${pages ? ` · ${pages} 页` : ''} · 约 ${charCount.toLocaleString()} 字`;

      updateDocxFidelityZoom();
      if (query) applyHighlightsIn(bodyEl, query);
      return;
    } catch (err) {
      if (seq !== activeLoadSeq) return;
      docxMode = 'clean';
      elBtnModeB.classList.add('active');
      elBtnModeA.classList.remove('active');
      activeDocxWarnings = [{ type: 'warning', message: `高保真渲染回退到简洁模式：${err?.message || err}` }];
    }
  }

  if (seq !== activeLoadSeq) return;
  if (!activeDocxHtml) {
    const ab = localBytes.buffer.slice(localBytes.byteOffset, localBytes.byteOffset + localBytes.byteLength);
    const res = await mammoth.convertToHtml({ arrayBuffer: ab });
    if (seq !== activeLoadSeq) return;
    activeDocxHtml = res.value || '';
    const mw = (res.messages || []).filter((m) => m.type === 'warning');
    activeDocxWarnings = [...activeDocxWarnings, ...mw];
  }
  const tmp = document.createElement('div');
  tmp.innerHTML = activeDocxHtml;
  currentPlainText = (tmp.textContent || '').trim();
  const charCount = currentPlainText.replace(/\s+/g, '').length;
  elFileMeta.textContent = `${formatBytes(localBytes.length)} · 约 ${charCount.toLocaleString()} 字`;

  const warnHtml = activeDocxWarnings.length
    ? `<details class="warn-bar"><summary>排版提示（${activeDocxWarnings.length} 项）</summary><ul>${activeDocxWarnings
        .slice(0, 20)
        .map((w) => `<li>${escapeHtml(w.message)}</li>`)
        .join('')}</ul></details>`
    : '';
  elViewport.innerHTML = `${warnHtml}<article id="docx-article" class="docx-wrap">${activeDocxHtml}</article>`;
  const art = document.getElementById('docx-article');
  art.querySelectorAll('script,iframe,object,embed').forEach((n) => n.remove());
  if (query) applyHighlightsIn(art, query);
}

// ---------- SPREADSHEET (XLSX / XLS / CSV) with Merged Cells, Column Widths & Formatted Display ----------
async function renderSpreadsheet(bytes, ext) {
  if (ext === 'csv') {
    const csvText = decodeTextSmart(bytes);
    activeWorkbook = XLSX.read(csvText, { type: 'string' });
  } else {
    activeWorkbook = XLSX.read(bytes, { type: 'array', cellNF: true });
  }
  activeSheetIndex = 0;
  activeSheetShowAll = false;
  elSearchBox.classList.remove('hidden');
  buildSheetTabs();
  paintSheet('');
}

function buildSheetTabs() {
  const names = activeWorkbook.SheetNames || [];
  if (names.length <= 1) {
    elSubbar.classList.add('hidden');
    return;
  }
  elSubbar.classList.remove('hidden');
  elSubbar.innerHTML = names
    .map(
      (n, idx) =>
        `<button type="button" class="sheet-tab ${idx === activeSheetIndex ? 'active' : ''}" data-idx="${idx}">${escapeHtml(
          n,
        )}</button>`,
    )
    .join('');
  elSubbar.querySelectorAll('.sheet-tab').forEach((btn) => {
    btn.addEventListener('click', () => {
      activeSheetIndex = Number(btn.dataset.idx);
      activeSheetShowAll = false;
      buildSheetTabs();
      paintSheet(elSearchInput.value.trim());
    });
  });
}

function getSheetCellDisplay(sheet, r, c) {
  const addr = XLSX.utils.encode_cell({ r, c });
  const cell = sheet[addr];
  if (!cell || cell.v === undefined || cell.v === null) return { text: '', isNum: false };
  const text = cell.w !== undefined ? String(cell.w) : String(cell.v);
  return { text, isNum: cell.t === 'n' };
}

function paintSheet(query) {
  const names = activeWorkbook.SheetNames || [];
  const name = names[activeSheetIndex];
  const sheet = activeWorkbook.Sheets[name];
  const ref = sheet?.['!ref'];
  if (!ref) {
    elFileMeta.textContent = `0 行 × 0 列${names.length > 1 ? ` · ${names.length} 个工作表` : ''}`;
    showStatus('此工作表为空', false);
    return;
  }

  const range = XLSX.utils.decode_range(ref);
  const totalRows = range.e.r - range.s.r + 1;
  const totalCols = range.e.c - range.s.c + 1;
  const colsMeta = sheet['!cols'] || [];
  const rowsMeta = sheet['!rows'] || [];
  const merges = sheet['!merges'] || [];

  const mergeStart = new Map();
  const mergeCovered = new Set();
  for (const m of merges) {
    const key = `${m.s.r},${m.s.c}`;
    mergeStart.set(key, { rs: m.e.r - m.s.r + 1, cs: m.e.c - m.s.c + 1 });
    for (let rr = m.s.r; rr <= m.e.r; rr++) {
      for (let cc = m.s.c; cc <= m.e.c; cc++) {
        if (rr !== m.s.r || cc !== m.s.c) mergeCovered.add(`${rr},${cc}`);
      }
    }
  }

  const visibleCols = [];
  for (let c = range.s.c; c <= range.e.c; c++) {
    if (colsMeta[c]?.hidden) continue;
    visibleCols.push(c);
  }

  const qLower = query.toLowerCase();
  const matchedRows = [];
  const plainLines = [];

  for (let r = range.s.r; r <= range.e.r; r++) {
    if (rowsMeta[r]?.hidden) continue;
    const rowTexts = [];
    let rowHit = !qLower;
    for (const c of visibleCols) {
      const { text } = getSheetCellDisplay(sheet, r, c);
      rowTexts.push(text);
      if (!rowHit && text && text.toLowerCase().includes(qLower)) rowHit = true;
    }
    plainLines.push(rowTexts.join('\t'));
    if (rowHit) matchedRows.push(r);
  }

  currentPlainText = plainLines.join('\n');
  elFileMeta.textContent = `${totalRows.toLocaleString()} 行 × ${totalCols} 列${
    names.length > 1 ? ` · ${names.length} 个工作表` : ''
  }`;
  elSearchCount.textContent = query ? `${matchedRows.length} 行` : '';

  if (matchedRows.length === 0) {
    showStatus(query ? '没有匹配搜索词的行' : '此工作表为空', false);
    return;
  }

  const isFiltering = !!qLower;
  const limit = activeSheetShowAll ? matchedRows.length : Math.min(matchedRows.length, 1500);
  const parts = ['<div class="sheet-wrap"><table class="sheet-table"><colgroup><col style="width:44px" />'];
  for (const c of visibleCols) {
    const cm = colsMeta[c];
    const px = cm?.wpx ? Math.round(cm.wpx) : cm?.wch ? Math.round(cm.wch * 8 + 12) : 0;
    const wStyle = px > 0 ? ` style="width:${Math.min(480, Math.max(54, px))}px"` : '';
    parts.push(`<col${wStyle} />`);
  }
  parts.push('</colgroup><thead><tr><th class="row-num">#</th>');
  for (const c of visibleCols) {
    parts.push(`<th class="col-hdr">${XLSX.utils.encode_col(c)}</th>`);
  }
  parts.push('</tr></thead><tbody>');

  for (let idx = 0; idx < limit; idx++) {
    const r = matchedRows[idx];
    parts.push(`<tr><td class="row-num">${r + 1}</td>`);
    for (const c of visibleCols) {
      const key = `${r},${c}`;
      if (!isFiltering && mergeCovered.has(key)) continue;
      const mg = mergeStart.get(key);
      if (isFiltering && mergeCovered.has(key)) {
        const horizCovered = merges.some((m) => r >= m.s.r && r <= m.e.r && c > m.s.c && c <= m.e.c);
        if (horizCovered) continue;
      }
      const cs = mg ? mg.cs : 1;
      const rs = !isFiltering && mg ? mg.rs : 1;
      const { text, isNum } = getSheetCellDisplay(sheet, r, c);
      const classes = [];
      if (isNum) classes.push('num');
      if (cs >= 3) classes.push('merged-banner');
      else if (text.length > 36 || text.includes('\n')) classes.push('wrap');
      const spanAttrs = `${cs > 1 ? ` colspan="${cs}"` : ''}${rs > 1 ? ` rowspan="${rs}"` : ''}`;
      parts.push(`<td${classes.length ? ` class="${classes.join(' ')}"` : ''}${spanAttrs}>${highlightText(text, query)}</td>`);
    }
    parts.push('</tr>');
  }
  parts.push('</tbody></table>');
  if (matchedRows.length > limit) {
    parts.push(
      `<div class="sheet-footer">已显示前 ${limit} 行（共 ${matchedRows.length} 行） <button id="btn-show-all" class="icon-btn" type="button">加载全部行</button></div>`,
    );
  }
  parts.push('</div>');
  elViewport.innerHTML = parts.join('');

  const btnAll = document.getElementById('btn-show-all');
  if (btnAll) {
    btnAll.addEventListener('click', () => {
      activeSheetShowAll = true;
      paintSheet(elSearchInput.value.trim());
    });
  }
}

// ---------- PPTX ----------
function resolveZipPath(baseDir, target) {
  const stack = baseDir.split('/').filter(Boolean);
  for (const part of target.split('/')) {
    if (!part || part === '.') continue;
    if (part === '..') stack.pop();
    else stack.push(part);
  }
  return stack.join('/');
}

function guessImgMime(path) {
  const e = getExt(path);
  if (e === 'png') return 'image/png';
  if (e === 'jpg' || e === 'jpeg') return 'image/jpeg';
  if (e === 'gif') return 'image/gif';
  if (e === 'svg') return 'image/svg+xml';
  if (e === 'webp') return 'image/webp';
  return 'application/octet-stream';
}

async function renderPptx(bytes) {
  pptxBytes = bytes;
  pptxMode = 'canvas';
  activeSlides = [];

  elBtnModeA.textContent = '画布';
  elBtnModeB.textContent = '大纲';
  elBtnModeA.classList.add('active');
  elBtnModeB.classList.remove('active');
  elModeSwitch.classList.remove('hidden');
  elSearchBox.classList.remove('hidden');

  await paintPptxMode();
}

function destroyPptxInstance() {
  if (activePptxInstance) {
    try {
      activePptxInstance.destroy();
    } catch {}
    activePptxInstance = null;
  }
}

async function paintPptxMode() {
  if (!pptxBytes) return;
  destroyPptxInstance();
  const query = elSearchInput.value.trim();

  if (pptxMode === 'canvas') {
    elViewport.innerHTML = `<div class="pptx-hf-stage"><div id="pptx-hf-mount"></div></div>`;
    const mountEl = document.getElementById('pptx-hf-mount');
    try {
      const ab = pptxBytes.buffer.slice(pptxBytes.byteOffset, pptxBytes.byteOffset + pptxBytes.byteLength);
      activePptxInstance = initPptxPreview(mountEl, { width: 960, mode: 'list' });
      const model = await activePptxInstance.preview(ab);
      const slideWrappers = Array.from(mountEl.querySelectorAll('[class*="pptx-preview-slide-wrapper-"]'));
      const total = slideWrappers.length || model?.slides?.length || 0;
      const actualW = slideWrappers[0]?.offsetWidth || model?.width || 960;

      slideWrappers.forEach((sw, idx) => {
        sw.id = `pptx-canvas-slide-${idx + 1}`;
        const lbl = document.createElement('div');
        lbl.className = 'pptx-hf-label';
        lbl.style.width = `${sw.offsetWidth || actualW}px`;
        lbl.innerHTML = `<span>第 ${idx + 1} / ${total} 页</span>`;
        sw.parentNode.insertBefore(lbl, sw);
      });

      currentPlainText = (mountEl.innerText || mountEl.textContent || '').trim();
      elFileMeta.textContent = `${formatBytes(pptxBytes.length)} · ${total} 页幻灯片`;

      if (total > 1) {
        elSubbar.classList.remove('hidden');
        elSubbar.innerHTML = Array.from({ length: total }, (_, i) => {
          const n = i + 1;
          return `<button type="button" class="sheet-tab" data-cslide="${n}">P${n}</button>`;
        }).join('');
        elSubbar.querySelectorAll('.sheet-tab').forEach((btn) => {
          btn.addEventListener('click', () => {
            const target = document.getElementById(`pptx-canvas-slide-${btn.dataset.cslide}`);
            if (target) target.scrollIntoView({ behavior: 'smooth', block: 'start' });
          });
        });
      } else {
        elSubbar.classList.add('hidden');
      }

      updatePptxCanvasZoom();
      if (query) applyHighlightsIn(mountEl, query);
      return;
    } catch {
      destroyPptxInstance();
      pptxMode = 'outline';
      elBtnModeB.classList.add('active');
      elBtnModeA.classList.remove('active');
    }
  }

  if (activeSlides.length === 0) {
    await parsePptxOutline(pptxBytes);
  }
  elFileMeta.textContent = `${formatBytes(pptxBytes.length)} · ${activeSlides.length} 页幻灯片`;
  if (activeSlides.length > 1) {
    elSubbar.classList.remove('hidden');
    elSubbar.innerHTML = activeSlides
      .map(
        (s) =>
          `<button type="button" class="sheet-tab" data-slide="${s.index}">P${s.index}${
            s.title ? ' ' + escapeHtml(s.title.slice(0, 10)) : ''
          }</button>`,
      )
      .join('');
    elSubbar.querySelectorAll('.sheet-tab').forEach((btn) => {
      btn.addEventListener('click', () => {
        const card = document.getElementById(`slide-${btn.dataset.slide}`);
        if (card) card.scrollIntoView({ behavior: 'smooth', block: 'start' });
      });
    });
  } else {
    elSubbar.classList.add('hidden');
  }
  paintSlides(query);
}

async function parsePptxOutline(bytes) {
  const zip = await JSZip.loadAsync(bytes);
  const parser = new DOMParser();

  let slidePaths = [];
  const presFile = zip.file('ppt/presentation.xml');
  const presRelsFile = zip.file('ppt/_rels/presentation.xml.rels');
  if (presFile && presRelsFile) {
    const presDoc = parser.parseFromString(await presFile.async('string'), 'application/xml');
    const relsDoc = parser.parseFromString(await presRelsFile.async('string'), 'application/xml');
    const relMap = new Map();
    relsDoc.querySelectorAll('Relationship').forEach((r) => {
      relMap.set(r.getAttribute('Id'), r.getAttribute('Target'));
    });
    const sldIds = Array.from(presDoc.getElementsByTagName('*')).filter((el) => el.localName === 'sldId');
    for (const s of sldIds) {
      const rId =
        s.getAttribute('r:id') ||
        s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      const target = relMap.get(rId);
      if (target) slidePaths.push(resolveZipPath('ppt', target));
    }
  }
  if (slidePaths.length === 0) {
    slidePaths = Object.keys(zip.files)
      .filter((k) => /^ppt\/slides\/slide\d+\.xml$/i.test(k))
      .sort((a, b) => Number(a.match(/slide(\d+)/i)?.[1] || 0) - Number(b.match(/slide(\d+)/i)?.[1] || 0));
  }

  activeSlides = [];
  const plainChunks = [];

  for (let i = 0; i < slidePaths.length; i++) {
    const path = slidePaths[i];
    const sFile = zip.file(path);
    if (!sFile) continue;
    const sDoc = parser.parseFromString(await sFile.async('string'), 'application/xml');

    const relPath = path.replace(/^ppt\/slides\//, 'ppt/slides/_rels/') + '.rels';
    const relFile = zip.file(relPath);
    const relMap = new Map();
    let notesPath = '';
    if (relFile) {
      const rDoc = parser.parseFromString(await relFile.async('string'), 'application/xml');
      rDoc.querySelectorAll('Relationship').forEach((r) => {
        const id = r.getAttribute('Id');
        const target = r.getAttribute('Target') || '';
        const type = r.getAttribute('Type') || '';
        relMap.set(id, resolveZipPath('ppt/slides', target));
        if (type.includes('notesSlide')) notesPath = resolveZipPath('ppt/slides', target);
      });
    }

    let title = '';
    const paras = [];
    const tables = [];
    const images = [];

    const spNodes = Array.from(sDoc.getElementsByTagName('*')).filter((el) => el.localName === 'sp');
    for (const sp of spNodes) {
      const ph = Array.from(sp.getElementsByTagName('*')).find((el) => el.localName === 'ph');
      const phType = ph?.getAttribute('type') || '';
      const isTitle = phType === 'title' || phType === 'ctrTitle';
      const pNodes = Array.from(sp.getElementsByTagName('*')).filter((el) => el.localName === 'p');
      for (const p of pNodes) {
        const pPr = Array.from(p.children).find((el) => el.localName === 'pPr');
        const lvl = Number(pPr?.getAttribute('lvl') || 0);
        const text = Array.from(p.getElementsByTagName('*'))
          .filter((el) => el.localName === 't')
          .map((t) => t.textContent || '')
          .join('')
          .trim();
        if (!text) continue;
        if (isTitle && !title) title = text;
        else paras.push({ text, lvl: Math.min(lvl, 3) });
      }
    }

    const tblNodes = Array.from(sDoc.getElementsByTagName('*')).filter((el) => el.localName === 'tbl');
    for (const tbl of tblNodes) {
      const trs = Array.from(tbl.children).filter((el) => el.localName === 'tr');
      const grid = trs.map((tr) =>
        Array.from(tr.children)
          .filter((el) => el.localName === 'tc')
          .map((tc) =>
            Array.from(tc.getElementsByTagName('*'))
              .filter((el) => el.localName === 't')
              .map((t) => t.textContent || '')
              .join('')
              .trim(),
          ),
      );
      if (grid.length) tables.push(grid);
    }

    const blipNodes = Array.from(sDoc.getElementsByTagName('*')).filter((el) => el.localName === 'blip');
    const seenImg = new Set();
    for (const blip of blipNodes) {
      const embed =
        blip.getAttribute('r:embed') ||
        blip.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed');
      const imgPath = relMap.get(embed);
      if (!imgPath || seenImg.has(imgPath)) continue;
      seenImg.add(imgPath);
      const extImg = getExt(imgPath);
      if (!['png', 'jpg', 'jpeg', 'gif', 'webp', 'svg'].includes(extImg)) continue;
      const imgFile = zip.file(imgPath);
      if (!imgFile) continue;
      const imgBytes = await imgFile.async('uint8array');
      if (imgBytes.length > 3 * 1024 * 1024) continue;
      images.push(`data:${guessImgMime(imgPath)};base64,${uint8ArrayToBase64(imgBytes)}`);
    }

    let notes = '';
    if (notesPath && zip.file(notesPath)) {
      const nDoc = parser.parseFromString(await zip.file(notesPath).async('string'), 'application/xml');
      notes = Array.from(nDoc.getElementsByTagName('*'))
        .filter((el) => el.localName === 't')
        .map((t) => t.textContent || '')
        .join(' ')
        .trim();
    }

    activeSlides.push({ index: i + 1, title, paras, tables, images, notes });
    plainChunks.push(
      `--- Slide ${i + 1} ---\n${title ? title + '\n' : ''}${paras.map((p) => p.text).join('\n')}${
        notes ? `\n[Notes] ${notes}` : ''
      }`,
    );
  }

  currentPlainText = plainChunks.join('\n\n');
}

function paintSlides(query) {
  const qLower = query.toLowerCase();
  const list = qLower
    ? activeSlides.filter(
        (s) =>
          s.title.toLowerCase().includes(qLower) ||
          s.paras.some((p) => p.text.toLowerCase().includes(qLower)) ||
          s.tables.some((t) => t.some((r) => r.some((c) => c.toLowerCase().includes(qLower)))) ||
          s.notes.toLowerCase().includes(qLower),
      )
    : activeSlides;

  elSearchCount.textContent = query ? `${list.length}/${activeSlides.length} 页` : '';

  if (list.length === 0) {
    showStatus('没有匹配搜索词的幻灯片', false);
    return;
  }

  elViewport.innerHTML = `<div class="pptx-wrap">${list
    .map((s) => {
      const titleHtml = s.title ? `<h2 class="slide-title">${highlightText(s.title, query)}</h2>` : '';
      const parasHtml = s.paras
        .map((p) => `<p class="slide-para lvl-${p.lvl}">${highlightText(p.text, query)}</p>`)
        .join('');
      const tablesHtml = s.tables
        .map(
          (tbl) =>
            `<table class="slide-table">${tbl
              .map((row) => `<tr>${row.map((c) => `<td>${highlightText(c, query)}</td>`).join('')}</tr>`)
              .join('')}</table>`,
        )
        .join('');
      const imgsHtml = s.images.length
        ? `<div class="slide-media">${s.images.map((src) => `<img src="${src}" alt="slide image" />`).join('')}</div>`
        : '';
      const notesHtml = s.notes
        ? `<details class="slide-notes"><summary>演讲者备注</summary><p>${highlightText(s.notes, query)}</p></details>`
        : '';
      return `<section id="slide-${s.index}" class="slide-card">
        <div class="slide-header"><span class="slide-num">第 ${s.index} 页</span><span>${s.images.length ? `图片 ${s.images.length}` : ''}</span></div>
        <div class="slide-body">${titleHtml}${parasHtml}${tablesHtml}${imgsHtml}${
          !titleHtml && !parasHtml && !tablesHtml && !imgsHtml ? '<p class="file-meta">（此页无可提取文字或图片）</p>' : ''
        }</div>
        ${notesHtml}
      </section>`;
    })
    .join('')}</div>`;
}

// ---------- HTML ----------
async function renderHtmlFile(bytes) {
  htmlRawText = decodeTextSmart(bytes);
  htmlMode = 'preview';
  elBtnModeA.textContent = '预览';
  elBtnModeB.textContent = '源码';
  elModeSwitch.classList.remove('hidden');
  elBtnModeA.classList.add('active');
  elBtnModeB.classList.remove('active');
  elFileMeta.textContent = `${formatBytes(bytes.length)} · ${htmlRawText.split(/\r?\n/).length} 行`;
  paintHtmlFile();
}

function paintHtmlFile() {
  if (htmlMode === 'source') {
    currentPlainText = htmlRawText;
    elViewport.innerHTML = `<pre class="source-pre">${escapeHtml(htmlRawText)}</pre>`;
    return;
  }
  const { styles, bodyHtml, plainText } = sanitizeHtmlForShadow(htmlRawText);
  currentPlainText = plainText || htmlRawText;
  elViewport.innerHTML = `<div class="html-banner">安全离线预览模式：已禁用外部联网与脚本执行（点右上角「源码」查看原始 HTML）</div><div id="html-host" class="html-shadow-host"></div>`;
  const host = document.getElementById('html-host');
  const shadow = host.attachShadow({ mode: 'open' });
  shadow.innerHTML = `<style>:host{all:initial;display:block;font-family:system-ui,-apple-system,"Microsoft YaHei",sans-serif;color:#1f2328;line-height:1.6;} img,svg{max-width:100%;height:auto;} table{border-collapse:collapse;} ${styles}</style>${bodyHtml}`;
}

// ---------- MAIN LOADER ----------
async function loadFile(fileInfo, forceReload = false) {
  if (!fileInfo || !fileInfo.resourceUri) {
    showStatus('请在工作区点击任意 .docx / .xlsx / .xls / .csv / .pptx / .html 文件进行离线预览。', false);
    return;
  }
  const now = Date.now();
  if (!forceReload && fileInfo.resourceUri === currentUri && now - lastLoadStamp < 1200) return;
  currentUri = fileInfo.resourceUri;
  lastLoadStamp = now;
  const seq = ++activeLoadSeq;

  const name = fileInfo.name || decodeURIComponent(fileInfo.resourceUri.split('/').pop() || 'file');
  const ext = getExt(name);
  currentExt = ext;
  docScale = 1;
  document.documentElement.style.setProperty('--doc-scale', '1');
  resetToolbar(name, ext, 0);
  showStatus(`正在离线解析 ${name} ...`, true);

  try {
    const res = await app.request(
      { method: 'resources/read', params: { uri: fileInfo.resourceUri } },
      ReadResourceResultSchema,
    );
    if (seq !== activeLoadSeq) return;
    const first = res.contents?.[0];
    if (!first) throw new Error('宿主未返回文件内容');

    let bytes;
    if (typeof first.blob === 'string') {
      bytes = base64ToUint8Array(first.blob);
    } else if (typeof first.text === 'string') {
      bytes = new TextEncoder().encode(first.text);
    } else {
      throw new Error('文件内容为空或格式不受支持');
    }

    elFileMeta.textContent = formatBytes(bytes.length);
    destroyPptxInstance();
    activeWorkbook = null;
    activeSlides = [];
    activeDocxHtml = '';
    docxBytes = null;
    pptxBytes = null;

    if (ext === 'docx') {
      await renderDocx(bytes, seq);
    } else if (ext === 'xlsx' || ext === 'xls' || ext === 'csv') {
      await renderSpreadsheet(bytes, ext);
    } else if (ext === 'pptx') {
      await renderPptx(bytes);
    } else if (ext === 'html' || ext === 'htm') {
      await renderHtmlFile(bytes);
    } else {
      showError('暂不支持的文件格式', `扩展名 .${ext} 不在 Local Preview 支持列表中。`);
    }
  } catch (err) {
    if (seq !== activeLoadSeq) return;
    const msg = err?.message || String(err);
    showError(
      '无法预览此文件',
      msg.includes('10') || msg.toLowerCase().includes('size')
        ? `文件可能超过 Antigravity 10 MiB 预览上限：${msg}`
        : msg,
    );
  }
}

// ---------- UI EVENTS ----------
let searchTimer = null;
elSearchInput.addEventListener('input', () => {
  clearTimeout(searchTimer);
  searchTimer = setTimeout(() => {
    const q = elSearchInput.value.trim();
    if (activeWorkbook) paintSheet(q);
    else if (currentExt === 'pptx') {
      if (pptxMode === 'canvas') {
        applyHighlightsIn(document.getElementById('pptx-hf-mount'), q);
      } else {
        paintSlides(q);
      }
    } else if (currentExt === 'docx') {
      const target =
        docxMode === 'fidelity'
          ? document.getElementById('docx-hf-body')
          : document.getElementById('docx-article');
      applyHighlightsIn(target, q);
    }
  }, 150);
});

elSearchInput.addEventListener('keydown', (e) => {
  if (e.key === 'Enter' && searchMarks.length > 0) {
    e.preventDefault();
    focusSearchMark(e.shiftKey ? searchMarkIdx - 1 : searchMarkIdx + 1);
  }
});

elBtnModeA.addEventListener('click', () => {
  elBtnModeA.classList.add('active');
  elBtnModeB.classList.remove('active');
  if (currentExt === 'docx') {
    if (docxMode !== 'fidelity') {
      docxMode = 'fidelity';
      paintDocxMode();
    }
  } else if (currentExt === 'pptx') {
    if (pptxMode !== 'canvas') {
      pptxMode = 'canvas';
      paintPptxMode();
    }
  } else {
    htmlMode = 'preview';
    paintHtmlFile();
  }
});

elBtnModeB.addEventListener('click', () => {
  elBtnModeB.classList.add('active');
  elBtnModeA.classList.remove('active');
  if (currentExt === 'docx') {
    if (docxMode !== 'clean') {
      docxMode = 'clean';
      paintDocxMode();
    }
  } else if (currentExt === 'pptx') {
    if (pptxMode !== 'outline') {
      pptxMode = 'outline';
      paintPptxMode();
    }
  } else {
    htmlMode = 'source';
    paintHtmlFile();
  }
});

function applyZoomDelta(delta) {
  docScale = Math.min(2.0, Math.max(0.55, +(docScale + delta).toFixed(2)));
  document.documentElement.style.setProperty('--doc-scale', String(docScale));
  if (currentExt === 'docx' && docxMode === 'fidelity') updateDocxFidelityZoom();
  else if (currentExt === 'pptx' && pptxMode === 'canvas') updatePptxCanvasZoom();
}

elBtnZoomOut.addEventListener('click', () => applyZoomDelta(-0.1));
elBtnZoomIn.addEventListener('click', () => applyZoomDelta(0.1));

elViewport.addEventListener(
  'wheel',
  (e) => {
    if (e.ctrlKey || e.metaKey) {
      e.preventDefault();
      applyZoomDelta(e.deltaY < 0 ? 0.08 : -0.08);
    }
  },
  { passive: false },
);

elBtnCopy.addEventListener('click', async () => {
  if (!currentPlainText) return;
  try {
    await navigator.clipboard.writeText(currentPlainText);
    const old = elBtnCopy.textContent;
    elBtnCopy.textContent = '已复制';
    setTimeout(() => {
      elBtnCopy.textContent = old;
    }, 1200);
  } catch {
    elBtnCopy.textContent = '复制失败';
    setTimeout(() => {
      elBtnCopy.textContent = '复制文本';
    }, 1200);
  }
});

function applyHostContext(ctx) {
  if (!ctx) return;
  if (ctx.theme) {
    applyDocumentTheme(ctx.theme);
    document.documentElement.setAttribute('data-theme', ctx.theme);
  }
  if (ctx.styles?.variables) {
    applyHostStyleVariables(ctx.styles.variables);
  }
}

app.ontoolinput = ({ arguments: args }) => {
  if (args?.file?.resourceUri) loadFile(args.file, true);
};

app.ontoolresult = (result) => {
  const file = result?.structuredContent?.file;
  if (file?.resourceUri) loadFile(file, false);
};

app.onhostcontextchanged = (ctx) => applyHostContext(ctx);

app
  .connect()
  .then(() => {
    applyHostContext(app.getHostContext());
  })
  .catch((err) => {
    showError('连接宿主失败', err?.message || String(err));
  });
