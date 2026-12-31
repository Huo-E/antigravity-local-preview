import { copyFileSync, existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import * as esbuild from 'esbuild';

const __dirname = dirname(fileURLToPath(import.meta.url));
const rootDir = resolve(__dirname, '..');
const shouldInstall = process.argv.includes('--install') || Boolean(process.env.LOCAL_PREVIEW_PLUGIN_DIR);
const installDir = process.env.LOCAL_PREVIEW_PLUGIN_DIR
  ? resolve(process.env.LOCAL_PREVIEW_PLUGIN_DIR)
  : resolve(homedir(), '.gemini', 'config', 'plugins', 'local-preview');

mkdirSync(resolve(rootDir, 'server'), { recursive: true });
mkdirSync(resolve(rootDir, 'dist'), { recursive: true });
mkdirSync(resolve(rootDir, 'assets'), { recursive: true });

// Helper injected into pptx-preview for OMML (<a14:m><m:oMath>) -> native W3C MathML rendering + JPEG/PNG/GIF dimensions
const HELPER_CODE = `
function __lpGetImgDim(dataUri) {
  try {
    if (typeof dataUri !== "string") return null;
    var b64 = dataUri.split(",")[1] || "";
    var raw = atob(b64.slice(0, 65536));
    var n = raw.length;
    if (n < 24) return null;
    var b0 = raw.charCodeAt(0), b1 = raw.charCodeAt(1);
    if (b0 === 137 && b1 === 80) {
      return {
        w: ((raw.charCodeAt(16) << 24) | (raw.charCodeAt(17) << 16) | (raw.charCodeAt(18) << 8) | raw.charCodeAt(19)) >>> 0,
        h: ((raw.charCodeAt(20) << 24) | (raw.charCodeAt(21) << 16) | (raw.charCodeAt(22) << 8) | raw.charCodeAt(23)) >>> 0,
      };
    }
    if (b0 === 71 && b1 === 73) {
      return {
        w: raw.charCodeAt(6) | (raw.charCodeAt(7) << 8),
        h: raw.charCodeAt(8) | (raw.charCodeAt(9) << 8),
      };
    }
    if (b0 === 255 && b1 === 216) {
      var pos = 2;
      while (pos + 9 < n) {
        if (raw.charCodeAt(pos) !== 255) { pos++; continue; }
        var marker = raw.charCodeAt(pos + 1);
        while (marker === 255 && pos + 2 < n) { pos++; marker = raw.charCodeAt(pos + 1); }
        if (marker === 217 || marker === 218) break;
        var len = (raw.charCodeAt(pos + 2) << 8) | raw.charCodeAt(pos + 3);
        if (marker >= 192 && marker <= 207 && marker !== 196 && marker !== 200 && marker !== 204) {
          return {
            h: (raw.charCodeAt(pos + 5) << 8) | raw.charCodeAt(pos + 6),
            w: (raw.charCodeAt(pos + 7) << 8) | raw.charCodeAt(pos + 8),
          };
        }
        if (len < 2) break;
        pos += 2 + len;
      }
    }
  } catch (_e) {}
  return null;
}

function __lpMathEl(tag) {
  return document.createElementNS("http://www.w3.org/1998/Math/MathML", tag);
}

function __lpOrderedMathChildren(obj) {
  if (!obj || typeof obj !== "object") return [];
  var skip = {
    attrs: 1, "m:rPr": 1, "m:dPr": 1, "m:fPr": 1, "m:naryPr": 1, "m:mPr": 1,
    "m:sSupPr": 1, "m:sSubPr": 1, "m:sSubSupPr": 1, "m:radPr": 1, "m:accPr": 1,
    "m:barPr": 1, "m:funcPr": 1, "m:limLowPr": 1, "m:limUppPr": 1, "m:oMathParaPr": 1,
    "m:ctrlPr": 1, "m:eqArrPr": 1, "a:rPr": 1
  };
  var list = [];
  var keys = Object.keys(obj);
  for (var i = 0; i < keys.length; i++) {
    var k = keys[i];
    if (skip[k] || k.indexOf("m:") !== 0) continue;
    var val = obj[k];
    var arr = Array.isArray(val) ? val : [val];
    for (var j = 0; j < arr.length; j++) {
      var item = arr[j];
      if (item === undefined || item === null) continue;
      var ord = (item && typeof item === "object" && item.attrs && item.attrs.order) ? item.attrs.order : (i * 1000 + j);
      list.push({ tag: k, node: item, order: ord });
    }
  }
  list.sort(function (a, b) { return a.order - b.order; });
  return list;
}

function __lpAttr(obj, path) {
  var cur = obj;
  for (var i = 0; i < path.length; i++) {
    if (!cur || typeof cur !== "object") return undefined;
    cur = cur[path[i]];
  }
  return cur;
}

function __lpBuildMathGroup(obj) {
  var row = __lpMathEl("mrow");
  if (!obj) return row;
  if (typeof obj === "string") {
    var mi = __lpMathEl("mtext");
    mi.textContent = obj;
    row.appendChild(mi);
    return row;
  }
  var kids = __lpOrderedMathChildren(obj);
  for (var i = 0; i < kids.length; i++) {
    var el = __lpBuildMathNode(kids[i].tag, kids[i].node);
    if (el) row.appendChild(el);
  }
  return row.childNodes.length === 1 ? row.firstChild : row;
}

function __lpBuildMathRun(node) {
  var raw = typeof node["m:t"] === "string" ? node["m:t"] : (node["m:t"] && typeof node["m:t"].text === "string" ? node["m:t"].text : "");
  if (!raw) return null;
  var sty = __lpAttr(node, ["m:rPr", "m:sty", "attrs", "m:val"]);
  var nor = node["m:rPr"] && node["m:rPr"]["m:nor"] !== undefined;
  var row = __lpMathEl("mrow");
  if (nor) {
    var mt = __lpMathEl("mtext");
    mt.textContent = raw;
    return mt;
  }
  var tokens = raw.match(/\\d+(?:\\.\\d+)?|[A-Za-z]+|[\\u4e00-\\u9fff]+|\\s+|./g) || [raw];
  for (var i = 0; i < tokens.length; i++) {
    var tk = tokens[i];
    if (/^\\s+$/.test(tk)) {
      var sp = __lpMathEl("mspace");
      sp.setAttribute("width", "0.22em");
      row.appendChild(sp);
    } else if (/^\\d+(?:\\.\\d+)?$/.test(tk)) {
      var mn = __lpMathEl("mn");
      mn.textContent = tk;
      row.appendChild(mn);
    } else if (/^[A-Za-z]+$/.test(tk)) {
      var mi = __lpMathEl("mi");
      mi.textContent = tk;
      if (sty === "p" || sty === "b") mi.setAttribute("mathvariant", sty === "b" ? "bold" : "normal");
      else if (sty === "bi") mi.setAttribute("mathvariant", "bold-italic");
      row.appendChild(mi);
    } else if (/^[\\u4e00-\\u9fff]+$/.test(tk)) {
      var mtxt = __lpMathEl("mtext");
      mtxt.textContent = tk;
      row.appendChild(mtxt);
    } else {
      var mo = __lpMathEl("mo");
      mo.textContent = tk;
      row.appendChild(mo);
    }
  }
  return row.childNodes.length === 1 ? row.firstChild : row;
}

function __lpBuildMathNode(tag, node) {
  if (!node) return null;
  if (tag === "m:oMathPara" || tag === "m:oMath" || tag === "m:e") {
    return __lpBuildMathGroup(node);
  }
  if (tag === "m:r") return __lpBuildMathRun(node);
  if (tag === "m:f") {
    var mf = __lpMathEl("mfrac");
    var fType = __lpAttr(node, ["m:fPr", "m:type", "attrs", "m:val"]);
    if (fType === "noBar") mf.setAttribute("linethickness", "0");
    mf.appendChild(__lpBuildMathGroup(node["m:num"]));
    mf.appendChild(__lpBuildMathGroup(node["m:den"]));
    return mf;
  }
  if (tag === "m:sSup") {
    var ms = __lpMathEl("msup");
    ms.appendChild(__lpBuildMathGroup(node["m:e"]));
    ms.appendChild(__lpBuildMathGroup(node["m:sup"]));
    return ms;
  }
  if (tag === "m:sSub") {
    var msub = __lpMathEl("msub");
    msub.appendChild(__lpBuildMathGroup(node["m:e"]));
    msub.appendChild(__lpBuildMathGroup(node["m:sub"]));
    return msub;
  }
  if (tag === "m:sSubSup") {
    var mss = __lpMathEl("msubsup");
    mss.appendChild(__lpBuildMathGroup(node["m:e"]));
    mss.appendChild(__lpBuildMathGroup(node["m:sub"]));
    mss.appendChild(__lpBuildMathGroup(node["m:sup"]));
    return mss;
  }
  if (tag === "m:rad") {
    var degHide = __lpAttr(node, ["m:radPr", "m:degHide", "attrs", "m:val"]) === "1" || !node["m:deg"];
    if (degHide) {
      var msq = __lpMathEl("msqrt");
      msq.appendChild(__lpBuildMathGroup(node["m:e"]));
      return msq;
    }
    var mr = __lpMathEl("mroot");
    mr.appendChild(__lpBuildMathGroup(node["m:e"]));
    mr.appendChild(__lpBuildMathGroup(node["m:deg"]));
    return mr;
  }
  if (tag === "m:d") {
    var row = __lpMathEl("mrow");
    var beg = __lpAttr(node, ["m:dPr", "m:begChr", "attrs", "m:val"]);
    var end = __lpAttr(node, ["m:dPr", "m:endChr", "attrs", "m:val"]);
    var sep = __lpAttr(node, ["m:dPr", "m:sepChr", "attrs", "m:val"]);
    if (beg === undefined) beg = "(";
    if (end === undefined) end = ")";
    if (sep === undefined) sep = ",";
    if (beg) {
      var ob = __lpMathEl("mo");
      ob.setAttribute("stretchy", "true");
      ob.textContent = beg;
      row.appendChild(ob);
    }
    var es = node["m:e"] ? (Array.isArray(node["m:e"]) ? node["m:e"] : [node["m:e"]]) : [];
    for (var i = 0; i < es.length; i++) {
      if (i > 0 && sep) {
        var os = __lpMathEl("mo");
        os.textContent = sep;
        row.appendChild(os);
      }
      row.appendChild(__lpBuildMathGroup(es[i]));
    }
    if (end) {
      var oe = __lpMathEl("mo");
      oe.setAttribute("stretchy", "true");
      oe.textContent = end;
      row.appendChild(oe);
    }
    return row;
  }
  if (tag === "m:m") {
    var tbl = __lpMathEl("mtable");
    var mrs = node["m:mr"] ? (Array.isArray(node["m:mr"]) ? node["m:mr"] : [node["m:mr"]]) : [];
    for (var r = 0; r < mrs.length; r++) {
      var mtr = __lpMathEl("mtr");
      var cells = mrs[r]["m:e"] ? (Array.isArray(mrs[r]["m:e"]) ? mrs[r]["m:e"] : [mrs[r]["m:e"]]) : [];
      for (var k = 0; k < cells.length; k++) {
        var mtd = __lpMathEl("mtd");
        mtd.appendChild(__lpBuildMathGroup(cells[k]));
        mtr.appendChild(mtd);
      }
      tbl.appendChild(mtr);
    }
    return tbl;
  }
  if (tag === "m:nary") {
    var row = __lpMathEl("mrow");
    var chr = __lpAttr(node, ["m:naryPr", "m:chr", "attrs", "m:val"]) || "\\u222b";
    var limLoc = __lpAttr(node, ["m:naryPr", "m:limLoc", "attrs", "m:val"]) || "undOvr";
    var subHide = __lpAttr(node, ["m:naryPr", "m:subHide", "attrs", "m:val"]) === "1";
    var supHide = __lpAttr(node, ["m:naryPr", "m:supHide", "attrs", "m:val"]) === "1";
    var op = __lpMathEl("mo");
    op.setAttribute("largeop", "true");
    op.textContent = chr;
    var hasSub = !subHide && node["m:sub"];
    var hasSup = !supHide && node["m:sup"];
    var opWrap = op;
    if (hasSub && hasSup) {
      opWrap = __lpMathEl(limLoc === "subSup" ? "msubsup" : "munderover");
      opWrap.appendChild(op);
      opWrap.appendChild(__lpBuildMathGroup(node["m:sub"]));
      opWrap.appendChild(__lpBuildMathGroup(node["m:sup"]));
    } else if (hasSub) {
      opWrap = __lpMathEl(limLoc === "subSup" ? "msub" : "munder");
      opWrap.appendChild(op);
      opWrap.appendChild(__lpBuildMathGroup(node["m:sub"]));
    } else if (hasSup) {
      opWrap = __lpMathEl(limLoc === "subSup" ? "msup" : "mover");
      opWrap.appendChild(op);
      opWrap.appendChild(__lpBuildMathGroup(node["m:sup"]));
    }
    row.appendChild(opWrap);
    if (node["m:e"]) row.appendChild(__lpBuildMathGroup(node["m:e"]));
    return row;
  }
  if (tag === "m:func") {
    var row = __lpMathEl("mrow");
    if (node["m:fName"]) row.appendChild(__lpBuildMathGroup(node["m:fName"]));
    if (node["m:e"]) row.appendChild(__lpBuildMathGroup(node["m:e"]));
    return row;
  }
  if (tag === "m:limLow" || tag === "m:limUpp") {
    var el = __lpMathEl(tag === "m:limLow" ? "munder" : "mover");
    el.appendChild(__lpBuildMathGroup(node["m:e"]));
    el.appendChild(__lpBuildMathGroup(node["m:lim"]));
    return el;
  }
  if (tag === "m:acc") {
    var ov = __lpMathEl("mover");
    ov.setAttribute("accent", "true");
    ov.appendChild(__lpBuildMathGroup(node["m:e"]));
    var ch = __lpMathEl("mo");
    ch.textContent = __lpAttr(node, ["m:accPr", "m:chr", "attrs", "m:val"]) || "^";
    ov.appendChild(ch);
    return ov;
  }
  if (tag === "m:bar") {
    var pos = __lpAttr(node, ["m:barPr", "m:pos", "attrs", "m:val"]) || "top";
    var el = __lpMathEl(pos === "bot" ? "munder" : "mover");
    el.appendChild(__lpBuildMathGroup(node["m:e"]));
    var mo = __lpMathEl("mo");
    mo.setAttribute("stretchy", "true");
    mo.textContent = "\\u00af";
    el.appendChild(mo);
    return el;
  }
  if (tag === "m:eqArr") {
    var tbl = __lpMathEl("mtable");
    var es = node["m:e"] ? (Array.isArray(node["m:e"]) ? node["m:e"] : [node["m:e"]]) : [];
    for (var i = 0; i < es.length; i++) {
      var mtr = __lpMathEl("mtr");
      var mtd = __lpMathEl("mtd");
      mtd.appendChild(__lpBuildMathGroup(es[i]));
      mtr.appendChild(mtd);
      tbl.appendChild(mtr);
    }
    return tbl;
  }
  return __lpBuildMathGroup(node);
}

function __lpFindMathStyle(node) {
  if (!node || typeof node !== "object") return null;
  if (node["a:rPr"]) return node["a:rPr"];
  var keys = Object.keys(node);
  for (var i = 0; i < keys.length; i++) {
    var v = node[keys[i]];
    if (Array.isArray(v)) {
      for (var j = 0; j < v.length; j++) {
        var r = __lpFindMathStyle(v[j]);
        if (r) return r;
      }
    } else if (v && typeof v === "object") {
      var r2 = __lpFindMathStyle(v);
      if (r2) return r2;
    }
  }
  return null;
}

function __lpRenderMath(mathObj, inheritStyle, formatColor) {
  var wrap = document.createElement("span");
  wrap.className = "lp-omml-math";
  wrap.style.display = "inline-flex";
  wrap.style.alignItems = "center";
  wrap.style.verticalAlign = "middle";
  var math = __lpMathEl("math");
  var isPara = !!(mathObj && mathObj["m:oMathPara"]);
  if (isPara) math.setAttribute("display", "block");
  var root = mathObj["m:oMathPara"] || mathObj["m:oMath"] || mathObj;
  math.appendChild(__lpBuildMathGroup(root));
  var rpr = __lpFindMathStyle(root);
  var sz = (rpr && rpr.attrs && rpr.attrs.sz) ? parseInt(rpr.attrs.sz) / 100 : (inheritStyle && inheritStyle.size) || 14;
  wrap.style.fontSize = sz + "px";
  var srgb = __lpAttr(rpr, ["a:solidFill", "a:srgbClr", "attrs", "val"]);
  if (srgb) wrap.style.color = "#" + srgb;
  else if (inheritStyle && inheritStyle.color && formatColor) {
    var col = formatColor(inheritStyle.color);
    if (col) wrap.style.color = col;
  }
  wrap.appendChild(math);
  return wrap;
}
`;

// Universal OOXML engine helpers injected into docx-preview
const DOCX_HELPER_CODE = `
function __lpWmfToSvgDataUri(u8) {
  try {
    if (!u8 || u8.length < 40) return null;
    var dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    var off = 0, bx0 = 0, by0 = 0, bx1 = 1000, by1 = 1000;
    if (dv.getUint32(0, true) === 0x9ac6cdd7) {
      bx0 = dv.getInt16(6, true);
      by0 = dv.getInt16(8, true);
      bx1 = dv.getInt16(10, true);
      by1 = dv.getInt16(12, true);
      off = 22;
    }
    off += 18;
    var winOrgX = bx0, winOrgY = by0, winExtX = (bx1 - bx0) || 1000, winExtY = (by1 - by0) || 1000;
    var hasWin = false, polyFill = "evenodd", curX = 0, curY = 0;
    var gdi = [], pen = { style: 0, width: 1, color: "#000000" }, brush = { style: 0, color: "#000000" };
    function putObj(o) {
      for (var i = 0; i < gdi.length; i++) { if (gdi[i] === null) { gdi[i] = o; return; } }
      gdi.push(o);
    }
    function rgb(pos) {
      var r = u8[pos], g = u8[pos + 1], b = u8[pos + 2];
      return "#" + ((1 << 24) | (r << 16) | (g << 8) | b).toString(16).slice(1);
    }
    function esc(s) { return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/"/g, "&quot;"); }
    var shapes = [];
    while (off + 6 <= u8.length) {
      var words = dv.getUint32(off, true);
      var fn = dv.getUint16(off + 4, true);
      if (fn === 0 || words < 3 || off + words * 2 > u8.length) break;
      var p = off + 6;
      if (fn === 0x020b) { winOrgY = dv.getInt16(p, true); winOrgX = dv.getInt16(p + 2, true); hasWin = true; }
      else if (fn === 0x020c) { winExtY = dv.getInt16(p, true) || winExtY; winExtX = dv.getInt16(p + 2, true) || winExtX; hasWin = true; }
      else if (fn === 0x0106) { polyFill = dv.getUint16(p, true) === 2 ? "nonzero" : "evenodd"; }
      else if (fn === 0x02fa) { putObj({ kind: "pen", style: dv.getUint16(p, true) & 7, width: Math.max(1, Math.abs(dv.getInt16(p + 2, true))), color: rgb(p + 6) }); }
      else if (fn === 0x02fc) { putObj({ kind: "brush", style: dv.getUint16(p, true), color: rgb(p + 2) }); }
      else if (fn === 0x02fb) { putObj({ kind: "font", h: Math.abs(dv.getInt16(p, true)) || 12 }); }
      else if (fn === 0x01f7 || fn === 0x06fe || fn === 0x0142) { putObj({ kind: "other" }); }
      else if (fn === 0x012d) {
        var o = gdi[dv.getUint16(p, true)];
        if (o && o.kind === "pen") pen = o;
        else if (o && o.kind === "brush") brush = o;
      } else if (fn === 0x01f0) {
        var idx = dv.getUint16(p, true);
        if (idx < gdi.length) gdi[idx] = null;
      } else if (fn === 0x0214) {
        curY = dv.getInt16(p, true); curX = dv.getInt16(p + 2, true);
      } else if (fn === 0x0213) {
        var ny = dv.getInt16(p, true), nx = dv.getInt16(p + 2, true);
        if (pen.style !== 5) shapes.push('<line x1="' + curX + '" y1="' + curY + '" x2="' + nx + '" y2="' + ny + '" stroke="' + pen.color + '" stroke-width="' + pen.width + '"/>');
        curX = nx; curY = ny;
      } else if (fn === 0x0324 || fn === 0x0325) {
        var cnt = dv.getUint16(p, true), pts = [];
        for (var i = 0; i < cnt && p + 2 + i * 4 + 3 < off + words * 2; i++) {
          pts.push(dv.getInt16(p + 2 + i * 4, true) + "," + dv.getInt16(p + 4 + i * 4, true));
        }
        if (pts.length) {
          var fill = (fn === 0x0324 && brush.style !== 1) ? brush.color : "none";
          var strk = pen.style !== 5 ? pen.color : "none";
          var tag = fn === 0x0324 ? "polygon" : "polyline";
          shapes.push('<' + tag + ' points="' + pts.join(" ") + '" fill="' + fill + '" fill-rule="' + polyFill + '" stroke="' + strk + '" stroke-width="' + (strk === "none" ? 0 : pen.width) + '"/>');
        }
      } else if (fn === 0x0538) {
        var nPolys = dv.getUint16(p, true), counts = [], q = p + 2;
        for (var k = 0; k < nPolys; k++) { counts.push(dv.getUint16(q, true)); q += 2; }
        var dArr = [];
        for (var k2 = 0; k2 < nPolys; k2++) {
          for (var m = 0; m < counts[k2] && q + 3 < off + words * 2; m++) {
            dArr.push((m === 0 ? "M" : "L") + dv.getInt16(q, true) + " " + dv.getInt16(q + 2, true));
            q += 4;
          }
          dArr.push("Z");
        }
        if (dArr.length) {
          var fill2 = brush.style !== 1 ? brush.color : "none";
          var strk2 = pen.style !== 5 ? pen.color : "none";
          shapes.push('<path d="' + dArr.join(" ") + '" fill="' + fill2 + '" fill-rule="' + polyFill + '" stroke="' + strk2 + '" stroke-width="' + (strk2 === "none" ? 0 : pen.width) + '"/>');
        }
      } else if (fn === 0x041b || fn === 0x0418) {
        var bot = dv.getInt16(p, true), rgt = dv.getInt16(p + 2, true), top = dv.getInt16(p + 4, true), lft = dv.getInt16(p + 6, true);
        var fill3 = brush.style !== 1 ? brush.color : "none";
        var strk3 = pen.style !== 5 ? pen.color : "none";
        if (fn === 0x041b) {
          shapes.push('<rect x="' + Math.min(lft, rgt) + '" y="' + Math.min(top, bot) + '" width="' + Math.abs(rgt - lft) + '" height="' + Math.abs(bot - top) + '" fill="' + fill3 + '" stroke="' + strk3 + '" stroke-width="' + pen.width + '"/>');
        } else {
          shapes.push('<ellipse cx="' + ((lft + rgt) / 2) + '" cy="' + ((top + bot) / 2) + '" rx="' + (Math.abs(rgt - lft) / 2) + '" ry="' + (Math.abs(bot - top) / 2) + '" fill="' + fill3 + '" stroke="' + strk3 + '" stroke-width="' + pen.width + '"/>');
        }
      }
      off += words * 2;
    }
    if (!shapes.length) return null;
    var vx = hasWin ? winOrgX : bx0, vy = hasWin ? winOrgY : by0;
    var vw = hasWin ? winExtX : (bx1 - bx0), vh = hasWin ? winExtY : (by1 - by0);
    var tf = "";
    if (vw < 0) { vx += vw; vw = -vw; tf += " scale(-1,1)"; }
    if (vh < 0) { vy += vh; vh = -vh; tf += " scale(1,-1)"; }
    var svg = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="' + vx + ' ' + vy + ' ' + (vw || 100) + ' ' + (vh || 100) + '">' + (tf ? '<g transform="' + esc(tf.trim()) + '">' + shapes.join("") + '</g>' : shapes.join("")) + '</svg>';
    return "data:image/svg+xml;charset=utf-8," + encodeURIComponent(svg);
  } catch (_e) {
    return null;
  }
}

function __lpXmlKids(el, name) {
  var out = [];
  if (!el || !el.childNodes) return out;
  for (var i = 0; i < el.childNodes.length; i++) {
    var c = el.childNodes[i];
    if (c.nodeType === 1 && (!name || c.localName === name)) out.push(c);
  }
  return out;
}

function __lpXmlChild(el, name) {
  if (!el || !el.childNodes) return null;
  for (var i = 0; i < el.childNodes.length; i++) {
    var c = el.childNodes[i];
    if (c.nodeType === 1 && c.localName === name) return c;
  }
  return null;
}

function __lpXmlAttr(el, name) {
  if (!el || !el.attributes) return null;
  for (var i = 0; i < el.attributes.length; i++) {
    var a = el.attributes[i];
    if (a.localName === name) return a.value;
  }
  return null;
}

function __lpDocxMathNode(el, hFn) {
  var MNS = "http://www.w3.org/1998/Math/MathML";
  function mel(tag, props, children) {
    return hFn(Object.assign({ ns: MNS, tagName: tag, children: (children || []).filter(Boolean) }, props || {}));
  }
  function mgroup(container) {
    if (!container) return mel("mrow");
    var skip = {
      rPr: 1, dPr: 1, fPr: 1, naryPr: 1, mPr: 1, sSupPr: 1, sSubPr: 1,
      sSubSupPr: 1, sPrePr: 1, radPr: 1, accPr: 1, barPr: 1, funcPr: 1,
      limLowPr: 1, limUppPr: 1, oMathParaPr: 1, ctrlPr: 1, eqArrPr: 1,
      groupChrPr: 1, boxPr: 1, borderBoxPr: 1
    };
    var kids = [];
    for (var i = 0; i < container.childNodes.length; i++) {
      var c = container.childNodes[i];
      if (c.nodeType !== 1 || skip[c.localName]) continue;
      var built = mbuild(c);
      if (built) kids.push(built);
    }
    if (kids.length === 1) return kids[0];
    return mel("mrow", null, kids);
  }
  function mrun(rEl) {
    var tEl = __lpXmlChild(rEl, "t");
    var raw = tEl ? (tEl.textContent || "") : "";
    if (!raw) return null;
    var mrPr = __lpXmlChild(rEl, "rPr");
    var styEl = mrPr ? __lpXmlChild(mrPr, "sty") : null;
    var sty = styEl ? __lpXmlAttr(styEl, "val") : null;
    var nor = mrPr && __lpXmlChild(mrPr, "nor") !== null;
    if (nor) return mel("mtext", null, [raw]);
    var tokens = raw.match(/\\d+(?:\\.\\d+)?|[A-Za-z\\u0370-\\u03ff]+|[\\u4e00-\\u9fff\\u3000-\\u303f\\uff00-\\uffef]+|\\s+|./g) || [raw];
    var out = [];
    for (var i = 0; i < tokens.length; i++) {
      var tk = tokens[i];
      if (/^\\s+$/.test(tk)) {
        var sp = mel("mspace");
        sp.setAttribute("width", (Math.min(tk.length, 4) * 0.2) + "em");
        out.push(sp);
      } else if (/^\\d+(?:\\.\\d+)?$/.test(tk)) {
        out.push(mel("mn", null, [tk]));
      } else if (/^[A-Za-z\\u0370-\\u03ff]+$/.test(tk)) {
        var mi = mel("mi", null, [tk]);
        if (sty === "p") mi.setAttribute("mathvariant", "normal");
        else if (sty === "b") mi.setAttribute("mathvariant", "bold");
        else if (sty === "bi") mi.setAttribute("mathvariant", "bold-italic");
        out.push(mi);
      } else if (/^[\\u4e00-\\u9fff\\u3000-\\u303f\\uff00-\\uffef]+$/.test(tk)) {
        out.push(mel("mtext", null, [tk]));
      } else {
        out.push(mel("mo", null, [tk]));
      }
    }
    return out.length === 1 ? out[0] : mel("mrow", null, out);
  }
  function mbuild(node) {
    if (!node) return null;
    var ln = node.localName;
    if (ln === "oMathPara" || ln === "oMath" || ln === "e" || ln === "num" || ln === "den" || ln === "sub" || ln === "sup" || ln === "deg" || ln === "fName" || ln === "lim" || ln === "box") {
      return mgroup(node);
    }
    if (ln === "borderBox") {
      return mel("mrow", { style: { border: "1px solid currentColor", padding: "1pt 3pt" } }, [mgroup(__lpXmlChild(node, "e"))]);
    }
    if (ln === "r") return mrun(node);
    if (ln === "f") {
      var fPr = __lpXmlChild(node, "fPr");
      var fType = fPr && __lpXmlChild(fPr, "type") ? __lpXmlAttr(__lpXmlChild(fPr, "type"), "val") : null;
      if (fType === "lin") {
        return mel("mrow", null, [mgroup(__lpXmlChild(node, "num")), mel("mo", null, ["/"]), mgroup(__lpXmlChild(node, "den"))]);
      }
      var mf = mel("mfrac", null, [mgroup(__lpXmlChild(node, "num")), mgroup(__lpXmlChild(node, "den"))]);
      if (fType === "noBar") mf.setAttribute("linethickness", "0");
      return mf;
    }
    if (ln === "sSup") return mel("msup", null, [mgroup(__lpXmlChild(node, "e")), mgroup(__lpXmlChild(node, "sup"))]);
    if (ln === "sSub") return mel("msub", null, [mgroup(__lpXmlChild(node, "e")), mgroup(__lpXmlChild(node, "sub"))]);
    if (ln === "sSubSup") return mel("msubsup", null, [mgroup(__lpXmlChild(node, "e")), mgroup(__lpXmlChild(node, "sub")), mgroup(__lpXmlChild(node, "sup"))]);
    if (ln === "sPre") {
      return mel("mmultiscripts", null, [
        mgroup(__lpXmlChild(node, "e")),
        mel("mprescripts"),
        mgroup(__lpXmlChild(node, "sub")),
        mgroup(__lpXmlChild(node, "sup"))
      ]);
    }
    if (ln === "rad") {
      var radPr = __lpXmlChild(node, "radPr");
      var degHideEl = radPr ? __lpXmlChild(radPr, "degHide") : null;
      var degEl = __lpXmlChild(node, "deg");
      var hide = (degHideEl && (__lpXmlAttr(degHideEl, "val") ?? "1") !== "0") || !degEl || !(degEl.textContent || "").trim();
      if (hide) return mel("msqrt", null, [mgroup(__lpXmlChild(node, "e"))]);
      return mel("mroot", null, [mgroup(__lpXmlChild(node, "e")), mgroup(degEl)]);
    }
    if (ln === "d") {
      var dPr = __lpXmlChild(node, "dPr");
      var beg = dPr && __lpXmlChild(dPr, "begChr") ? (__lpXmlAttr(__lpXmlChild(dPr, "begChr"), "val") ?? "") : "(";
      var end = dPr && __lpXmlChild(dPr, "endChr") ? (__lpXmlAttr(__lpXmlChild(dPr, "endChr"), "val") ?? "") : ")";
      var sep = dPr && __lpXmlChild(dPr, "sepChr") ? (__lpXmlAttr(__lpXmlChild(dPr, "sepChr"), "val") ?? "") : "|";
      var es = __lpXmlKids(node, "e");
      var parts = [];
      if (beg) { var ob = mel("mo", null, [beg]); ob.setAttribute("stretchy", "true"); parts.push(ob); }
      for (var i = 0; i < es.length; i++) {
        if (i > 0 && sep) { var os = mel("mo", null, [sep]); os.setAttribute("stretchy", "true"); parts.push(os); }
        parts.push(mgroup(es[i]));
      }
      if (end) { var oe = mel("mo", null, [end]); oe.setAttribute("stretchy", "true"); parts.push(oe); }
      return mel("mrow", null, parts);
    }
    if (ln === "nary") {
      var nPr = __lpXmlChild(node, "naryPr");
      var chr = (nPr && __lpXmlChild(nPr, "chr") && __lpXmlAttr(__lpXmlChild(nPr, "chr"), "val")) || "\\u222b";
      var limLoc = (nPr && __lpXmlChild(nPr, "limLoc") && __lpXmlAttr(__lpXmlChild(nPr, "limLoc"), "val")) || "undOvr";
      var subHideEl = nPr && __lpXmlChild(nPr, "subHide");
      var supHideEl = nPr && __lpXmlChild(nPr, "supHide");
      var subHide = subHideEl && (__lpXmlAttr(subHideEl, "val") ?? "1") !== "0";
      var supHide = supHideEl && (__lpXmlAttr(supHideEl, "val") ?? "1") !== "0";
      var subN = !subHide ? __lpXmlChild(node, "sub") : null;
      var supN = !supHide ? __lpXmlChild(node, "sup") : null;
      var hasSub = subN && (subN.childNodes.length > 0);
      var hasSup = supN && (supN.childNodes.length > 0);
      var op = mel("mo", null, [chr]);
      op.setAttribute("largeop", "true");
      var opWrap = op;
      if (hasSub && hasSup) opWrap = mel(limLoc === "subSup" ? "msubsup" : "munderover", null, [op, mgroup(subN), mgroup(supN)]);
      else if (hasSub) opWrap = mel(limLoc === "subSup" ? "msub" : "munder", null, [op, mgroup(subN)]);
      else if (hasSup) opWrap = mel(limLoc === "subSup" ? "msup" : "mover", null, [op, mgroup(supN)]);
      return mel("mrow", null, [opWrap, mgroup(__lpXmlChild(node, "e"))]);
    }
    if (ln === "func") {
      return mel("mrow", null, [mgroup(__lpXmlChild(node, "fName")), mgroup(__lpXmlChild(node, "e"))]);
    }
    if (ln === "limLow" || ln === "limUpp") {
      return mel(ln === "limLow" ? "munder" : "mover", null, [mgroup(__lpXmlChild(node, "e")), mgroup(__lpXmlChild(node, "lim"))]);
    }
    if (ln === "acc") {
      var aPr = __lpXmlChild(node, "accPr");
      var aChr = (aPr && __lpXmlChild(aPr, "chr") && __lpXmlAttr(__lpXmlChild(aPr, "chr"), "val")) || "^";
      var ov = mel("mover", null, [mgroup(__lpXmlChild(node, "e")), mel("mo", null, [aChr])]);
      ov.setAttribute("accent", "true");
      return ov;
    }
    if (ln === "bar") {
      var bPr = __lpXmlChild(node, "barPr");
      var pos = (bPr && __lpXmlChild(bPr, "pos") && __lpXmlAttr(__lpXmlChild(bPr, "pos"), "val")) || "top";
      var barMo = mel("mo", null, ["\\u00af"]);
      barMo.setAttribute("stretchy", "true");
      return mel(pos === "bot" ? "munder" : "mover", null, [mgroup(__lpXmlChild(node, "e")), barMo]);
    }
    if (ln === "groupChr") {
      var gPr = __lpXmlChild(node, "groupChrPr");
      var gChr = (gPr && __lpXmlChild(gPr, "chr") && __lpXmlAttr(__lpXmlChild(gPr, "chr"), "val")) || "\\u23df";
      var gPos = (gPr && __lpXmlChild(gPr, "pos") && __lpXmlAttr(__lpXmlChild(gPr, "pos"), "val")) || "bot";
      var gMo = mel("mo", null, [gChr]);
      gMo.setAttribute("stretchy", "true");
      return mel(gPos === "top" ? "mover" : "munder", null, [mgroup(__lpXmlChild(node, "e")), gMo]);
    }
    if (ln === "m") {
      var rows = __lpXmlKids(node, "mr").map(function (mr) {
        return mel("mtr", null, __lpXmlKids(mr, "e").map(function (cell) {
          return mel("mtd", null, [mgroup(cell)]);
        }));
      });
      return mel("mtable", null, rows);
    }
    if (ln === "eqArr") {
      var eqRows = __lpXmlKids(node, "e").map(function (line) {
        return mel("mtr", null, [mel("mtd", { style: { textAlign: "left" } }, [mgroup(line)])]);
      });
      return mel("mtable", null, eqRows);
    }
    return mgroup(node);
  }

  var isPara = el.localName === "oMathPara";
  var math = mel("math", null, [mgroup(el)]);
  if (isPara) {
    math.setAttribute("display", "block");
    var pPr = __lpXmlChild(el, "oMathParaPr");
    var jcEl = pPr ? __lpXmlChild(pPr, "jc") : null;
    var jc = jcEl ? __lpXmlAttr(jcEl, "val") : "centerGroup";
    var justify = jc === "left" ? "flex-start" : (jc === "right" ? "flex-end" : "center");
    return hFn({
      tagName: "span",
      className: "lp-docx-math-para",
      style: { justifyContent: justify },
      children: [math]
    });
  }
  return hFn({ tagName: "span", className: "lp-docx-math-inline", children: [math] });
}

function __lpParseSimpleField(el, parent, parser, xml) {
  var instr = xml.attr(el, "instr") || "";
  var kids = [];
  for (var c of xml.elements(el)) {
    if (c.localName === "r") kids.push(parser.parseRun(c, parent));
  }
  return { type: "simpleField", instruction: instr, parent: parent, children: kids };
}

function __lpParseWpsShape(wspEl, parser, xml, LengthUsage) {
  var txbx = __lpXmlChild(wspEl, "txbx");
  var content = txbx ? __lpXmlChild(txbx, "txbxContent") : null;
  var spPr = __lpXmlChild(wspEl, "spPr");
  var css = { width: "100%", height: "100%", boxSizing: "border-box" };
  if (spPr) {
    var solid = __lpXmlChild(spPr, "solidFill");
    var srgb = solid ? __lpXmlChild(solid, "srgbClr") : null;
    if (srgb && xml.attr(srgb, "val")) css.backgroundColor = "#" + xml.attr(srgb, "val");
    var ln = __lpXmlChild(spPr, "ln");
    if (ln && !__lpXmlChild(ln, "noFill")) {
      var lw = xml.lengthAttr(ln, "w", LengthUsage.Emu) || "0.75pt";
      var ls = __lpXmlChild(ln, "solidFill");
      var lc = ls && __lpXmlChild(ls, "srgbClr") ? "#" + xml.attr(__lpXmlChild(ls, "srgbClr"), "val") : "#000000";
      css.border = lw + " solid " + lc;
    }
  }
  return {
    type: "lpTextbox",
    cssStyle: css,
    children: content ? parser.parseBodyElements(content) : []
  };
}

function __lpParseTblBorders(node, tableStyle, cellStyle, values, xml) {
  for (var c of xml.elements(node)) {
    var b = values.valueOfBorder(c);
    switch (c.localName) {
      case "start":
      case "left":
        tableStyle["border-left"] = b;
        break;
      case "end":
      case "right":
        tableStyle["border-right"] = b;
        break;
      case "top":
        tableStyle["border-top"] = b;
        break;
      case "bottom":
        tableStyle["border-bottom"] = b;
        break;
      case "insideH":
        (cellStyle || tableStyle)["$insideH"] = b;
        break;
      case "insideV":
        (cellStyle || tableStyle)["$insideV"] = b;
        break;
    }
  }
}

function __lpAnnotateComplexFields(container) {
  if (!container || !container.children) return;
  var stack = [];
  function walkInline(list) {
    for (var i = 0; i < list.length; i++) {
      var item = list[i];
      if (!item) continue;
      if (item.type === "hyperlink" || item.type === "smartTag" || item.type === "inserted") {
        if (item.children) walkInline(item.children);
        continue;
      }
      if (item.type !== "run" || !item.children) continue;
      var hasBegin = false, hasSep = false, hasEnd = false, instrChunks = [];
      for (var j = 0; j < item.children.length; j++) {
        var rc = item.children[j];
        if (rc.type === "complexField") {
          if (rc.charType === "begin") hasBegin = true;
          else if (rc.charType === "separate") hasSep = true;
          else if (rc.charType === "end") hasEnd = true;
        } else if (rc.type === "instruction" && rc.text) {
          instrChunks.push(rc.text);
        }
      }
      if (hasBegin) stack.push({ instr: "", inResult: false, assigned: false, rStyle: item.cssStyle, rClass: item.styleName });
      if (instrChunks.length && stack.length) {
        var top = stack[stack.length - 1];
        if (!top.inResult) top.instr += instrChunks.join("");
      }
      if (hasSep && stack.length) {
        stack[stack.length - 1].inResult = true;
      }
      if (!item.fieldRun && stack.length) {
        var cur = stack[stack.length - 1];
        if (cur.inResult) {
          var m = cur.instr.trim().match(/^(PAGE|NUMPAGES|SECTIONPAGES)\\b/i);
          if (m) {
            if (!cur.assigned) {
              item.lpField = { kind: m[1].toUpperCase(), instr: cur.instr.trim() };
              cur.assigned = true;
            } else {
              item.lpFieldSkip = true;
            }
          }
        }
      }
      if (hasEnd && stack.length) {
        var popped = stack.pop();
        var m2 = popped.instr.trim().match(/^(PAGE|NUMPAGES|SECTIONPAGES)\\b/i);
        if (m2 && !popped.assigned) {
          item.fieldRun = false;
          item.cssStyle = item.cssStyle || popped.rStyle || {};
          item.styleName = item.styleName || popped.rClass;
          item.lpField = { kind: m2[1].toUpperCase(), instr: popped.instr.trim() };
        }
      }
    }
  }
  walkInline(container.children);
}

function __lpIsVisibleInline(node) {
  if (!node) return false;
  if (node.type === "lpRawMath" || node.type === "drawing" || node.type === "image" || node.type === "vmlPicture" || node.type === "lpTextbox" || node.type === "symbol" || node.type === "tab" || node.type === "footnoteReference" || node.type === "endnoteReference") return true;
  if (node.type === "simpleField") return true;
  if (node.type === "text") return (node.text || "").length > 0;
  if (node.type === "run") {
    if (node.lpField) return true;
    if (node.fieldRun || node.lpFieldSkip) return false;
    return (node.children || []).some(__lpIsVisibleInline);
  }
  if (node.type === "hyperlink" || node.type === "smartTag" || node.type === "inserted") {
    return (node.children || []).some(__lpIsVisibleInline);
  }
  return false;
}

function __lpExtractFirstBreak(p, isBreakFn) {
  var state = { seenVisible: false };
  function scanList(list) {
    if (!list) return null;
    for (var i = 0; i < list.length; i++) {
      var n = list[i];
      if (!n) continue;
      if (isBreakFn(n)) {
        var brkType = n.break;
        var before = list.slice(0, i);
        var after = list.slice(i + 1);
        return { brkType: brkType, seenVisible: state.seenVisible, beforeList: before, afterList: after };
      }
      if (n.type === "run" && (n.fieldRun || n.lpFieldSkip) && !n.lpField) {
        continue;
      }
      if (n.children && (n.type === "run" || n.type === "hyperlink" || n.type === "smartTag" || n.type === "inserted")) {
        var sub = scanList(n.children);
        if (sub) {
          var leftNode = Object.assign({}, n, { children: sub.beforeList });
          var rightNode = Object.assign({}, n, { children: sub.afterList });
          var beforeOuter = list.slice(0, i);
          if (sub.beforeList.length > 0) beforeOuter.push(leftNode);
          var afterOuter = [];
          if (sub.afterList.length > 0) afterOuter.push(rightNode);
          for (var k = i + 1; k < list.length; k++) afterOuter.push(list[k]);
          return { brkType: sub.brkType, seenVisible: sub.seenVisible, beforeList: beforeOuter, afterList: afterOuter };
        }
      } else if (__lpIsVisibleInline(n)) {
        state.seenVisible = true;
      }
    }
    return null;
  }
  return scanList(p.children);
}

function __lpCloneRowStripIds(row) {
  function cloneNode(n) {
    if (!n || typeof n !== "object") return n;
    if (n.type === "bookmarkStart" || n.type === "bookmarkEnd") return null;
    var copy = Object.assign({}, n);
    if (n.cssStyle) copy.cssStyle = Object.assign({}, n.cssStyle);
    if (Array.isArray(n.children)) copy.children = n.children.map(cloneNode).filter(Boolean);
    return copy;
  }
  return cloneNode(row);
}

function __lpRowHasBreak(row, isBreakFn) {
  var found = false;
  function walk(n) {
    if (!n) return;
    if (Array.isArray(n.children)) {
      for (var i = n.children.length - 1; i >= 0; i--) {
        var c = n.children[i];
        if (isBreakFn(c)) {
          found = c.break;
          n.children.splice(i, 1);
        } else {
          walk(c);
        }
      }
    }
  }
  walk(row);
  return found;
}

function __lpSplitBySection(renderer, elements, defaultProps) {
  var current = { sectProps: null, elements: [], pageBreak: false, hasLrpb: false };
  var result = [current];
  var isBreakFn = renderer.isPageBreakElement.bind(renderer);

  function flushPage(sectProps, hasLrpb) {
    if (sectProps) current.sectProps = sectProps;
    current.pageBreak = true;
    if (hasLrpb) current.hasLrpb = true;
    current = { sectProps: null, elements: [], pageBreak: false, hasLrpb: !!hasLrpb };
    result.push(current);
  }

  for (var idx = 0; idx < elements.length; idx++) {
    var elem = elements[idx];
    if (elem.type === "paragraph") {
      var curP = elem;
      var s = renderer.findStyle(curP.styleName);
      var pbb = curP.pageBreakBefore !== undefined ? curP.pageBreakBefore : !!(s && s.paragraphProps && s.paragraphProps.pageBreakBefore);
      var brokeBeforeThisP = false;
      if (renderer.options.breakPages && pbb && current.elements.length > 0) {
        flushPage(null, false);
        brokeBeforeThisP = true;
      }
      var sectProps = curP.sectionProps || null;

      if (renderer.options.breakPages && curP.children) {
        while (curP) {
          var hit = __lpExtractFirstBreak(curP, isBreakFn);
          if (!hit) break;
          var isLrpb = hit.brkType === "lastRenderedPageBreak";
          if (!hit.seenVisible) {
            curP.children = hit.beforeList.concat(hit.afterList);
            if (isLrpb) {
              current.hasLrpb = true;
              if (current.elements.length > 0) flushPage(null, true);
            } else {
              if (!brokeBeforeThisP) flushPage(null, false);
              brokeBeforeThisP = false;
              var hasAfterVis = (curP.children || []).some(__lpIsVisibleInline);
              if (!hasAfterVis && !sectProps) {
                curP = null;
                break;
              }
            }
          } else {
            var beforeP = Object.assign({}, curP, {
              children: hit.beforeList,
              sectionProps: null,
              cssStyle: Object.assign({}, curP.cssStyle || {}, { "margin-bottom": "0pt" })
            });
            current.elements.push(beforeP);
            flushPage(null, isLrpb);
            var hasTailVis = hit.afterList.some(__lpIsVisibleInline);
            if (!hasTailVis && !sectProps) {
              curP = null;
              break;
            }
            curP = Object.assign({}, curP, {
              children: hit.afterList,
              pageBreakBefore: false,
              cssStyle: Object.assign({}, curP.cssStyle || {}, { "text-indent": "0pt", "margin-top": "0pt" })
            });
          }
        }
      }

      if (curP) {
        var isEmptySectCarrier = sectProps && !(curP.children || []).some(__lpIsVisibleInline);
        if (!isEmptySectCarrier || current.elements.length === 0) {
          current.elements.push(curP);
        }
      }
      if (sectProps) {
        var isCont = sectProps.type === "continuous";
        current.sectProps = sectProps;
        current.pageBreak = !isCont;
        current = { sectProps: null, elements: [], pageBreak: false, hasLrpb: false };
        result.push(current);
      }
    } else if (elem.type === "table" && renderer.options.breakPages && elem.children && elem.children.length > 0) {
      var rows = elem.children;
      var headerRows = [];
      for (var hIdx = 0; hIdx < rows.length; hIdx++) {
        if (rows[hIdx].isHeader) headerRows.push(rows[hIdx]);
        else break;
      }
      var segStart = 0;
      for (var rIdx = 0; rIdx < rows.length; rIdx++) {
        var rowBrk = __lpRowHasBreak(rows[rIdx], isBreakFn);
        if (rowBrk) {
          var isRowLrpb = rowBrk === "lastRenderedPageBreak";
          if (rIdx === 0 && segStart === 0) {
            if (current.elements.length > 0) flushPage(null, isRowLrpb);
          } else if (rIdx > segStart) {
            var sliceRows = segStart === 0 ? rows.slice(0, rIdx) : headerRows.map(__lpCloneRowStripIds).concat(rows.slice(segStart, rIdx));
            current.elements.push(Object.assign({}, elem, { children: sliceRows }));
            flushPage(null, isRowLrpb);
            var topRow = rows[rIdx];
            if (topRow && topRow.children) {
              for (var ci = 0; ci < topRow.children.length; ci++) {
                if (topRow.children[ci].verticalMerge && topRow.children[ci].verticalMerge !== "restart") {
                  topRow.children[ci].verticalMerge = "restart";
                }
              }
            }
            segStart = rIdx;
          }
        }
      }
      var remRows = segStart === 0 ? rows : headerRows.map(__lpCloneRowStripIds).concat(rows.slice(segStart));
      current.elements.push(segStart === 0 ? elem : Object.assign({}, elem, { children: remRows }));
    } else {
      current.elements.push(elem);
    }
  }

  while (result.length > 1 && result[result.length - 1].elements.length === 0 && result[result.length - 1].sectProps == null) {
    result.pop();
  }

  var currentSectProps = null;
  var sectIdx = 0;
  var prevRawSect = undefined;
  for (var i = result.length - 1; i >= 0; i--) {
    if (result[i].sectProps == null) {
      result[i].sectProps = currentSectProps || defaultProps;
    } else {
      currentSectProps = result[i].sectProps;
    }
  }
  for (var j = 0; j < result.length; j++) {
    if (j > 0 && result[j].sectProps !== prevRawSect) sectIdx++;
    result[j].sectIdx = sectIdx;
    prevRawSect = result[j].sectProps;
  }
  return result;
}

function __lpGroupByPageBreaks(renderer, sections) {
  var current = [];
  var prev = null;
  var result = [current];
  for (var i = 0; i < sections.length; i++) {
    var s = sections[i];
    if (current.length > 0 && renderer.isPageBreakSection(prev, s.sectProps)) {
      result.push(current = []);
    }
    current.push(s);
    if (s.pageBreak) {
      result.push(current = []);
    }
    prev = s.sectProps;
  }
  return result.filter(function (x) { return x.length > 0; });
}
`;

// 1. Bundle MCP stdio server (self-contained with zero runtime node_modules)
await esbuild.build({
  entryPoints: [resolve(rootDir, 'src/server.mjs')],
  bundle: true,
  platform: 'node',
  target: 'node20',
  format: 'esm',
  outfile: resolve(rootDir, 'server/index.mjs'),
  banner: {
    js: "import { createRequire as __createRequire } from 'node:module'; const require = __createRequire(import.meta.url);",
  },
  minify: true,
});

// 2. Compile-time patch plugin for docx-preview (universal pagination, fields, math, TOC leaders, fonts, tables, WMF/WPS)
const patchDocxPreviewPlugin = {
  name: 'patch-docx-preview',
  setup(build) {
    build.onLoad({ filter: /docx-preview[\\/]dist[\\/]docx-preview\.mjs$/ }, (args) => {
      let src = readFileSync(args.path, 'utf8');
      const docxPatches = [
        // D1: Parse <w:docGrid> on section properties
        [
          'case "pgNumType":\n                section.pageNumber = parsePageNumber(e, xml);\n                break;',
          'case "pgNumType":\n                section.pageNumber = parsePageNumber(e, xml);\n                break;\n            case "docGrid":\n                section.docGrid = { type: xml.attr(e, "type"), linePitch: xml.lengthAttr(e, "linePitch") };\n                break;',
        ],
        // D2: Theme East Asian font fallback to <a:font script="Hans"> when <a:ea typeface=""> is empty
        [
          'function parseFontInfo(elem, xml) {\n    return {\n        latinTypeface: xml.elementAttr(elem, "latin", "typeface"),\n        eaTypeface: xml.elementAttr(elem, "ea", "typeface"),\n        csTypeface: xml.elementAttr(elem, "cs", "typeface"),\n    };\n}',
          'function parseFontInfo(elem, xml) {\n    let ea = xml.elementAttr(elem, "ea", "typeface");\n    if (!ea) {\n        const hans = xml.elements(elem, "font").find(f => xml.attr(f, "script") === "Hans");\n        if (hans) ea = xml.attr(hans, "typeface");\n    }\n    return {\n        latinTypeface: xml.elementAttr(elem, "latin", "typeface"),\n        eaTypeface: ea,\n        csTypeface: xml.elementAttr(elem, "cs", "typeface"),\n    };\n}',
        ],
        // D3: Native offline WMF vector metafile -> SVG rendering in loadDocumentImage
        [
          'async loadDocumentImage(id, part) {\n        const path = this.getPathById(part ?? this.documentPart, id);\n        return path ? this.blobToURL(await this._package.load(path, "blob"), path) : null;\n    }',
          'async loadDocumentImage(id, part) {\n        const path = this.getPathById(part ?? this.documentPart, id);\n        if (path && /\\.wmf$/i.test(path)) {\n            const u8 = await this._package.load(path, "uint8array");\n            const svgUri = u8 && __lpWmfToSvgDataUri(u8);\n            if (svgUri) return svgUri;\n        }\n        return path ? this.blobToURL(await this._package.load(path, "blob"), path) : null;\n    }',
        ],
        // D4: Enable Word 2010+ WordprocessingShape (wps) inside mc:AlternateContent
        [
          'const supportedNamespaceURIs = [];',
          'const supportedNamespaceURIs = ["http://schemas.microsoft.com/office/word/2010/wordprocessingShape"];',
        ],
        // D5: Support paragraph-level <w:fldSimple> and direct DOM OMML MathML in parseParagraph & parseHyperlink, plus <w:object> in parseRun & <wps:wsp> in parseGraphic
        [
          'case "oMath":\n                case "oMathPara":\n                    result.children.push(this.parseMathElement(el));\n                    break;',
          'case "fldSimple":\n                    result.children.push(__lpParseSimpleField(el, result, this, globalXmlParser));\n                    break;\n                case "oMath":\n                case "oMathPara":\n                    result.children.push({ type: "lpRawMath", rawXml: el, isPara: el.localName === "oMathPara" });\n                    break;',
        ],
        [
          'for (const c of globalXmlParser.elements(node)) {\n            switch (c.localName) {\n                case "r":\n                    result.children.push(this.parseRun(c, result));\n                    break;\n            }\n        }',
          'for (const c of globalXmlParser.elements(node)) {\n            switch (c.localName) {\n                case "r":\n                    result.children.push(this.parseRun(c, result));\n                    break;\n                case "fldSimple":\n                    result.children.push(__lpParseSimpleField(c, result, this, globalXmlParser));\n                    break;\n            }\n        }',
        ],
        [
          'case "pict":\n                    result.children.push(this.parseVmlPicture(c));\n                    break;',
          'case "object":\n                case "pict":\n                    result.children.push(this.parseVmlPicture(c));\n                    break;',
        ],
        [
          'switch (n.localName) {\n                case "pic":\n                    return this.parsePicture(n);\n            }',
          'switch (n.localName) {\n                case "pic":\n                    return this.parsePicture(n);\n                case "wsp":\n                    return __lpParseWpsShape(n, this, globalXmlParser, LengthUsage);\n            }',
        ],
        // D5b: Fix <w:tblHeader/> default boolean attribute (true when w:val omitted), jc="distribute" CJK distributed alignment, and anchored center drawing alignment
        [
          'case "tblHeader":\n                    row.isHeader = globalXmlParser.boolAttr(c, "val");\n                    break;',
          'case "tblHeader":\n                    row.isHeader = globalXmlParser.boolAttr(c, "val", true);\n                    break;',
        ],
        [
          'case "jc":\n                    style["text-align"] = values.valueOfJc(c);\n                    break;',
          'case "jc":\n                    if (globalXmlParser.attr(c, "val") === "distribute") {\n                        style["text-align"] = "justify";\n                        style["text-align-last"] = "justify";\n                    } else {\n                        style["text-align"] = values.valueOfJc(c);\n                    }\n                    break;',
        ],
        [
          'else if (isAnchor && (posX.align == \'left\' || posX.align == \'right\')) {\n            result.cssStyle["float"] = posX.align;\n        }',
          'else if (isAnchor && posX.align == \'center\') {\n            result.cssStyle["display"] = "block";\n            result.cssStyle["margin-left"] = "auto";\n            result.cssStyle["margin-right"] = "auto";\n        }\n        else if (isAnchor && (posX.align == \'left\' || posX.align == \'right\')) {\n            result.cssStyle["float"] = posX.align;\n        }',
        ],
        [
          'renderDrawing(elem) {\n        var result = this.toHTML(elem, ns.html, "div");\n        result.style.display = "inline-block";',
          'renderDrawing(elem) {\n        var result = this.toHTML(elem, ns.html, "div");\n        if (!elem.cssStyle?.display) result.style.display = "inline-block";',
        ],
        // D6: Separate table outer borders from insideH/insideV cell grid borders
        [
          'case "tblBorders":\n                    this.parseBorderProperties(c, childStyle || style);\n                    break;',
          'case "tblBorders":\n                    __lpParseTblBorders(c, style, childStyle, values, globalXmlParser);\n                    break;',
        ],
        // D7: Dual-script (Latin + East Asian) font cascade, *Chars em indentation, and ECMA-376 lineRule spacing
        [
          'parseFont(node, style) {\n        var ascii = globalXmlParser.attr(node, "ascii");\n        var asciiTheme = values.themeValue(node, "asciiTheme");\n        var eastAsia = globalXmlParser.attr(node, "eastAsia");\n        var fonts = [ascii, asciiTheme, eastAsia].filter(x => x).map(x => encloseFontFamily(x));\n        if (fonts.length > 0)\n            style["font-family"] = [...new Set(fonts)].join(\', \');\n    }',
          'parseFont(node, style) {\n        var ascii = globalXmlParser.attr(node, "ascii") || globalXmlParser.attr(node, "hAnsi");\n        var asciiTheme = values.themeValue(node, "asciiTheme") || values.themeValue(node, "hAnsiTheme");\n        var eastAsia = globalXmlParser.attr(node, "eastAsia");\n        var eastAsiaTheme = values.themeValue(node, "eastAsiaTheme");\n        var hasLatin = !!(ascii || asciiTheme);\n        var hasEA = !!(eastAsia || eastAsiaTheme);\n        var fonts = [ascii, asciiTheme, (!hasLatin && hasEA) ? "var(--docx-default-latin-font, \'Times New Roman\')" : null, eastAsia, eastAsiaTheme].filter(Boolean).map(x => x.startsWith("var(") ? x : encloseFontFamily(x));\n        if (fonts.length > 0)\n            style["font-family"] = [...new Set(fonts)].join(\', \');\n    }',
        ],
        [
          'parseIndentation(node, style) {\n        var firstLine = globalXmlParser.lengthAttr(node, "firstLine");\n        var hanging = globalXmlParser.lengthAttr(node, "hanging");\n        var left = globalXmlParser.lengthAttr(node, "left");\n        var start = globalXmlParser.lengthAttr(node, "start");\n        var right = globalXmlParser.lengthAttr(node, "right");\n        var end = globalXmlParser.lengthAttr(node, "end");\n        if (firstLine)\n            style["text-indent"] = firstLine;\n        if (hanging)\n            style["text-indent"] = `-${hanging}`;\n        if (left || start)\n            style["margin-inline-start"] = left || start;\n        if (right || end)\n            style["margin-inline-end"] = right || end;\n    }',
          'parseIndentation(node, style) {\n        var flChars = globalXmlParser.intAttr(node, "firstLineChars", null);\n        var hgChars = globalXmlParser.intAttr(node, "hangingChars", null);\n        var lChars = globalXmlParser.intAttr(node, "leftChars", null);\n        var rChars = globalXmlParser.intAttr(node, "rightChars", null);\n        var firstLine = flChars !== null ? `${(flChars / 100).toFixed(2)}em` : globalXmlParser.lengthAttr(node, "firstLine");\n        var hanging = hgChars !== null ? `${(hgChars / 100).toFixed(2)}em` : globalXmlParser.lengthAttr(node, "hanging");\n        var left = lChars !== null ? `${(lChars / 100).toFixed(2)}em` : (globalXmlParser.lengthAttr(node, "left") || globalXmlParser.lengthAttr(node, "start"));\n        var right = rChars !== null ? `${(rChars / 100).toFixed(2)}em` : (globalXmlParser.lengthAttr(node, "right") || globalXmlParser.lengthAttr(node, "end"));\n        if (firstLine)\n            style["text-indent"] = firstLine;\n        if (hanging)\n            style["text-indent"] = `-${hanging}`;\n        if (left)\n            style["margin-inline-start"] = left;\n        if (right)\n            style["margin-inline-end"] = right;\n    }',
        ],
        [
          'if (line !== null) {\n            switch (lineRule) {\n                case "auto":\n                    style["line-height"] = `${(line / 240).toFixed(2)}`;\n                    break;\n                case "atLeast":\n                    style["line-height"] = `calc(100% + ${line / 20}pt)`;\n                    break;\n                default:\n                    style["line-height"] = style["min-height"] = `${line / 20}pt`;\n                    break;\n            }\n        }',
          'if (line !== null) {\n            switch (lineRule) {\n                case "exact":\n                case "atLeast":\n                    style["line-height"] = `${(line / 20).toFixed(2)}pt`;\n                    break;\n                case "auto":\n                default:\n                    style["line-height"] = `${(line / 240).toFixed(3)}`;\n                    break;\n            }\n        }',
        ],
        // D8: Complete theme variable mapping (East Asian fonts + text1/background1/hyperlink aliases)
        [
          'if (fontScheme.majorFont) {\n                variables[\'--docx-majorHAnsi-font\'] = fontScheme.majorFont.latinTypeface;\n            }\n            if (fontScheme.minorFont) {\n                variables[\'--docx-minorHAnsi-font\'] = fontScheme.minorFont.latinTypeface;\n            }\n        }\n        const colorScheme = themePart.theme?.colorScheme;\n        if (colorScheme) {\n            for (let [k, v] of Object.entries(colorScheme.colors)) {\n                variables[`--docx-${k}-color`] = `#${v}`;\n            }\n        }',
          'if (fontScheme.majorFont) {\n                if (fontScheme.majorFont.latinTypeface) variables[\'--docx-majorHAnsi-font\'] = fontScheme.majorFont.latinTypeface;\n                if (fontScheme.majorFont.eaTypeface) variables[\'--docx-majorEastAsia-font\'] = fontScheme.majorFont.eaTypeface;\n            }\n            if (fontScheme.minorFont) {\n                if (fontScheme.minorFont.latinTypeface) variables[\'--docx-minorHAnsi-font\'] = fontScheme.minorFont.latinTypeface;\n                if (fontScheme.minorFont.eaTypeface) variables[\'--docx-minorEastAsia-font\'] = fontScheme.minorFont.eaTypeface;\n            }\n        }\n        const colorScheme = themePart.theme?.colorScheme;\n        if (colorScheme) {\n            for (let [k, v] of Object.entries(colorScheme.colors)) {\n                variables[`--docx-${k}-color`] = `#${v}`;\n            }\n            const alias = { text1: "dk1", background1: "lt1", text2: "dk2", background2: "lt2", hyperlink: "hlink", followedHyperlink: "folHlink" };\n            for (let [ak, sk] of Object.entries(alias)) {\n                if (colorScheme.colors[sk] && !variables[`--docx-${ak}-color`]) variables[`--docx-${ak}-color`] = `#${colorScheme.colors[sk]}`;\n            }\n        }',
        ],
        // D9: Annotate complex fields (PAGE/NUMPAGES/SECTIONPAGES) & apply insideH/insideV + fixed gridCol table widths
        [
          'processElement(element) {\n        if (element.children) {',
          'processElement(element) {\n        if (element.type == DomType.Paragraph) __lpAnnotateComplexFields(element);\n        if (element.children) {',
        ],
        [
          'processTable(table) {\n        for (var r of table.children) {\n            for (var c of r.children) {\n                c.cssStyle = this.copyStyleProperties(table.cellStyle, c.cssStyle, [\n                    "border-left", "border-right", "border-top", "border-bottom",\n                    "padding-left", "padding-right", "padding-top", "padding-bottom"\n                ]);\n                this.processElement(c);\n            }\n        }\n    }',
          'processTable(table) {\n        if (table.cssStyle?.["table-layout"] === "fixed" && (!table.cssStyle.width || table.cssStyle.width === "auto" || parseFloat(table.cssStyle.width) === 0) && table.columns?.length) {\n            const totalPt = table.columns.reduce((acc, col) => acc + (parseFloat(col.width) || 0), 0);\n            if (totalPt > 0) {\n                table.cssStyle.width = `${totalPt.toFixed(2)}pt`;\n                table.cssStyle["max-width"] = "100%";\n            }\n        }\n        const tStyle = table.styleName ? this.findStyle(table.styleName) : null;\n        const tStyleVals = tStyle?.styles?.find(s => s.target === "td")?.values;\n        const outerTop = table.cssStyle?.["border-top"] ?? tStyleVals?.["border-top"];\n        const outerBottom = table.cssStyle?.["border-bottom"] ?? tStyleVals?.["border-bottom"];\n        const outerLeft = table.cssStyle?.["border-left"] ?? tStyleVals?.["border-left"];\n        const outerRight = table.cssStyle?.["border-right"] ?? tStyleVals?.["border-right"];\n        const insideH = table.cellStyle?.["$insideH"] ?? tStyleVals?.["$insideH"];\n        const insideV = table.cellStyle?.["$insideV"] ?? tStyleVals?.["$insideV"];\n        const rowCount = table.children.length;\n        for (let rIdx = 0; rIdx < rowCount; rIdx++) {\n            const r = table.children[rIdx];\n            const colCount = r.children.length;\n            for (let cIdx = 0; cIdx < colCount; cIdx++) {\n                const c = r.children[cIdx];\n                c.cssStyle = this.copyStyleProperties(table.cellStyle, c.cssStyle, [\n                    "padding-left", "padding-right", "padding-top", "padding-bottom"\n                ]);\n                if (rIdx === 0 && outerTop && !c.cssStyle.hasOwnProperty("border-top"))\n                    c.cssStyle["border-top"] = outerTop;\n                if (rIdx === rowCount - 1 && outerBottom && !c.cssStyle.hasOwnProperty("border-bottom"))\n                    c.cssStyle["border-bottom"] = outerBottom;\n                if (cIdx === 0 && outerLeft && !c.cssStyle.hasOwnProperty("border-left"))\n                    c.cssStyle["border-left"] = outerLeft;\n                if (cIdx === colCount - 1 && outerRight && !c.cssStyle.hasOwnProperty("border-right"))\n                    c.cssStyle["border-right"] = outerRight;\n                if (insideH && rIdx > 0 && !c.cssStyle.hasOwnProperty("border-top"))\n                    c.cssStyle["border-top"] = insideH;\n                if (insideH && rIdx < rowCount - 1 && !c.cssStyle.hasOwnProperty("border-bottom"))\n                    c.cssStyle["border-bottom"] = insideH;\n                if (insideV && cIdx > 0 && !c.cssStyle.hasOwnProperty("border-left"))\n                    c.cssStyle["border-left"] = insideV;\n                if (insideV && cIdx < colCount - 1 && !c.cssStyle.hasOwnProperty("border-right"))\n                    c.cssStyle["border-right"] = insideV;\n                this.processElement(c);\n            }\n        }\n    }',
        ],
        // D10: Annotate <section> metadata for page numbering & overflow pagination + preserve titlePg default header/footer templates
        [
          'renderSections(document) {\n        const result = [];\n        this.processElement(document);\n        const sections = this.splitBySection(document.children, document.props);\n        const pages = this.groupByPageBreaks(sections);\n        let prevProps = null;\n        for (let i = 0, l = pages.length; i < l; i++) {\n            this.currentFootnoteIds = [];\n            const section = pages[i][0];\n            let props = section.sectProps;\n            const pageElement = this.createPageElement(this.className, props, document.cssStyle);\n            this.options.renderHeaders && this.renderHeaderFooter(props.headerRefs, props, result.length, prevProps != props, pageElement);\n            for (const sect of pages[i]) {\n                var contentElement = this.createSectionContent(sect.sectProps);\n                this.renderElements(sect.elements, contentElement);\n                pageElement.appendChild(contentElement);\n                props = sect.sectProps;\n            }\n            if (this.options.renderFootnotes) {\n                const notes = this.renderNotes(this.currentFootnoteIds, this.footnoteMap);\n                notes && pageElement.appendChild(notes);\n            }\n            if (this.options.renderEndnotes && i == l - 1) {\n                const notes = this.renderNotes(this.currentEndnoteIds, this.endnoteMap);\n                notes && pageElement.appendChild(notes);\n            }\n            this.options.renderFooters && this.renderHeaderFooter(props.footerRefs, props, result.length, prevProps != props, pageElement);\n            result.push(pageElement);\n            prevProps = props;\n        }\n        return result;\n    }',
          'renderSections(document) {\n        const result = [];\n        this.processElement(document);\n        const sections = this.splitBySection(document.children, document.props);\n        const pages = this.groupByPageBreaks(sections);\n        let prevProps = null;\n        for (let i = 0, l = pages.length; i < l; i++) {\n            this.currentFootnoteIds = [];\n            const section = pages[i][0];\n            let headProps = section.sectProps;\n            const firstOfHead = prevProps !== headProps;\n            const pageElement = this.createPageElement(this.className, headProps, document.cssStyle);\n            if (headProps?.docGrid?.linePitch && headProps.docGrid.type === "lines") {\n                const pitchPt = parseFloat(headProps.docGrid.linePitch) || 15.6;\n                const ratio = Math.max(1.2, Math.min(1.65, pitchPt / 10.5));\n                pageElement.style.setProperty("--docx-grid-lh", ratio.toFixed(3));\n            }\n            this.options.renderHeaders && this.renderHeaderFooter(headProps.headerRefs, headProps, result.length, firstOfHead, pageElement);\n            let footProps = headProps;\n            let hasLrpb = false;\n            for (const sect of pages[i]) {\n                if (sect.hasLrpb) hasLrpb = true;\n                var contentElement = this.createSectionContent(sect.sectProps);\n                this.renderElements(sect.elements, contentElement);\n                pageElement.appendChild(contentElement);\n                footProps = sect.sectProps;\n            }\n            if (this.options.renderFootnotes) {\n                const notes = this.renderNotes(this.currentFootnoteIds, this.footnoteMap);\n                notes && pageElement.appendChild(notes);\n            }\n            if (this.options.renderEndnotes && i == l - 1) {\n                const notes = this.renderNotes(this.currentEndnoteIds, this.endnoteMap);\n                notes && pageElement.appendChild(notes);\n            }\n            const firstOfFoot = (pages[i].length === 1) ? firstOfHead : (headProps !== footProps);\n            this.options.renderFooters && this.renderHeaderFooter(footProps.footerRefs, footProps, result.length, firstOfFoot, pageElement);\n            if (firstOfFoot && footProps?.titlePage) {\n                const defHost = this.h({ tagName: "div", className: "lp-titlepg-defaults", style: { display: "none" } });\n                this.options.renderHeaders && this.renderHeaderFooter(footProps.headerRefs, footProps, result.length + 1, false, defHost);\n                this.options.renderFooters && this.renderHeaderFooter(footProps.footerRefs, footProps, result.length + 1, false, defHost);\n                if (defHost.childNodes.length > 0) pageElement.appendChild(defHost);\n            }\n            pageElement.dataset.sectIdx = String(pages[i][pages[i].length - 1].sectIdx ?? 0);\n            if (footProps?.pageNumber?.start != null) pageElement.dataset.pgStart = String(footProps.pageNumber.start);\n            if (footProps?.pageNumber?.format) pageElement.dataset.pgFmt = String(footProps.pageNumber.format);\n            if (hasLrpb) pageElement.dataset.hasLrpb = "1";\n            result.push(pageElement);\n            prevProps = footProps;\n        }\n        return result;\n    }',
        ],
        // D11: Replace buggy splitBySection & groupByPageBreaks with ECMA-376 section/break/table engine
        [
          'splitBySection(elements, defaultProps) {',
          'splitBySection(elements, defaultProps) { return __lpSplitBySection(this, elements, defaultProps); }\n    _origSplitBySection(elements, defaultProps) {',
        ],
        [
          'groupByPageBreaks(sections) {',
          'groupByPageBreaks(sections) { return __lpGroupByPageBreaks(this, sections); }\n    _origGroupByPageBreaks(sections) {',
        ],
        // D12: Fix linked character style overwrite & default table/paragraph CSS selectors in renderStyles
        [
          'for (const style of styles) {\n            var subStyles = style.styles;\n            if (style.linked) {\n                var linkedStyle = style.linked && stylesMap[style.linked];\n                if (linkedStyle)\n                    subStyles = subStyles.concat(linkedStyle.styles);\n                else if (this.options.debug)\n                    console.warn(`Can\'t find linked style ${style.linked}`);\n            }\n            for (const subStyle of subStyles) {\n                var selector = `${style.target ?? \'\'}.${style.cssName}`;\n                if (style.target != subStyle.target)\n                    selector += ` ${subStyle.target}`;\n                if (defautStyles[style.target] == style)\n                    selector = `.${this.className} ${style.target}, ` + selector;\n                styleText += this.styleToString(selector, subStyle.values);\n            }\n        }',
          'const normP = defautStyles["p"];\n        const normRVal = normP?.styles?.find(x => x.target === "span")?.values;\n        if (normRVal?.["font-family"]) {\n            const firstLatin = normRVal["font-family"].split(",")[0]?.trim();\n            if (firstLatin && /[A-Za-z]/.test(firstLatin)) styleText += `.${this.className} { --docx-default-latin-font: ${firstLatin}; }\\r\\n`;\n        }\n        for (const style of styles) {\n            var subStyles = style.styles;\n            if (style.linked && style.target !== "p") {\n                var linkedStyle = style.linked && stylesMap[style.linked];\n                if (linkedStyle)\n                    subStyles = subStyles.concat(linkedStyle.styles);\n            }\n            for (const subStyle of subStyles) {\n                var selector = `${style.target ?? \'\'}.${style.cssName}`;\n                if (style.target != subStyle.target)\n                    selector += ` ${subStyle.target}`;\n                if (defautStyles[style.target] == style) {\n                    const defSel = `.${this.className} ${style.target}${style.target && style.target != subStyle.target ? " " + subStyle.target : ""}`;\n                    selector = defSel + ", " + selector;\n                    if (style.target === "p" && subStyle.target === "span") {\n                        const { "min-height": _mh, ...inheritVals } = subStyle.values;\n                        styleText += this.styleToString(`.${this.className} p`, inheritVals);\n                    }\n                }\n                styleText += this.styleToString(selector, subStyle.values);\n            }\n        }',
        ],
        // D13: Render custom element types (lpRawMath, simpleField, lpTextbox), complex dynamic fields in renderRun, TOC hyperlink class, and VML child imageHref + safe bbox
        [
          'case DomType.AltChunk:\n                return this.renderAltChunk(elem);\n        }\n        return null;',
          'case DomType.AltChunk:\n                return this.renderAltChunk(elem);\n            case "lpRawMath":\n                return __lpDocxMathNode(elem.rawXml, this.h);\n            case "simpleField": {\n                const m = (elem.instruction || "").trim().match(/^(PAGE|NUMPAGES|SECTIONPAGES)\\b/i);\n                if (m) {\n                    const r0 = elem.children?.[0];\n                    const st = r0?.cssStyle ? { ...r0.cssStyle } : {};\n                    delete st["$lang"];\n                    const fldEl = this.h({ tagName: "span", className: cx("lp-docx-field", r0?.styleName && this.processStyleName(r0.styleName)), style: st, children: ["1"] });\n                    fldEl.dataset.field = m[1].toUpperCase();\n                    fldEl.dataset.instr = elem.instruction.trim();\n                    return fldEl;\n                }\n                return this.h({ tagName: "#fragment", children: this.renderElements(elem.children) });\n            }\n            case "lpTextbox":\n                return this.toHTML(elem, ns.html, "div");\n        }\n        return null;',
        ],
        [
          'if (elem.anchor) {\n            res.href += `#${elem.anchor}`;\n        }\n        return this.h(res);',
          'if (elem.anchor) {\n            res.href += `#${elem.anchor}`;\n            if (/^_Toc/i.test(elem.anchor)) res.className = cx(res.className, "lp-toc-link");\n        }\n        return this.h(res);',
        ],
        [
          'renderTab(elem) {\n        var tabSpan = this.h({ tagName: "span", children: ["\\u2003"] });\n        if (this.options.experimental) {\n            tabSpan.className = this.tabStopClass();\n            var stops = findParent(elem, DomType.Paragraph)?.tabs;\n            this.currentTabs.push({ stops, span: tabSpan });\n        }\n        return tabSpan;\n    }',
          'renderTab(elem) {\n        var stops = findParent(elem, DomType.Paragraph)?.tabs;\n        var tabSpan = this.h({ tagName: "span", className: this.tabStopClass(), children: ["\\u2003"] });\n        if (stops?.length) tabSpan.dataset.tabs = JSON.stringify(stops);\n        if (this.options.experimental) {\n            this.currentTabs.push({ stops, span: tabSpan });\n        }\n        return tabSpan;\n    }',
        ],
        [
          'renderRun(elem) {\n        if (elem.fieldRun)\n            return null;',
          'renderRun(elem) {\n        if (elem.lpFieldSkip)\n            return null;\n        if (elem.lpField) {\n            const res = this.toHTML(elem, ns.html, "span", ["1"]);\n            res.classList.add("lp-docx-field");\n            res.dataset.field = elem.lpField.kind;\n            res.dataset.instr = elem.lpField.instr;\n            return res;\n        }\n        if (elem.fieldRun)\n            return null;',
        ],
        [
          'renderVmlElement(elem) {\n        var container = this.h({ ns: ns.svg, tagName: "svg", style: elem.cssStyleText });\n        const result = this.renderVmlChildElement(elem);\n        if (elem.imageHref?.id) {\n            this.tasks.push(this.document?.loadDocumentImage(elem.imageHref.id, this.currentPart)\n                .then(x => result.setAttribute("href", x)));\n        }\n        container.appendChild(result);\n        requestAnimationFrame(() => {\n            const bb = container.firstElementChild.getBBox();\n            container.setAttribute("width", `${Math.ceil(bb.x + bb.width)}`);\n            container.setAttribute("height", `${Math.ceil(bb.y + bb.height)}`);\n        });\n        return container;\n    }\n    renderVmlChildElement(elem) {\n        const result = this.createSvgElement(elem.tagName);\n        Object.entries(elem.attrs).forEach(([k, v]) => result.setAttribute(k, v));\n        for (let child of elem.children) {\n            if (child.type == DomType.VmlElement) {\n                result.appendChild(this.renderVmlChildElement(child));\n            }\n            else {\n                result.appendChild(...asArray(this.renderElement(child)));\n            }\n        }\n        return result;\n    }',
          'renderVmlElement(elem) {\n        if (elem.children?.length === 1 && elem.children[0].imageHref?.id) {\n            const imgEl = this.h({ tagName: "img", style: elem.cssStyleText || "" });\n            imgEl.style.display = imgEl.style.display || "inline-block";\n            imgEl.style.verticalAlign = "middle";\n            this.tasks.push(this.document?.loadDocumentImage(elem.children[0].imageHref.id, this.currentPart)\n                .then(x => { if (x) imgEl.src = x; }));\n            return imgEl;\n        }\n        if (elem.children?.length === 1 && elem.children[0].tagName === "foreignObject") {\n            const box = this.h({ tagName: "div", style: elem.cssStyleText || "", children: elem.children[0].children.flatMap(c => asArray(this.renderElement(c))).filter(Boolean) });\n            return box;\n        }\n        var container = this.h({ ns: ns.svg, tagName: "svg", style: elem.cssStyleText });\n        const result = this.renderVmlChildElement(elem);\n        container.appendChild(result);\n        if (!/(?:^|;)\\s*width\\s*:/i.test(elem.cssStyleText || "")) {\n            requestAnimationFrame(() => {\n                try {\n                    const bb = container.firstElementChild?.getBBox?.();\n                    if (bb && bb.width > 0 && bb.height > 0) {\n                        container.setAttribute("width", `${Math.ceil(bb.x + bb.width)}`);\n                        container.setAttribute("height", `${Math.ceil(bb.y + bb.height)}`);\n                    }\n                } catch {}\n            });\n        }\n        return container;\n    }\n    renderVmlChildElement(elem) {\n        const result = this.createSvgElement(elem.tagName);\n        Object.entries(elem.attrs).forEach(([k, v]) => result.setAttribute(k, v));\n        if (elem.imageHref?.id) {\n            this.tasks.push(this.document?.loadDocumentImage(elem.imageHref.id, this.currentPart)\n                .then(x => { if (x) result.setAttribute("href", x); }));\n        }\n        for (let child of elem.children) {\n            if (child.type == DomType.VmlElement) {\n                result.appendChild(this.renderVmlChildElement(child));\n            }\n            else {\n                result.appendChild(...asArray(this.renderElement(child)).filter(Boolean));\n            }\n        }\n        return result;\n    }',
        ],
        // D14: Eliminate sluggish/zoom-corrupted 500ms setTimeout tab refresh (handled synchronously at zoom=1 in viewer.js)
        [
          'refreshTabStops() {\n        if (!this.options.experimental)\n            return;\n        setTimeout(() => {\n            const pixelToPoint = computePixelToPoint();\n            for (let tab of this.currentTabs) {\n                updateTabStop(tab.span, tab.stops, this.defaultTabSize, pixelToPoint);\n            }\n        }, 500);\n    }',
          'refreshTabStops() {}',
        ],
      ];

      let norm = src.replace(/\r\n/g, '\n');
      for (const [from, to] of docxPatches) {
        if (!norm.includes(from)) {
          throw new Error(`Expected docx-preview patch target not found:\n${from}`);
        }
        norm = norm.replace(from, to);
      }
      return { contents: DOCX_HELPER_CODE + '\n' + norm, loader: 'js' };
    });
  },
};

// 3. Bundle browser viewer script with comprehensive universal fixes for pptx-preview + docx-preview
const patchPptxPreviewPlugin = {
  name: 'patch-pptx-preview',
  setup(build) {
    build.onLoad({ filter: /pptx-preview[\\/]dist[\\/]pptx-preview\.es\.js$/ }, (args) => {
      let src = readFileSync(args.path, 'utf8');
      const patches = [
        // Fix 1: Eliminate 635x blow-up bug when off.x/y == 0 or <= 20000 EMU inside <p:grpSp>
        [
          'function u(t){return Math.abs(t)>2e4?"emu":"point"}',
          'function u(t){return"emu"}',
        ],
        // Fix 2: Missing "px" unit on slide/master backgroundImage backgroundSize
        [
          'r.style.backgroundSize="".concat(g," ").concat(x)',
          'r.style.backgroundSize="".concat(g,"px ").concat(x,"px")',
        ],
        // Fix 3: <a:ln><a:noFill/></a:ln> must clear theme lnRef border instead of returning {}
        [
          'function R(t,e,a){var r={};if(!c(t,"a:noFill")){',
          'function R(t,e,a){var r={};if(c(t,"a:noFill")){return{width:0,color:{color:"transparent"}}}if(!c(t,"a:noFill")){',
        ],
        // Fix 4: <p:spPr><a:noFill/></p:spPr> must prevent falling back to theme fillRef
        [
          'else{var r=c(this.source,["p:style","a:fillRef"]);r&&(this.background=g(r,this.theme,this))}',
          'else if(!c(this.source,["p:spPr","a:noFill"])){var r=c(this.source,["p:style","a:fillRef"]);r&&(this.background=g(r,this.theme,this))}',
        ],
        // Fix 5: Parse OOXML <a:tile> attributes in blipFill
        [
          'var h=c(t,["a:stretch","a:fillRect","attrs"]);return h&&(n.fillRect={},h.b&&(n.fillRect.b=h.b/1e5),h.t&&(n.fillRect.t=h.t/1e5),h.r&&(n.fillRect.r=h.r/1e5),h.l&&(n.fillRect.l=h.l/1e5)),n}',
          'var h=c(t,["a:stretch","a:fillRect","attrs"]);h&&(n.fillRect={},h.b&&(n.fillRect.b=h.b/1e5),h.t&&(n.fillRect.t=h.t/1e5),h.r&&(n.fillRect.r=h.r/1e5),h.l&&(n.fillRect.l=h.l/1e5));var tl=c(t,["a:tile","attrs"]);return tl&&(n.tile={tx:tl.tx?f(parseInt(tl.tx)):0,ty:tl.ty?f(parseInt(tl.ty)):0,sx:tl.sx?parseInt(tl.sx)/1e5:1,sy:tl.sy?parseInt(tl.sy)/1e5:1}),n}',
        ],
        // Fix 6: Render <a:tile> at exact 1:1 PowerPoint pt scale (PNG/GIF/JPEG) & keep aspect ratio on uncropped fills
        [
          'g.setAttribute("href",c),g.setAttribute("preserveAspectRatio","none");var x=o.w*y,L=o.h*u,M=o.w*(1-y-w),A=o.h*(1-u-p);g.setAttribute("width",M+""),g.setAttribute("height",A+""),g.setAttribute("x",x+""),g.setAttribute("y",L+""),',
          'g.setAttribute("href",c);if(n.tile&&typeof c==="string"){var _dim=__lpGetImgDim(c);if(_dim&&_dim.w>0&&_dim.h>0){var _tw=_dim.w*0.75*n.tile.sx,_th=_dim.h*0.75*n.tile.sy;m.setAttribute("x",n.tile.tx+""),m.setAttribute("y",n.tile.ty+""),m.setAttribute("width",_tw+""),m.setAttribute("height",_th+""),g.setAttribute("preserveAspectRatio","none"),g.setAttribute("width",_tw+""),g.setAttribute("height",_th+""),g.setAttribute("x","0"),g.setAttribute("y","0")}else{g.setAttribute("preserveAspectRatio","xMidYMid meet"),g.setAttribute("width",o.w+""),g.setAttribute("height",o.h+""),g.setAttribute("x","0"),g.setAttribute("y","0")}}else{g.setAttribute("preserveAspectRatio",(s&&Object.keys(s).length)?"none":"xMidYMid slice");var x=o.w*y,L=o.h*u,M=o.w*(1-y-w),A=o.h*(1-u-p);g.setAttribute("width",M+""),g.setAttribute("height",A+""),g.setAttribute("x",x+""),g.setAttribute("y",L+"")};',
        ],
        // Fix 7: Unwrap <mc:AlternateContent> in Z() (PowerPoint wraps native math shapes, charts, modern objects in mc:AlternateContent!)
        [
          'function Z(t,e,n,o,i){return a(this,void 0,void 0,(function(){var a,s,h,l,p,d,u,f,y,v,w,b,m,g,x,L,M,A,P,k,j;return r(this,(function(r){switch(r.label){case 0:for(h in s=[],a=e)s.push(h);',
          'function Z(t,e,n,o,i){if(e&&e["mc:AlternateContent"]){var _ac=Array.isArray(e["mc:AlternateContent"])?e["mc:AlternateContent"]:[e["mc:AlternateContent"]],_cp=Object.assign({},e);delete _cp["mc:AlternateContent"];for(var _ci=0;_ci<_ac.length;_ci++){var _br=_ac[_ci]["mc:Choice"]||_ac[_ci]["mc:Fallback"];if(!_br)continue;Array.isArray(_br)&&(_br=_br[0]);for(var _bks=["p:sp","p:pic","p:cxnSp","p:graphicFrame","p:grpSp"],_bi=0;_bi<_bks.length;_bi++){var _bk=_bks[_bi];if(!_br[_bk])continue;var _ad=Array.isArray(_br[_bk])?_br[_bk]:[_br[_bk]];_cp[_bk]=_cp[_bk]?(Array.isArray(_cp[_bk])?_cp[_bk]:[_cp[_bk]]).concat(_ad):_ad}}e=_cp}return a(this,void 0,void 0,(function(){var a,s,h,l,p,d,u,f,y,v,w,b,m,g,x,L,M,A,P,k,j;return r(this,(function(r){switch(r.label){case 0:for(h in s=[],a=e)s.push(h);',
        ],
        // Fix 8: Parse native PowerPoint OMML math (<a14:m>, <mc:AlternateContent>) and dynamic fields (<a:fld>) in paragraphs
        [
          'var i=c(e,["a:r"])||[];Array.isArray(i)||(i=[i]);var s=c(e,["a:br"])||[];return Array.isArray(s)||(s=[s]),(i=i.concat(s.map((function(e){return t({isBr:!0},e)})))).sort((function(t,e){return c(t,["attrs","order"])-c(e,["attrs","order"])})),r.rows=i.map((function(t){return a._parseRow(t)})),',
          'var i=c(e,["a:r"])||[];Array.isArray(i)||(i=[i]);var s=c(e,["a:br"])||[];Array.isArray(s)||(s=[s]);var fl=c(e,["a:fld"])||[];Array.isArray(fl)||(fl=[fl]);var ms=c(e,["a14:m"])||[];Array.isArray(ms)||(ms=[ms]);var ac=c(e,["mc:AlternateContent"])||[];Array.isArray(ac)||(ac=[ac]);ac.forEach(function(x){var ch=c(x,["mc:Choice","a14:m"]);if(ch){var arr=Array.isArray(ch)?ch:[ch];arr.forEach(function(z){ms.push(z)})}});return (i=i.concat(fl).concat(s.map((function(e){return t({isBr:!0},e)}))).concat(ms.map((function(e){return t({isMath:!0},e)})))).sort((function(t,e){return c(t,["attrs","order"])-c(e,["attrs","order"])})),r.rows=i.map((function(t){return a._parseRow(t)})),',
        ],
        [
          '_parseRow=function(t){if(t.isBr)return{isBr:!0};',
          '_parseRow=function(t){if(t.isBr)return{isBr:!0};if(t.isMath)return{isMath:!0,mathObj:t,props:{}};',
        ],
        [
          'x.isBr?w.appendChild(document.createElement("br")):w.appendChild(X(x,t(t({},h),{marginTop:Math.floor(.2*u())}),r.bodyProps))',
          'x.isBr?w.appendChild(document.createElement("br")):x.isMath?w.appendChild(__lpRenderMath(x.mathObj,h,S)):w.appendChild(X(x,t(t({},h),{marginTop:Math.floor(.2*u())}),r.bodyProps))',
        ],
        // Fix 9: Preserve custom Unicode bullet characters (like ✓, ▸, –) instead of replacing them with ■
        [
          '{n:"■",l:"●",u:"◆",p:"□","ü":"✔","Ø":"➢","•":"•"}[e.buChar]||"■"',
          '{n:"■",l:"●",u:"◆",p:"□","ü":"✔","Ø":"➢","•":"•"}[e.buChar]||e.buChar||"■"',
        ],
        // Fix 10: Support missing preset brace/bracket vector shapes (rightBrace, leftBrace, rightBracket, leftBracket, bracePair, bracketPair)
        [
          'case"flowChartProcess":case"rect":d=ht(e);break;',
          'case"rightBrace":d=function(t){var e=t.extend,a=J("path"),w=e.w,h=e.h,r=Math.min(w*0.5,h*0.12);a.setAttribute("d","M 0,0 Q "+w*0.5+",0 "+w*0.5+","+r+" L "+w*0.5+","+(h*0.5-r)+" Q "+w*0.5+","+h*0.5+" "+w+","+h*0.5+" Q "+w*0.5+","+h*0.5+" "+w*0.5+","+(h*0.5+r)+" L "+w*0.5+","+(h-r)+" Q "+w*0.5+","+h+" 0,"+h);return a}(e),y=!1;break;case"leftBrace":d=function(t){var e=t.extend,a=J("path"),w=e.w,h=e.h,r=Math.min(w*0.5,h*0.12);a.setAttribute("d","M "+w+",0 Q "+w*0.5+",0 "+w*0.5+","+r+" L "+w*0.5+","+(h*0.5-r)+" Q "+w*0.5+","+h*0.5+" 0,"+h*0.5+" Q "+w*0.5+","+h*0.5+" "+w*0.5+","+(h*0.5+r)+" L "+w*0.5+","+(h-r)+" Q "+w*0.5+","+h+" "+w+","+h);return a}(e),y=!1;break;case"rightBracket":d=function(t){var e=t.extend,a=J("path"),w=e.w,h=e.h,r=Math.min(w,h*0.15);a.setAttribute("d","M 0,0 Q "+w+",0 "+w+","+r+" L "+w+","+(h-r)+" Q "+w+","+h+" 0,"+h);return a}(e),y=!1;break;case"leftBracket":d=function(t){var e=t.extend,a=J("path"),w=e.w,h=e.h,r=Math.min(w,h*0.15);a.setAttribute("d","M "+w+",0 Q 0,0 0,"+r+" L 0,"+(h-r)+" Q 0,"+h+" "+w+","+h);return a}(e),y=!1;break;case"bracePair":d=function(t){var e=t.extend,a=J("path"),w=e.w,h=e.h,b=Math.min(w*0.12,18),r=Math.min(b*0.5,h*0.12);a.setAttribute("d","M "+b+",0 Q "+b*0.5+",0 "+b*0.5+","+r+" L "+b*0.5+","+(h*0.5-r)+" Q "+b*0.5+","+h*0.5+" 0,"+h*0.5+" Q "+b*0.5+","+h*0.5+" "+b*0.5+","+(h*0.5+r)+" L "+b*0.5+","+(h-r)+" Q "+b*0.5+","+h+" "+b+","+h+" M "+(w-b)+",0 Q "+(w-b*0.5)+",0 "+(w-b*0.5)+","+r+" L "+(w-b*0.5)+","+(h*0.5-r)+" Q "+(w-b*0.5)+","+h*0.5+" "+w+","+h*0.5+" Q "+(w-b*0.5)+","+h*0.5+" "+(w-b*0.5)+","+(h*0.5+r)+" L "+(w-b*0.5)+","+(h-r)+" Q "+(w-b*0.5)+","+h+" "+(w-b)+","+h);return a}(e),y=!1;break;case"bracketPair":d=function(t){var e=t.extend,a=J("path"),w=e.w,h=e.h,b=Math.min(w*0.1,14),r=Math.min(b,h*0.15);a.setAttribute("d","M "+b+",0 Q 0,0 0,"+r+" L 0,"+(h-r)+" Q 0,"+h+" "+b+","+h+" M "+(w-b)+",0 Q "+w+",0 "+w+","+r+" L "+w+","+(h-r)+" Q "+w+","+h+" "+(w-b)+","+h);return a}(e),y=!1;break;case"flowChartProcess":case"rect":d=ht(e);break;',
        ],
        // Fix 11: Respect a:bodyPr wrap="none" and enforce table-layout: fixed for exact column widths
        [
          'h.style.padding=l.join(" ");',
          'h.style.padding=l.join(" ");if(s.wrap==="none"){h.style.whiteSpace="nowrap";}',
        ],
        [
          'var i=document.createElement("table");return i.style.borderCollapse="collapse",',
          'var i=document.createElement("table");return i.style.borderCollapse="collapse",i.style.width=a.w+"px",i.style.tableLayout="fixed",',
        ],
      ];
      for (const [from, to] of patches) {
        if (!src.includes(from)) {
          throw new Error(`Expected pptx-preview patch target not found: ${from}`);
        }
        src = src.replace(from, to);
      }
      return { contents: HELPER_CODE + '\n' + src, loader: 'js' };
    });
  },
};

const viewerRes = await esbuild.build({
  entryPoints: [resolve(rootDir, 'src/viewer.js')],
  bundle: true,
  platform: 'browser',
  target: 'es2022',
  format: 'iife',
  write: false,
  minify: true,
  plugins: [patchDocxPreviewPlugin, patchPptxPreviewPlugin],
  define: {
    'process.env.NODE_ENV': '"production"',
    global: 'window',
  },
});

const jsBundle = viewerRes.outputFiles[0].text;
const cssText = readFileSync(resolve(rootDir, 'src/viewer.css'), 'utf8');
const template = readFileSync(resolve(rootDir, 'src/viewer.template.html'), 'utf8');

const safeJs = jsBundle.replace(/<\/script>/gi, '<\\/script>');
const finalHtml = template
  .replace('/*__VIEWER_CSS__*/', () => cssText)
  .replace('/*__VIEWER_JS__*/', () => safeJs);

const outHtmlPath = resolve(rootDir, 'dist/viewer.html');
writeFileSync(outHtmlPath, finalHtml, 'utf8');

if (shouldInstall && resolve(installDir) !== resolve(rootDir)) {
  mkdirSync(resolve(installDir, 'server'), { recursive: true });
  mkdirSync(resolve(installDir, 'dist'), { recursive: true });
  mkdirSync(resolve(installDir, 'assets'), { recursive: true });
  for (const rel of ['plugin.json', 'mcp_config.json', 'assets/logo.svg', 'server/index.mjs', 'dist/viewer.html']) {
    const srcFile = resolve(rootDir, rel);
    if (existsSync(srcFile)) {
      copyFileSync(srcFile, resolve(installDir, rel));
    }
  }
  console.log(`Installed plugin files to ${installDir}`);
}

const htmlBytes = Buffer.byteLength(finalHtml, 'utf8');
console.log(`Built server/index.mjs and dist/viewer.html (${(htmlBytes / 1024 / 1024).toFixed(2)} MiB)`);
if (htmlBytes >= 9.5 * 1024 * 1024) {
  throw new Error(`viewer.html exceeds safe size budget: ${htmlBytes} bytes`);
}
