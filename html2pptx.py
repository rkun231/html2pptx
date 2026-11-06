# -*- coding: utf-8 -*-
"""
html2pptx — HTML 슬라이드를 '편집 가능한' PowerPoint(.pptx)로 바꿉니다.

동작 방식
  1) 브라우저(Chromium/Chrome/Edge)로 HTML을 실제로 그려서
  2) 각 요소의 위치·색·글꼴을 읽은 뒤
  3) PPT의 도형·텍스트상자·그림으로 다시 만듭니다.
  → 글자는 PPT에서 바로 고칠 수 있는 진짜 텍스트로 들어갑니다.

사용법
  python html2pptx.py 슬라이드.html                 # 슬라이드.pptx 생성
  python html2pptx.py a.html b.html                 # 파일마다 따로 변환
  python html2pptx.py a.html b.html --merge -o 합본.pptx
  python html2pptx.py 폴더                           # 폴더 안 html 전부 → 한 파일
  python html2pptx.py 슬라이드.html --mode image     # 슬라이드 통째로 그림(편집 불가, 모양은 100% 동일)

HTML 규칙
  - 슬라이드 하나 = class="slide" 요소 하나 (없으면 <section>, 그것도 없으면 페이지 전체를 한 장으로)
  - <svg>, <canvas>, data-ppt="image" → 그림으로 들어감
  - data-ppt="skip" → 제외
  - <aside class="notes"> → 발표자 노트
"""
import argparse
import base64
import io
import re
import sys
import urllib.parse
import urllib.request
from pathlib import Path

try:
    from playwright.sync_api import sync_playwright
    from pptx import Presentation
    from pptx.util import Emu, Pt
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE
    from pptx.enum.dml import MSO_LINE
    from pptx.dml.color import RGBColor
    from pptx.chart.data import CategoryChartData, XyChartData
    from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_MARKER_STYLE
    from pptx.oxml.ns import qn
    from lxml import etree
    from PIL import Image
except ImportError as e:
    print("필요한 패키지가 없습니다:", e)
    print("지금 실행된 파이썬:", sys.executable)
    print("이 파이썬에 설치하세요:")
    print(f'   "{sys.executable}" -m pip install python-pptx playwright pillow')
    sys.exit(1)

PX = 9525  # 1px(96dpi) = 9525 EMU
GENERIC_FONTS = {
    "serif", "sans-serif", "monospace", "cursive", "fantasy", "system-ui",
    "ui-sans-serif", "ui-serif", "ui-monospace", "ui-rounded",
    "-apple-system", "BlinkMacSystemFont", "emoji", "math",
}

# ---------------------------------------------------------------------------
# 브라우저 안에서 실행되는 추출 스크립트
# ---------------------------------------------------------------------------
EXTRACT_JS = r"""
async (opts) => {
  if (document.fonts && document.fonts.ready) await document.fonts.ready;

  // ---------- 슬라이드 찾기 ----------
  let slides = [];
  for (const sel of opts.selectors) {
    slides = Array.from(document.querySelectorAll(sel));
    slides = slides.filter(s => !slides.some(o => o !== s && o.contains(s)));
    if (slides.length) break;
  }
  let wholePage = false;
  if (!slides.length) { slides = [document.body]; wholePage = true; }

  // ---------- 색 ----------
  const cv = document.createElement('canvas'); cv.width = cv.height = 1;
  const cx = cv.getContext('2d', { willReadFrequently: true });
  const colorCache = new Map();
  function parseColor(str) {
    if (!str) return null;
    str = str.trim();
    if (colorCache.has(str)) return colorCache.get(str);
    let res = null;
    const m = str.match(/^rgba?\(\s*([\d.]+)[,\s]+([\d.]+)[,\s]+([\d.]+)(?:\s*[,\/]\s*([\d.]+)(%?))?\s*\)$/);
    if (m) {
      let a = m[4] === undefined ? 1 : parseFloat(m[4]) / (m[5] ? 100 : 1);
      const hex = [m[1], m[2], m[3]].map(v => Math.max(0, Math.min(255, Math.round(+v))).toString(16).padStart(2, '0')).join('');
      res = a > 0.001 ? { hex, a } : null;
    } else if (str !== 'transparent' && str !== 'none' && str !== 'currentcolor') {
      cx.clearRect(0, 0, 1, 1); cx.fillStyle = 'rgba(0,0,0,0)'; cx.fillStyle = str; cx.fillRect(0, 0, 1, 1);
      const d = cx.getImageData(0, 0, 1, 1).data;
      if (d[3] > 0) res = { hex: [d[0], d[1], d[2]].map(v => v.toString(16).padStart(2, '0')).join(''), a: d[3] / 255 };
    }
    colorCache.set(str, res);
    return res;
  }

  // ---------- 글꼴: 실제로 설치/로드된 첫 글꼴을 고른다 ----------
  const fontCache = new Map();
  function fontAvailable(fam) {
    if (fontCache.has(fam)) return fontCache.get(fam);
    const test = 'mmmmmmmmmwwwwwlli10 가나다라마바사 ABCxyz';
    let ok = false;
    for (const base of ['monospace', 'serif', 'sans-serif']) {
      cx.font = `72px ${base}`; const w0 = cx.measureText(test).width;
      cx.font = `72px "${fam}", ${base}`; const w1 = cx.measureText(test).width;
      if (Math.abs(w1 - w0) > 0.5) { ok = true; break; }
    }
    fontCache.set(fam, ok);
    return ok;
  }
  const generic = new Set(opts.generics);
  function pickFont(ff) {
    const fams = ff.split(',').map(s => s.trim().replace(/^["']|["']$/g, '')).filter(Boolean);
    for (const f of fams) {
      if (generic.has(f)) return { generic: f };
      if (fontAvailable(f)) return { name: f };
    }
    return { generic: 'sans-serif' };
  }

  // ---------- 유틸 ----------
  function splitTop(s) {
    const parts = []; let d = 0, cur = '';
    for (const ch of s) {
      if (ch === '(') d++;
      if (ch === ')') d--;
      if (ch === ',' && d === 0) { parts.push(cur.trim()); cur = ''; } else cur += ch;
    }
    if (cur.trim()) parts.push(cur.trim());
    return parts;
  }
  function parseAngle(s) {
    const v = parseFloat(s);
    if (s.endsWith('turn')) return v * 360;
    if (s.endsWith('grad')) return v * 0.9;
    if (s.endsWith('rad')) return v * 180 / Math.PI;
    return v;
  }
  const TO = { 'to top': 0, 'to right': 90, 'to bottom': 180, 'to left': 270,
    'to top right': 45, 'to right top': 45, 'to bottom right': 135, 'to right bottom': 135,
    'to bottom left': 225, 'to left bottom': 225, 'to top left': 315, 'to left top': 315 };
  function parseLinear(bgi) {
    if (splitTop(bgi).length !== 1) return null;            // 배경 여러 겹
    const m = bgi.match(/^linear-gradient\(([\s\S]*)\)$/);
    if (!m) return null;
    const args = splitTop(m[1]);
    let angle = 180;
    let a0 = args[0].replace(/\s*in\s+[a-z-]+(\s+(shorter|longer|increasing|decreasing)\s+hue)?/i, '').trim();
    if (/^-?[\d.]+(deg|turn|rad|grad)$/.test(a0)) { angle = parseAngle(a0); args.shift(); }
    else if (TO[a0] !== undefined) { angle = TO[a0]; args.shift(); }
    else if (a0 === '') args.shift();
    const stops = [];
    for (const a of args) {
      const mm = a.match(/^(.*\))\s*(.*)$/) || a.match(/^(\S+)\s*(.*)$/);
      if (!mm) continue;
      const col = parseColor(mm[1]);
      if (!col) {
        if (/^(transparent)$/.test(mm[1])) stops.push({ hex: 'ffffff', a: 0, pos: null, raw: mm[2] });
        continue;
      }
      stops.push({ hex: col.hex, a: col.a, pos: null, raw: mm[2] });
    }
    if (stops.length < 2) return null;
    for (const s of stops) {
      const p = (s.raw || '').split(/\s+/)[0];
      if (p && p.endsWith('%')) s.pos = parseFloat(p) / 100;
      delete s.raw;
    }
    if (stops[0].pos === null) stops[0].pos = 0;
    if (stops[stops.length - 1].pos === null) stops[stops.length - 1].pos = 1;
    for (let i = 1; i < stops.length - 1; i++) {
      if (stops[i].pos === null) {
        let j = i; while (stops[j].pos === null) j++;
        const p0 = stops[i - 1].pos, p1 = stops[j].pos;
        for (let k = i; k < j; k++) stops[k].pos = p0 + (p1 - p0) * (k - i + 1) / (j - i + 1);
      }
    }
    return { type: 'grad', angle, stops };
  }
  function radiusPx(v, w, h) {
    const t = (v || '0').split(/\s+/)[0];
    if (t.endsWith('%')) return { pct: parseFloat(t), px: parseFloat(t) / 100 * Math.min(w, h) };
    return { pct: null, px: parseFloat(t) || 0 };
  }

  const opCache = new Map();
  function opacityOf(el, stop) {
    if (opCache.has(el)) return opCache.get(el);
    let o = parseFloat(getComputedStyle(el).opacity);
    if (el !== stop && el.parentElement) o *= opacityOf(el.parentElement, stop);
    opCache.set(el, o);
    return o;
  }

  // ---------- 차트 (Chart.js 또는 data-chart='{...}') ----------
  const strColor = v => (typeof v === 'string') ? parseColor(v) : null;
  const pick = (v, j) => Array.isArray(v) ? v[j % v.length] : v;
  function chartInfo(el) {
    try {
      let ch = null, cfg = null;
      if (el.dataset && el.dataset.chart) cfg = JSON.parse(el.dataset.chart);
      else if (el.tagName === 'CANVAS' && window.Chart && window.Chart.getChart) {
        ch = window.Chart.getChart(el);
        if (!ch) return null;
      } else return null;
      const type = ch ? ch.config.type : cfg.type;
      const data = ch ? ch.data : (cfg.data || {});
      const o = ch ? ch.options : (cfg.options || {});
      const plug = o.plugins || {};
      const indexAxis = o.indexAxis || 'x';
      const valAx = indexAxis === 'y' ? 'x' : 'y', catAx = indexAxis === 'y' ? 'y' : 'x';
      const sc = o.scales || {};
      const datasets = [];
      (data.datasets || []).forEach((ds, i) => {
        if (ch && !ch.isDatasetVisible(i)) return;
        const meta = ch ? ch.getDatasetMeta(i) : null;
        const pts = [], ptBorder = [];
        const n = (ds.data || []).length;
        for (let j = 0; j < n; j++) {
          const e = meta && meta.data && meta.data[j];
          pts.push(strColor(e && e.options ? e.options.backgroundColor : null) || strColor(pick(ds.backgroundColor, j)));
          ptBorder.push(strColor(e && e.options ? e.options.borderColor : null) || strColor(pick(ds.borderColor, j)));
        }
        const dopt = meta && meta.dataset && meta.dataset.options;
        const line = strColor(dopt ? dopt.borderColor : null) || strColor(pick(ds.borderColor, 0)) || pts[0];
        const fillc = strColor(dopt ? dopt.backgroundColor : null) || strColor(pick(ds.backgroundColor, 0)) || pts[0];
        const pr = ds.pointRadius !== undefined ? ds.pointRadius : (o.elements && o.elements.point ? o.elements.point.radius : 3);
        datasets.push({
          label: String(ds.label || ('계열' + (i + 1))),
          type: ds.type || type,
          values: (ds.data || []).map(v => (v === null || v === undefined) ? null : (typeof v === 'object' ? { x: +v.x, y: +v.y } : +v)),
          fill: !!ds.fill && ds.fill !== 'false', tension: +(ds.tension || (o.elements && o.elements.line && o.elements.line.tension) || 0),
          pts, ptBorder, line, fillc,
          bw: ds.borderWidth !== undefined ? +ds.borderWidth : null,
          pr: Array.isArray(pr) ? pr[0] : +pr,
          cp: ds.categoryPercentage, bp: ds.barPercentage,
        });
      });
      let tickColor = null, gridColor = null, gridOn = true, fontSize = 12, family = null;
      if (ch) {
        try { const s = ch.scales[valAx]; tickColor = strColor(s.options.ticks.color); gridColor = strColor(s.options.grid.color); gridOn = s.options.grid.display !== false; } catch (e) {}
        try { fontSize = window.Chart.defaults.font.size || 12; family = window.Chart.defaults.font.family; } catch (e) {}
      }
      const vs = sc[valAx] || {};
      const textColor = strColor(o.color) || tickColor || (ch ? strColor(window.Chart.defaults.color) : null) || { hex: '666666', a: 1 };
      return {
        type, labels: (data.labels || []).map(String), datasets, indexAxis,
        stacked: !!((sc.x && sc.x.stacked) || (sc.y && sc.y.stacked)),
        legend: !(plug.legend && plug.legend.display === false),
        legendPos: (plug.legend && plug.legend.position) || 'top',
        title: (plug.title && plug.title.display && plug.title.text) ? [].concat(plug.title.text).join(' ') : null,
        min: (vs.min !== undefined) ? +vs.min : null, max: (vs.max !== undefined) ? +vs.max : null,
        cutout: o.cutout !== undefined ? String(o.cutout) : '50%',
        textColor, tickColor: tickColor || textColor, gridColor, gridOn,
        fontSize: +(o.font && o.font.size) || fontSize,
        font: pickFont((o.font && o.font.family) || family || getComputedStyle(el).fontFamily),
      };
    } catch (e) { return null; }
  }

  const RASTER_TAGS = new Set(['svg', 'canvas', 'video', 'iframe', 'object', 'embed', 'math']);
  const SKIP_TAGS = new Set(['script', 'style', 'template', 'noscript', 'head', 'meta', 'link', 'title']);
  let shotId = 0;
  function markShot(el, mode) {
    const id = String(++shotId);
    el.setAttribute('data-h2p-shot', id);
    return id;
  }

  const result = [];
  for (const S of slides) {
    opCache.clear();
    let SR = S.getBoundingClientRect();
    if (wholePage) SR = { left: 0, top: 0, width: Math.max(document.documentElement.clientWidth, 1), height: window.innerHeight };
    const items = [];
    let order = 0;
    const notesEls = Array.from(S.querySelectorAll(opts.notesSelector));
    const skipSet = new Set(notesEls);
    const notes = notesEls.map(n => (n.textContent || '').replace(/[ \t]+/g, ' ').trim()).filter(Boolean).join('\n');

    const rel = r => ({ x: r.left - SR.left, y: r.top - SR.top, w: r.width, h: r.height });
    const onSlide = b => b.w > 0.5 && b.h > 0.5 && b.x < SR.width && b.y < SR.height && b.x + b.w > 0 && b.y + b.h > 0;

    // 슬라이드 배경(투명하면 바깥 요소에서 찾기)
    let bgItem = null;

    function shapeFor(el, cs, b, z, op, isBg) {
      if (!onSlide(b) && !isBg) return;
      const clip = (cs.backgroundClip || '') + ' ' + (cs.webkitBackgroundClip || cs.getPropertyValue('-webkit-background-clip') || '');
      const clipText = clip.includes('text');
      const bg = clipText ? null : parseColor(cs.backgroundColor);
      const bgi = clipText ? 'none' : cs.backgroundImage;
      let fill = null, raster = false;
      if (bgi && bgi !== 'none') {
        const g = parseLinear(bgi);
        if (g && !(bg && g.stops.some(s => s.a < 0.99))) fill = g; else raster = true;
      }
      if (!fill && !raster && bg) fill = { type: 'solid', hex: bg.hex, a: bg.a };

      const sides = ['Top', 'Right', 'Bottom', 'Left'].map(s => {
        const w = parseFloat(cs['border' + s + 'Width']) || 0;
        const st = cs['border' + s + 'Style'];
        const c = parseColor(cs['border' + s + 'Color']);
        return (w > 0.01 && st !== 'none' && st !== 'hidden' && c) ? { w, hex: c.hex, a: c.a, style: st } : null;
      });
      const rr = [cs.borderTopLeftRadius, cs.borderTopRightRadius, cs.borderBottomRightRadius, cs.borderBottomLeftRadius].map(v => radiusPx(v, b.w, b.h));
      const hasShadow = cs.boxShadow && cs.boxShadow !== 'none';
      let shadow = null;
      if (hasShadow && !isBg) {
        // 첫 번째 그림자만: "rgba(0,0,0,.1) 0px 8px 24px 0px"
        const first = splitTop(cs.boxShadow)[0];
        if (!/inset/.test(first)) {
          const cm = first.match(/rgba?\([^)]*\)|#[0-9a-f]+/i);
          const nums = first.replace(/rgba?\([^)]*\)/i, '').trim().split(/\s+/).map(parseFloat).filter(v => !isNaN(v));
          const c = cm ? parseColor(cm[0]) : null;
          if (c && nums.length >= 2) shadow = { hex: c.hex, a: c.a, dx: nums[0], dy: nums[1], blur: nums[2] || 0 };
        }
      }
      if (!fill && !raster && !sides.some(Boolean)) return;

      if (isBg) { bgItem = { fill, raster, el }; if (raster) { bgItem.shot = markShot(el); } return; }

      // 도형 모양
      const R = rr.map(r => r.px);
      const minSide = Math.min(b.w, b.h);
      let geom = 'rect', radius = 0;
      const allPct50 = rr.every(r => r.pct !== null && r.pct >= 50);
      const allBig = R.every(r => r >= minSide / 2 - 0.5);
      if (allPct50 || (allBig && Math.abs(b.w - b.h) < 1.5)) geom = 'ellipse';
      else if (R.every(r => r < 0.5)) geom = 'rect';
      else if (R[0] > 0.5 && Math.abs(R[0] - R[1]) < 0.5 && R[2] < 0.5 && R[3] < 0.5) { geom = 'round2top'; radius = R[0]; }
      else if (R[2] > 0.5 && Math.abs(R[2] - R[3]) < 0.5 && R[0] < 0.5 && R[1] < 0.5) { geom = 'round2bottom'; radius = R[2]; }
      else { geom = 'round'; const nz = R.filter(r => r > 0.5); radius = nz.reduce((a, c) => a + c, 0) / nz.length; }
      radius = Math.min(radius, minSide / 2);

      const present = sides.filter(Boolean);
      const same = (p, q) => p && q && Math.abs(p.w - q.w) < 0.01 && p.hex === q.hex && Math.abs(p.a - q.a) < 0.01 && p.style === q.style;
      const uniform = present.length === 4 && sides.every(s => same(s, sides[0]));
      const base = { type: 'shape', z, order: 0, op, geom, radius, shadow };

      if (raster) {
        const id = markShot(el);
        items.push({ type: 'shot', id, mode: 'self', ...b, z, order: order++ });
        return;
      }
      if (!present.length || uniform) {
        const line = uniform ? { w: sides[0].w, hex: sides[0].hex, a: sides[0].a, style: sides[0].style } : null;
        items.push({ ...base, ...b, fill, line, order: order++ });
        return;
      }
      // 테두리 두께/색이 변마다 다름
      if (geom === 'rect') {
        items.push({ ...base, ...b, fill, line: null, order: order++ });
        const [t, r, btm, l] = sides;
        const strip = (s, x, y, w, h) => s && items.push({ type: 'shape', geom: 'rect', radius: 0, z, op, x, y, w, h, fill: { type: 'solid', hex: s.hex, a: s.a }, line: null, order: order++ });
        strip(t, b.x, b.y, b.w, t && t.w);
        strip(btm, b.x, btm ? b.y + b.h - btm.w : 0, b.w, btm && btm.w);
        strip(l, b.x, b.y, l && l.w, b.h);
        strip(r, r ? b.x + b.w - r.w : 0, b.y, r && r.w, b.h);
        return;
      }
      // 둥근 상자 + 한쪽만 굵은 강조선 (카드 윗선/왼쪽선): 겹쳐 그리기
      const idx = [0, 1, 2, 3].sort((i, j) => (sides[j] ? sides[j].w : 0) - (sides[i] ? sides[i].w : 0));
      const thick = sides[idx[0]];
      const others = [0, 1, 2, 3].filter(i => i !== idx[0]).map(i => sides[i]);
      const othersSame = others.every(s => !s) || others.every(s => same(s, others[0]));
      const opaqueFill = fill && (fill.type === 'solid' ? fill.a > 0.99 : fill.stops.every(s => s.a > 0.99));
      if (othersSame && opaqueFill) {
        items.push({ ...base, ...b, fill: { type: 'solid', hex: thick.hex, a: thick.a }, line: null, order: order++ });
        const inner = { ...b };
        const tw = thick.w;
        if (idx[0] === 0) { inner.y += tw; inner.h -= tw; }
        if (idx[0] === 2) { inner.h -= tw; }
        if (idx[0] === 3) { inner.x += tw; inner.w -= tw; }
        if (idx[0] === 1) { inner.w -= tw; }
        const o = others.find(Boolean);
        items.push({ ...base, shadow: null, ...inner, fill, line: o ? { w: o.w, hex: o.hex, a: o.a, style: o.style } : null, order: order++ });
        return;
      }
      const id = markShot(el);
      items.push({ type: 'shot', id, mode: 'self', ...b, z, order: order++ });
    }

    function runStyle(pe, pcs, op) {
      const f = pickFont(pcs.fontFamily);
      let col = parseColor(pcs.getPropertyValue('-webkit-text-fill-color'));
      if (!col) col = parseColor(pcs.color);
      if (!col) {
        // 그라데이션 글자(background-clip:text) → 첫 색으로
        for (let e = pe; e && e !== S.parentElement; e = e.parentElement) {
          const ecs = getComputedStyle(e);
          const clip = (ecs.backgroundClip || '') + (ecs.getPropertyValue('-webkit-background-clip') || '');
          if (clip.includes('text')) { const g = parseLinear(ecs.backgroundImage); if (g) col = { hex: g.stops[0].hex, a: g.stops[0].a }; break; }
        }
      }
      if (!col) col = { hex: '000000', a: 1 };
      const deco = pcs.textDecorationLine || pcs.textDecoration || '';
      const va = pcs.verticalAlign;
      return {
        font: f.name || null, generic: f.generic || null,
        size: parseFloat(pcs.fontSize),
        bold: (parseInt(pcs.fontWeight) || 400) >= 600,
        italic: pcs.fontStyle !== 'normal',
        underline: deco.includes('underline'),
        strike: deco.includes('line-through'),
        hex: col.hex, a: col.a * op,
        ls: pcs.letterSpacing === 'normal' ? 0 : (parseFloat(pcs.letterSpacing) || 0),
        sup: va === 'super' ? 1 : (va === 'sub' ? -1 : 0),
      };
    }

    function textFor(el, cs, z, op) {
      const runs = [], nodes = [];
      function collect(node, href) {
        for (const ch of node.childNodes) {
          if (ch.nodeType === 3) {
            const pe = ch.parentElement, pcs = getComputedStyle(pe);
            if (pcs.visibility === 'hidden') continue;
            let t = ch.textContent;
            const ws = pcs.whiteSpace || 'normal';
            const pre = ws.startsWith('pre') || ws === 'break-spaces';
            const tt = pcs.textTransform;
            const fix = s => tt === 'uppercase' ? s.toUpperCase() : tt === 'lowercase' ? s.toLowerCase() : tt === 'capitalize' ? s.replace(/(^|\s)(\S)/g, (m, a, c) => a + c.toUpperCase()) : s;
            const st = runStyle(pe, pcs, op);
            if (pre) {
              const lines = t.split('\n');
              lines.forEach((ln, i) => {
                if (i > 0) runs.push({ br: true });
                if (ln) runs.push({ text: fix(ln.replace(/\t/g, '    ')), ...st, href, pre: true });
              });
            } else {
              t = t.replace(/[ \t\n\r\f]+/g, ' ');
              if (t) runs.push({ text: fix(t), ...st, href });
            }
            nodes.push(ch);
          } else if (ch.nodeType === 1) {
            if (skipSet.has(ch) || (ch.dataset && ch.dataset.ppt === 'skip')) continue;
            const tag = ch.tagName.toLowerCase();
            if (tag === 'br') { runs.push({ br: true }); continue; }
            if (RASTER_TAGS.has(tag) || tag === 'img' || tag === 'input' || (ch.dataset && (ch.dataset.ppt === 'image' || ch.dataset.ppt === 'checkbox' || ch.dataset.chart))) continue;
            const ccs = getComputedStyle(ch);
            if (ccs.display === 'none') continue;
            if (ccs.display === 'inline' || ccs.display === 'contents') {
              collect(ch, (tag === 'a' && ch.href) ? ch.href : href);
            }
          }
        }
      }
      const a0 = el.closest('a[href]');
      collect(el, a0 ? a0.href : null);

      // 공백 정리
      let atStart = true;
      for (const r of runs) {
        if (r.br) { atStart = true; continue; }
        if (r.pre) { atStart = r.text.endsWith(' ') && false; continue; }
        if (atStart) r.text = r.text.replace(/^ +/, '');
        if (r.text) atStart = r.text.endsWith(' ');
      }
      let atEnd = true;
      for (let i = runs.length - 1; i >= 0; i--) {
        const r = runs[i];
        if (r.br) { atEnd = true; continue; }
        if (r.pre) { atEnd = false; continue; }
        if (atEnd) r.text = r.text.replace(/ +$/, '');
        if (r.text) atEnd = false;
      }
      let clean = runs.filter(r => r.br || r.text);
      while (clean.length && clean[clean.length - 1].br) clean.pop();
      while (clean.length && clean[0].br) clean.shift();
      if (!clean.some(r => !r.br)) return;

      // 실제로 글자가 그려진 위치
      const rects = [];
      for (const tn of nodes) {
        const rg = document.createRange(); rg.selectNodeContents(tn);
        for (const rc of rg.getClientRects()) if (rc.width > 0.1 && rc.height > 0.1) rects.push(rc);
      }
      if (!rects.length) return;
      let L = Infinity, T = Infinity, Rr = -Infinity, B = -Infinity;
      for (const rc of rects) { L = Math.min(L, rc.left); T = Math.min(T, rc.top); Rr = Math.max(Rr, rc.right); B = Math.max(B, rc.bottom); }
      const fs = parseFloat(cs.fontSize) || 16;
      const mids = rects.map(rc => (rc.top + rc.bottom) / 2).sort((a, b) => a - b);
      let lines = 1;
      for (let i = 1; i < mids.length; i++) if (mids[i] - mids[i - 1] > fs * 0.5) lines++;
      const forced = clean.filter(r => r.br).length + 1;
      const soft = lines > forced;

      const er = el.getBoundingClientRect();
      const pad = s => (parseFloat(cs['padding' + s]) || 0) + (parseFloat(cs['border' + s + 'Width']) || 0);
      const cL = er.left + pad('Left'), cR = er.right - pad('Right');
      let align = cs.textAlign;
      if (align === 'start' || align === '-webkit-left' || align === 'match-parent') align = cs.direction === 'rtl' ? 'right' : 'left';
      if (align === 'end' || align === '-webkit-right') align = cs.direction === 'rtl' ? 'left' : 'right';
      if (align === '-webkit-center') align = 'center';

      let x, w;
      if (soft) {
        x = Math.min(cL, L); w = Math.max(cR, Rr) - x;
        const extra = w * 0.03 + 2;
        if (align === 'center') { x -= extra / 2; } else if (align === 'right') { x -= extra; }
        w += extra;
      } else {
        x = L; w = Rr - L;
        const extra = w * 0.08 + 6;
        if (align === 'center') x -= extra / 2; else if (align === 'right') x -= extra;
        w += extra;
      }
      // 한 줄짜리는 줄간격을 고정하지 않아야 PPT에서 위아래 위치가 정확함
      let lh = (cs.lineHeight === 'normal' || lines === 1) ? null : parseFloat(cs.lineHeight);
      let y, h;
      if (lh) { h = lines * lh; y = (T + B) / 2 - h / 2; } else { y = T; h = B - T; }

      // 글머리표
      let bullet = null;
      if (cs.display === 'list-item' && cs.listStyleType && cs.listStyleType !== 'none') {
        const lt = cs.listStyleType;
        if (/decimal|alpha|roman|latin/.test(lt)) {
          const list = el.parentElement;
          let start = 1; if (list && list.tagName === 'OL' && list.hasAttribute('start')) start = parseInt(list.getAttribute('start')) || 1;
          let n = start; for (let s = el.previousElementSibling; s; s = s.previousElementSibling) if (s.tagName === 'LI') n++;
          if (el.hasAttribute('value')) n = parseInt(el.getAttribute('value')) || n;
          bullet = { num: n, kind: lt };
        } else {
          bullet = { char: lt === 'circle' ? '◦' : lt === 'square' ? '▪' : '•' };
        }
        const indent = fs * 1.3;
        bullet.indent = indent;
        bullet.hex = runs.find(r => !r.br) ? runs.find(r => !r.br).hex : '000000';
        x -= indent; w += indent;
      }
      const R0 = rel({ left: x, top: y, width: w, height: h });
      items.push({ type: 'text', ...R0, wrap: soft, align, lh, runs: clean, bullet, z, order: order++ });
    }

    function walk(el, z) {
      if (skipSet.has(el)) return;
      const tag = el.tagName.toLowerCase();
      if (SKIP_TAGS.has(tag)) return;
      if (el.dataset && el.dataset.ppt === 'skip') return;
      const cs = getComputedStyle(el);
      if (cs.display === 'none') return;
      if (cs.position !== 'static' && cs.zIndex !== 'auto') z = parseInt(cs.zIndex) || 0;
      const op = opacityOf(el, S);
      if (op < 0.01) return;
      const b = rel(el.getBoundingClientRect());
      const visible = cs.visibility !== 'hidden';
      const isSlide = el === S;

      // 체크박스 → 클릭할 때마다 켜고 끄는 PPT 체크박스
      const isCheck = (tag === 'input' && (el.type === 'checkbox' || el.type === 'radio')) || (el.dataset && el.dataset.ppt === 'checkbox');
      if (!isSlide && isCheck) {
        if (visible && onSlide(b)) {
          const checked = tag === 'input' ? el.checked
            : (el.dataset.checked === 'true' || /(^|\s)(on|checked|done|active|is-checked)(\s|$)/.test(el.className));
          let accent = null;
          if (tag === 'input') accent = parseColor(cs.accentColor);
          else accent = (parseFloat(cs.borderTopWidth) > 0 && parseColor(cs.borderTopColor)) || parseColor(cs.backgroundColor);
          if (!accent) accent = { hex: '2563eb', a: 1 };
          const bw = tag === 'input' ? Math.max(1.5, b.w / 10) : (parseFloat(cs.borderTopWidth) || 2);
          const rad = tag === 'input' ? (el.type === 'radio' ? b.w / 2 : b.w * 0.18) : radiusPx(cs.borderTopLeftRadius, b.w, b.h).px;
          const lab = el.closest('label');
          const hb = rel((lab || el).getBoundingClientRect());
          items.push({ type: 'check', ...b, checked, accent, bw, radius: rad, radio: el.type === 'radio', hit: hb, z, order: order++ });
        }
        return;
      }
      // 차트 → PPT 차트 (데이터 편집 가능)
      if (!isSlide && ((el.dataset && el.dataset.chart) || tag === 'canvas')) {
        const info = (visible && onSlide(b)) ? chartInfo(el) : null;
        if (info && info.datasets.length) {
          items.push({ type: 'chart', id: markShot(el), chart: info, ...b, z, order: order++ });
          return;
        }
      }
      if (!isSlide && ((el.dataset && el.dataset.ppt === 'image') || RASTER_TAGS.has(tag))) {
        if (visible && onSlide(b)) items.push({ type: 'shot', id: markShot(el), mode: 'full', ...b, z, order: order++ });
        return;
      }
      if (tag === 'img') {
        if (visible && onSlide(b)) items.push({ type: 'img', id: markShot(el), src: el.currentSrc || el.src, fit: cs.objectFit, pos: cs.objectPosition, nw: el.naturalWidth, nh: el.naturalHeight, op, ...b, z, order: order++ });
        return;
      }
      if (visible) shapeFor(el, cs, b, z, op, isSlide);
      for (const c of el.children) walk(c, z);
      if (visible && cs.display !== 'inline' && cs.display !== 'contents') textFor(el, cs, z, op);
    }
    walk(S, 0);

    // 슬라이드 자체에 배경이 없으면 바깥에서 찾기
    if (!bgItem) {
      for (let e = S.parentElement; e; e = e.parentElement) {
        const c = parseColor(getComputedStyle(e).backgroundColor);
        if (c) { bgItem = { fill: { type: 'solid', hex: c.hex, a: 1 }, raster: false }; break; }
      }
    }
    if (bgItem) delete bgItem.el;
    result.push({ w: SR.width, h: SR.height, items, notes, bg: bgItem });
  }
  return { slides: result, count: slides.length, wholePage };
}
"""

NO_ANIM_CSS = """
*, *::before, *::after {
  animation-duration: 0s !important; animation-delay: 0s !important;
  animation-iteration-count: 1 !important;
  transition: none !important; caret-color: transparent !important;
}
"""


# ---------------------------------------------------------------------------
# PPT 만들기 도우미
# ---------------------------------------------------------------------------
def emu(v):
    return Emu(int(round(v * PX)))


def _srgb(parent_tag, hexstr, alpha):
    el = etree.SubElement(parent_tag, qn("a:srgbClr"))
    el.set("val", hexstr.upper())
    if alpha is not None and alpha < 0.999:
        a = etree.SubElement(el, qn("a:alpha"))
        a.set("val", str(int(round(max(0, alpha) * 100000))))
    return el


def _add_alpha(srgb_el, alpha):
    if srgb_el is not None and alpha is not None and alpha < 0.999:
        a = etree.SubElement(srgb_el, qn("a:alpha"))
        a.set("val", str(int(round(max(0, alpha) * 100000))))


def apply_fill(fill_obj, spec, op=1.0, angle_offset=0):
    """fill_obj: shape.fill 또는 background.fill"""
    if spec is None:
        fill_obj.background()
        return
    if spec["type"] == "solid":
        fill_obj.solid()
        fill_obj.fore_color.rgb = RGBColor.from_string(spec["hex"].upper())
        _add_alpha(fill_obj._xPr.find(qn("a:solidFill")).find(qn("a:srgbClr")), spec["a"] * op)
        return
    # 선형 그라데이션
    fill_obj.gradient()
    grad = fill_obj._xPr.find(qn("a:gradFill"))
    gs_lst = grad.find(qn("a:gsLst"))
    for c in list(gs_lst):
        gs_lst.remove(c)
    for s in spec["stops"]:
        gs = etree.SubElement(gs_lst, qn("a:gs"))
        gs.set("pos", str(int(round(max(0, min(1, s["pos"])) * 100000))))
        _srgb(gs, s["hex"], s["a"] * op)
    lin = grad.find(qn("a:lin"))
    if lin is None:
        lin = etree.SubElement(grad, qn("a:lin"))
    ang = (spec["angle"] - 90 + angle_offset) % 360
    lin.set("ang", str(int(round(ang * 60000))))
    lin.set("scaled", "0")


def strip_style(shape):
    st = shape._element.find(qn("p:style"))
    if st is not None:
        shape._element.remove(st)


def add_shadow(shape, sh, op):
    spPr = shape._element.spPr
    eff = etree.SubElement(spPr, qn("a:effectLst"))
    o = etree.SubElement(eff, qn("a:outerShdw"))
    import math
    dist = math.hypot(sh["dx"], sh["dy"])
    ang = (math.degrees(math.atan2(sh["dy"], sh["dx"])) + 360) % 360
    o.set("blurRad", str(int(sh["blur"] * PX)))
    o.set("dist", str(int(dist * PX)))
    o.set("dir", str(int(ang * 60000)))
    o.set("algn", "ctr")
    o.set("rotWithShape", "0")
    _srgb(o, sh["hex"], sh["a"] * op)


GEOMS = {
    "rect": MSO_SHAPE.RECTANGLE,
    "round": MSO_SHAPE.ROUNDED_RECTANGLE,
    "ellipse": MSO_SHAPE.OVAL,
    "round2top": MSO_SHAPE.ROUND_2_SAME_RECTANGLE,
    "round2bottom": MSO_SHAPE.ROUND_2_SAME_RECTANGLE,
}
DASH = {"dashed": MSO_LINE.DASH, "dotted": MSO_LINE.ROUND_DOT}


def add_shape(slide, it):
    x, y, w, h = it["x"], it["y"], it["w"], it["h"]
    line = it.get("line")
    if line:  # CSS 테두리는 상자 안쪽, PPT 선은 가장자리 중앙 → 반 두께만큼 안으로
        half = line["w"] / 2
        x, y, w, h = x + half, y + half, max(w - line["w"], 0.5), max(h - line["w"], 0.5)
    elif it["geom"] == "rect" and (it.get("fill") or {}).get("type") == "solid" and it["fill"]["a"] > 0.99:
        # 붙어 있는 칸(표 셀 등) 사이에 실금이 보이지 않게 아주 살짝 겹치기
        x, y, w, h = x - 0.25, y - 0.25, w + 0.5, h + 0.5
    shp =slide.shapes.add_shape(GEOMS[it["geom"]], emu(x), emu(y), emu(w), emu(h))
    strip_style(shp)
    op = it.get("op", 1)
    m = min(w, h) or 1
    if it["geom"] == "round":
        shp.adjustments[0] = max(0, min(0.5, it["radius"] / m))
    elif it["geom"] in ("round2top", "round2bottom"):
        shp.adjustments[0] = max(0, min(0.5, it["radius"] / m))
        shp.adjustments[1] = 0
        if it["geom"] == "round2bottom":
            shp.rotation = 180
    apply_fill(shp.fill, it.get("fill"), op, 180 if it["geom"] == "round2bottom" else 0)
    if line:
        shp.line.width = emu(line["w"])
        shp.line.color.rgb = RGBColor.from_string(line["hex"].upper())
        ln = shp._element.spPr.find(qn("a:ln"))
        _add_alpha(ln.find(qn("a:solidFill")).find(qn("a:srgbClr")), line["a"] * op)
        if line.get("style") in DASH:
            shp.line.dash_style = DASH[line["style"]]
    else:
        shp.line.fill.background()
    if it.get("shadow"):
        add_shadow(shp, it["shadow"], op)
    return shp


ALIGN = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT, "justify": PP_ALIGN.JUSTIFY}
NUM_KIND = {"decimal": "arabicPeriod", "decimal-leading-zero": "arabicPeriod", "lower-alpha": "alphaLcPeriod",
            "lower-latin": "alphaLcPeriod", "upper-alpha": "alphaUcPeriod", "upper-latin": "alphaUcPeriod",
            "lower-roman": "romanLcPeriod", "upper-roman": "romanUcPeriod"}


def font_name(run, args):
    if args.font:
        return args.font
    if run.get("font"):
        return run["font"]
    g = run.get("generic") or "sans-serif"
    if g in ("monospace", "ui-monospace"):
        return "Consolas"
    if g in ("serif", "ui-serif"):
        return args.serif_font
    return args.default_font


def add_text(slide, it, args):
    tb = slide.shapes.add_textbox(emu(it["x"]), emu(it["y"]), emu(max(it["w"], 1)), emu(max(it["h"], 1)))
    tf = tb.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.word_wrap = bool(it["wrap"])
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.TOP
    p = tf.paragraphs[0]
    p.alignment = ALIGN.get(it["align"], PP_ALIGN.LEFT)
    if it.get("lh"):
        p.line_spacing = Pt(it["lh"] * 0.75)
    p.space_before = Pt(0)
    p.space_after = Pt(0)

    b = it.get("bullet")
    if b:
        pPr = p._p.get_or_add_pPr()
        pPr.set("marL", str(int(b["indent"] * PX)))
        pPr.set("indent", str(-int(b["indent"] * PX)))
        clr = etree.SubElement(pPr, qn("a:buClr"))
        _srgb(clr, b.get("hex", "000000"), 1)
        if "char" in b:
            bf = etree.SubElement(pPr, qn("a:buFont"))
            bf.set("typeface", "Arial")
            bc = etree.SubElement(pPr, qn("a:buChar"))
            bc.set("char", b["char"])
        else:
            an = etree.SubElement(pPr, qn("a:buAutoNum"))
            an.set("type", NUM_KIND.get(b["kind"], "arabicPeriod"))
            if b["num"] != 1:
                an.set("startAt", str(b["num"]))

    for r in it["runs"]:
        if r.get("br"):
            p.add_line_break()
            continue
        run = p.add_run()
        run.text = r["text"]
        f = run.font
        f.size = Pt(max(1, round(r["size"] * 0.75, 2)))
        f.bold = r["bold"]
        f.italic = r["italic"]
        if r["underline"]:
            f.underline = True
        f.color.rgb = RGBColor.from_string(r["hex"].upper())
        rPr = run._r.get_or_add_rPr()
        _add_alpha(rPr.find(qn("a:solidFill")).find(qn("a:srgbClr")), r["a"])
        name = font_name(r, args)
        f.name = name
        latin = rPr.find(qn("a:latin"))
        if latin is not None:
            cs_el = etree.Element(qn("a:cs")); cs_el.set("typeface", name)
            ea_el = etree.Element(qn("a:ea")); ea_el.set("typeface", name)
            latin.addnext(cs_el)
            latin.addnext(ea_el)
        if r.get("strike"):
            rPr.set("strike", "sngStrike")
        if r.get("ls"):
            rPr.set("spc", str(int(round(r["ls"] * 0.75 * 100))))
        if r.get("sup"):
            rPr.set("baseline", "30000" if r["sup"] > 0 else "-25000")
        if r.get("href") and not r["href"].startswith("javascript:"):
            try:
                run.hyperlink.address = r["href"]
            except Exception:
                pass
    return tb


# ---------------------------------------------------------------------------
# 체크박스 (슬라이드쇼에서 클릭하면 켜졌다 꺼졌다)
# ---------------------------------------------------------------------------
def _solid(hexstr, a=1.0):
    return {"type": "solid", "hex": hexstr, "a": a}


def _set_line(line_fmt, hexstr, a, width_px, round_cap=False):
    line_fmt.width = emu(width_px)
    line_fmt.color.rgb = RGBColor.from_string(hexstr.upper())
    ln = line_fmt._get_or_add_ln()
    _add_alpha(ln.find(qn("a:solidFill")).find(qn("a:srgbClr")), a)
    if round_cap:
        ln.set("cap", "rnd")
        etree.SubElement(ln, qn("a:round"))


def add_checkbox(slide, it):
    """편집 화면에서도 처음 상태가 보이도록: 아래 = 반대 상태, 위 = 처음 상태.
    클릭하면 위 도형이 사라졌다(=반대 상태가 보임) 다시 나타났다를 반복."""
    x, y, w, h = it["x"], it["y"], it["w"], it["h"]
    acc = it["accent"]
    geom = MSO_SHAPE.OVAL if it.get("radio") else MSO_SHAPE.ROUNDED_RECTANGLE
    adj = None if it.get("radio") else max(0, min(0.5, it["radius"] / (min(w, h) or 1)))
    bw = it["bw"]

    def empty_box():
        box = slide.shapes.add_shape(geom, emu(x + bw / 2), emu(y + bw / 2), emu(w - bw), emu(h - bw))
        strip_style(box)
        if adj is not None:
            box.adjustments[0] = adj
        apply_fill(box.fill, _solid("FFFFFF"))
        _set_line(box.line, acc["hex"], acc["a"], bw)
        box.name = "체크 안 됨"
        return box

    def checked_box():
        grp = slide.shapes.add_group_shape()
        on = grp.shapes.add_shape(geom, emu(x), emu(y), emu(w), emu(h))
        strip_style(on)
        if adj is not None:
            on.adjustments[0] = adj
        apply_fill(on.fill, _solid(acc["hex"], acc["a"]))
        on.line.fill.background()
        if it.get("radio"):
            dot = grp.shapes.add_shape(MSO_SHAPE.OVAL, emu(x + w * 0.3), emu(y + h * 0.3), emu(w * 0.4), emu(h * 0.4))
            strip_style(dot)
            apply_fill(dot.fill, _solid("FFFFFF"))
            dot.line.fill.background()
        else:
            pts = [(0.25, 0.53), (0.43, 0.71), (0.76, 0.31)]
            ff = grp.shapes.build_freeform(emu(x + w * pts[0][0]), emu(y + h * pts[0][1]), scale=1.0)
            ff.add_line_segments([(emu(x + w * px), emu(y + h * py)) for px, py in pts[1:]], close=False)
            mark = ff.convert_to_shape()
            strip_style(mark)
            mark.fill.background()
            _set_line(mark.line, "FFFFFF", 1, max(1.5, w * 0.13), round_cap=True)
        grp.name = "체크됨"
        return grp

    if it["checked"]:
        empty_box()
        top = checked_box()
    else:
        checked_box()
        top = empty_box()

    # 클릭 영역 (투명) — 맨 위에 있어야 클릭이 잡힘
    hb = it.get("hit") or it
    hit = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, emu(hb["x"]), emu(hb["y"]), emu(hb["w"]), emu(hb["h"]))
    strip_style(hit)
    apply_fill(hit.fill, _solid("FFFFFF", 0.0))
    hit.line.fill.background()
    hit.name = "체크 클릭 영역"
    return (hit.shape_id, top.shape_id)


def write_toggle_animations(slide, toggles):
    """같은 도형을 클릭할 때마다 '나타내기 ↔사라지기'가 번갈아 실행되는 트리거 애니메이션."""
    if not toggles:
        return
    counter = [1]

    def nid():
        counter[0] += 1
        return counter[0]

    def effect(kind, target, first):
        cls, val = ("entr", "visible") if kind == "in" else ("exit", "hidden")
        a, b, c, d = nid(), nid(), nid(), nid()
        delay = "0" if first else "indefinite"
        return (
            f'<p:par><p:cTn id="{a}" fill="hold"><p:stCondLst><p:cond delay="{delay}"/></p:stCondLst><p:childTnLst>'
            f'<p:par><p:cTn id="{b}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
            f'<p:par><p:cTn id="{c}" presetID="1" presetClass="{cls}" presetSubtype="0" fill="hold" nodeType="clickEffect">'
            f'<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
            f'<p:set><p:cBhvr><p:cTn id="{d}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
            f'<p:tgtEl><p:spTgt spid="{target}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>'
            f'</p:cBhvr><p:to><p:strVal val="{val}"/></p:to></p:set>'
            f'</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>'
        )

    seqs = []
    for hit_id, target in toggles:
        sid = nid()
        body = effect("out", target, True) + effect("in", target, False)
        trig = f'<p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{hit_id}"/></p:tgtEl></p:cond>'
        seqs.append(
            f'<p:seq concurrent="1" nextAc="seek">'
            f'<p:cTn id="{sid}" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq">'
            f'<p:stCondLst>{trig}</p:stCondLst>'
            f'<p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync>'
            f'<p:childTnLst>{body}</p:childTnLst></p:cTn>'
            f'<p:nextCondLst>{trig}</p:nextCondLst></p:seq>'
        )
    xml = (
        '<p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
        + "".join(seqs) +
        '</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>'
    )
    timing = etree.fromstring(xml)
    sld = slide._element
    old = sld.find(qn("p:timing"))
    if old is not None:
        sld.remove(old)
    anchor = sld.find(qn("p:clrMapOvr"))
    if anchor is None:
        anchor = sld.find(qn("p:cSld"))
    tr = sld.find(qn("p:transition"))
    (tr if tr is not None else anchor).addnext(timing)


# ---------------------------------------------------------------------------
# 차트 (PowerPoint 기본 차트로 → '데이터 편집' 가능)
# ---------------------------------------------------------------------------
DEFAULT_COLORS = ["36A2EB", "FF6384", "4BC0C0", "FF9F40", "9966FF", "FFCD56", "C9CBCF"]
LEGEND_POS = {"top": XL_LEGEND_POSITION.TOP, "bottom": XL_LEGEND_POSITION.BOTTOM,
              "left": XL_LEGEND_POSITION.LEFT, "right": XL_LEGEND_POSITION.RIGHT}


def _font(font_obj, name, size_px, color):
    if name:
        font_obj.name = name
    font_obj.size = Pt(round(size_px * 0.75, 2))
    if color:
        font_obj.color.rgb = RGBColor.from_string(color["hex"].upper())


def add_chart(slide, it, args):
    c = it["chart"]
    t = c["type"]
    dss = c["datasets"]
    kinds = {("line" if d["type"] in ("line",) else d["type"]) for d in dss}
    if len(kinds) > 1:
        return None  # 막대+선 섞인 차트는 그림으로
    horiz = c.get("indexAxis") == "y"
    stacked = c.get("stacked")
    is_xy = t in ("scatter", "bubble")
    if t == "bar":
        ct = (XL_CHART_TYPE.BAR_STACKED if stacked else XL_CHART_TYPE.BAR_CLUSTERED) if horiz else \
             (XL_CHART_TYPE.COLUMN_STACKED if stacked else XL_CHART_TYPE.COLUMN_CLUSTERED)
    elif t == "line":
        if all(d["fill"] for d in dss):
            ct = XL_CHART_TYPE.AREA_STACKED if stacked else XL_CHART_TYPE.AREA
        else:
            ct = XL_CHART_TYPE.LINE_MARKERS if any((d.get("pr") or 0) > 0 for d in dss) else XL_CHART_TYPE.LINE
    elif t == "pie":
        ct = XL_CHART_TYPE.PIE
    elif t == "doughnut":
        ct = XL_CHART_TYPE.DOUGHNUT
    elif t == "radar":
        ct = XL_CHART_TYPE.RADAR_MARKERS
    elif is_xy:
        ct = XL_CHART_TYPE.XY_SCATTER
    else:
        return None  # polarArea 등은 그림으로

    if horiz and t == "bar":
        # PPT 가로 막대는 아래에서부터 쌓이므로, 순서를 뒤집어 Chart.js처럼 첫 항목이 맨 위로
        c = dict(c, labels=list(reversed(c["labels"])))
        dss = [dict(d, values=list(reversed(d["values"])), pts=list(reversed(d.get("pts") or [])),
                    ptBorder=list(reversed(d.get("ptBorder") or []))) for d in dss]

    if is_xy:
        cd = XyChartData()
        for d in dss:
            s = cd.add_series(d["label"])
            for v in d["values"]:
                if isinstance(v, dict):
                    s.add_data_point(v["x"], v["y"])
    else:
        cd = CategoryChartData()
        n = max(len(c["labels"]), max(len(d["values"]) for d in dss))
        labels = (c["labels"] + [str(i + 1) for i in range(len(c["labels"]), n)])[:n]
        cd.categories = labels
        for d in dss:
            vals = [(v["y"] if isinstance(v, dict) else v) for v in d["values"]]
            vals = (vals + [None] * n)[:n]
            cd.add_series(d["label"], vals)

    gf = slide.shapes.add_chart(ct, emu(it["x"]), emu(it["y"]), emu(it["w"]), emu(it["h"]), cd)
    ch = gf.chart
    fname = args.font or c["font"].get("name") or args.default_font
    fs = c.get("fontSize") or 12
    _font(ch.font, fname, fs, c.get("textColor"))

    # 배경·테두리 없애기
    cs_el = ch._chartSpace
    sp = cs_el.find(qn("c:spPr"))
    if sp is None:
        sp = etree.SubElement(cs_el, qn("c:spPr"))
        cs_el.find(qn("c:chart")).addnext(sp)
    for ch_el in list(sp):
        sp.remove(ch_el)
    etree.SubElement(sp, qn("a:noFill"))
    etree.SubElement(etree.SubElement(sp, qn("a:ln")), qn("a:noFill"))

    # 제목·범례
    if c.get("title"):
        ch.has_title = True
        ch.chart_title.text_frame.text = c["title"]
        _font(ch.chart_title.text_frame.paragraphs[0].runs[0].font, fname, fs * 1.2, c.get("textColor"))
    else:
        ch.has_title = False
    ch.has_legend = bool(c.get("legend"))
    if ch.has_legend:
        ch.legend.position = LEGEND_POS.get(c.get("legendPos"), XL_LEGEND_POSITION.TOP)
        ch.legend.include_in_layout = False
        _font(ch.legend.font, fname, fs, c.get("textColor"))

    plot = ch.plots[0]
    pie_like = t in ("pie", "doughnut")
    if pie_like:
        plot.vary_by_categories = True
    for i, (series, d) in enumerate(zip(plot.series, dss)):
        base = d.get("fillc") or d.get("line") or {"hex": DEFAULT_COLORS[i % 7], "a": 1}
        line = d.get("line") or base
        if t == "bar" or pie_like:
            pts = d.get("pts") or []
            same = len({(p["hex"], round(p["a"], 2)) if p else None for p in pts}) <= 1
            if not pie_like:
                apply_fill(series.format.fill, _solid(base["hex"], base["a"]))
                series.format.line.fill.background()
            if pie_like or not same:
                for j, p in enumerate(pts):
                    p = p or {"hex": DEFAULT_COLORS[j % 7], "a": 1}
                    pt = series.points[j]
                    apply_fill(pt.format.fill, _solid(p["hex"], p["a"]))
                    if pie_like:
                        pb = (d.get("ptBorder") or [None] * len(pts))[j]
                        if pb and d.get("bw") != 0:
                            _set_line(pt.format.line, pb["hex"], pb["a"], max(0.5, d.get("bw") or 2))
                        else:
                            pt.format.line.fill.background()
        elif ct in (XL_CHART_TYPE.AREA, XL_CHART_TYPE.AREA_STACKED):
            apply_fill(series.format.fill, _solid(base["hex"], base["a"]))
            _set_line(series.format.line, line["hex"], line["a"], d.get("bw") or 3)
        else:  # 선·방사형·분산형
            _set_line(series.format.line, line["hex"], line["a"], d.get("bw") if d.get("bw") is not None else 3)
            if is_xy:
                series.format.line.fill.background()
            try:
                series.smooth = (d.get("tension") or 0) > 0
            except Exception:
                pass
            pr = d.get("pr")
            if pr is None:
                pr = 3
            mk = series.marker
            if pr > 0 or is_xy:
                mk.style = XL_MARKER_STYLE.CIRCLE
                mk.size = max(2, min(72, int(round(max(pr, 3) * 2 * 0.75))))
                pc = (d.get("pts") or [None])[0] or base
                apply_fill(mk.format.fill, _solid(pc["hex"], pc["a"]))
                _set_line(mk.format.line, line["hex"], line["a"], 1)
            else:
                mk.style = XL_MARKER_STYLE.NONE

    # 막대 간격 (Chart.js 기본: categoryPercentage 0.8, barPercentage 0.9)
    if t == "bar":
        n = 1 if stacked else len(dss)
        cp = dss[0].get("cp") or 0.8
        bp = dss[0].get("bp") or 0.9
        slot = cp / n
        bar = slot * bp
        gap = ((1 - cp) + slot * (1 - bp)) / bar * 100
        plot.gap_width = int(max(0, min(500, round(gap))))
        plot.overlap = 100 if stacked else int(max(-100, min(0, round(-(slot * (1 - bp)) / bar * 100))))

    if t == "doughnut":
        dn = ch._chartSpace.find(".//" + qn("c:doughnutChart"))
        hs = dn.find(qn("c:holeSize"))
        if hs is None:
            hs = etree.SubElement(dn, qn("c:holeSize"))
        cut = c.get("cutout") or "50%"
        try:
            val = float(cut.rstrip("%")) if cut.endswith("%") else float(cut) / max(1, min(it["w"], it["h"]) / 2) * 100
        except ValueError:
            val = 50
        hs.set("val", str(int(max(10, min(90, val)))))

    # 축
    if not pie_like:
        try:
            va, ca = ch.value_axis, ch.category_axis
        except Exception:
            va = ca = None
        tick = c.get("tickColor") or c.get("textColor")
        grid = c.get("gridColor") or {"hex": "E5E7EB", "a": 1}
        for ax in (va, ca):
            if ax is None:
                continue
            _font(ax.tick_labels.font, fname, fs, tick)
            ax.has_minor_gridlines = False
        if va is not None:
            va.has_major_gridlines = bool(c.get("gridOn", True))
            if va.has_major_gridlines:
                _set_line(va.major_gridlines.format.line, grid["hex"], grid["a"], 1)
            va.format.line.fill.background()
            if c.get("min") is not None:
                va.minimum_scale = c["min"]
            if c.get("max") is not None:
                va.maximum_scale = c["max"]
        if ca is not None:
            if not is_xy:
                ca.has_major_gridlines = False
            _set_line(ca.format.line, grid["hex"], grid["a"], 1)
    return gf


def load_image_bytes(src):
    if not src:
        return None
    try:
        if src.startswith("data:"):
            head, data = src.split(",", 1)
            raw = base64.b64decode(data) if ";base64" in head else urllib.parse.unquote_to_bytes(data)
        elif src.startswith("file:"):
            path = urllib.request.url2pathname(urllib.parse.urlparse(src).path)
            raw = Path(path).read_bytes()
        else:
            req = urllib.request.Request(src, headers={"User-Agent": "Mozilla/5.0 html2pptx"})
            raw = urllib.request.urlopen(req, timeout=20).read()
        im = Image.open(io.BytesIO(raw))
        im.load()
        fmt = (im.format or "").upper()
        if fmt in ("PNG", "JPEG", "GIF", "BMP"):
            return raw
        buf = io.BytesIO()
        im.convert("RGBA").save(buf, "PNG")
        return buf.getvalue()
    except Exception:
        return None


def add_picture(slide, data, x, y, w, h, fit=None, nw=0, nh=0, op=1.0):
    if fit in ("contain", "scale-down") and nw and nh:
        s = min(w / nw, h / nh)
        if fit == "scale-down":
            s = min(s, 1)
        nw2, nh2 = nw * s, nh * s
        x, y, w, h = x + (w - nw2) / 2, y + (h - nh2) / 2, nw2, nh2
    pic = slide.shapes.add_picture(io.BytesIO(data), emu(x), emu(y), emu(w), emu(h))
    if fit == "cover" and nw and nh and w and h:
        ri, rb = nw / nh, w / h
        if ri > rb:
            c = (1 - rb / ri) / 2
            pic.crop_left = pic.crop_right = c
        elif ri < rb:
            c = (1 - ri / rb) / 2
            pic.crop_top = pic.crop_bottom = c
    if op < 0.999:
        blip = pic._element.find(".//" + qn("a:blip"))
        if blip is not None:
            amf = etree.SubElement(blip, qn("a:alphaModFix"))
            amf.set("amt", str(int(op * 100000)))
    return pic


# ---------------------------------------------------------------------------
# 변환
# ---------------------------------------------------------------------------
def launch_browser(p):
    errors = []
    for kw in ({}, {"channel": "chrome"}, {"channel": "msedge"}):
        try:
            return p.chromium.launch(**kw)
        except Exception as e:  # noqa
            errors.append(str(e).splitlines()[0])
    print("브라우저를 열 수 없습니다. 아래 명령으로 설치해 주세요:")
    print("   python -m playwright install chromium")
    for e in errors:
        print("   -", e[:160])
    sys.exit(1)


def shoot(page, shot_id, mode, scale_note=None):
    css = (
        "html.h2p-iso, html.h2p-iso body { background: transparent !important; }"
        "html.h2p-iso * { visibility: hidden !important; }"
        f'html.h2p-iso [data-h2p-shot="{shot_id}"] {{ visibility: visible !important; }}'
    )
    if mode == "full":
        css += f'html.h2p-iso [data-h2p-shot="{shot_id}"] * {{ visibility: visible !important; }}'
    page.evaluate(
        """(css) => { let s = document.getElementById('h2p-iso');
           if (!s) { s = document.createElement('style'); s.id = 'h2p-iso'; document.head.appendChild(s); }
           s.textContent = css; document.documentElement.classList.add('h2p-iso'); }""",
        css,
    )
    try:
        return page.locator(f'[data-h2p-shot="{shot_id}"]').first.screenshot(omit_background=True, animations="disabled")
    finally:
        page.evaluate("() => document.documentElement.classList.remove('h2p-iso')")


def build_slides(prs, page, data, args, slide_px):
    sw, sh = slide_px
    for si, s in enumerate(data["slides"]):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        # 크기가 다른 슬라이드는 비율 맞춰 축소/확대
        k = min(sw / s["w"], sh / s["h"]) if s["w"] and s["h"] else 1

        def sc(it):
            it = dict(it)
            for key in ("x", "y", "w", "h"):
                if key in it:
                    it[key] = it[key] * k
            return it

        bg = s.get("bg")
        if bg:
            if bg.get("raster") and bg.get("shot"):
                png = shoot(page, bg["shot"], "self")
                slide.shapes.add_picture(io.BytesIO(png), 0, 0, prs.slide_width, prs.slide_height)
            elif bg.get("fill"):
                apply_fill(slide.background.fill, bg["fill"])

        items = sorted(s["items"], key=lambda i: (i["z"], i["order"]))
        toggles = []
        for it in items:
            it = sc(it)
            try:
                if it["type"] == "check":
                    if k != 1:
                        it["bw"] *= k
                        it["radius"] *= k
                        it["hit"] = {key: v * k for key, v in it["hit"].items()}
                    toggles.append(add_checkbox(slide, it))
                elif it["type"] == "chart":
                    if add_chart(slide, it, args) is None:
                        png = shoot(page, it["id"], "full")
                        add_picture(slide, png, it["x"], it["y"], it["w"], it["h"])
                elif it["type"] == "shape":
                    if k != 1:
                        if it.get("line"):
                            it["line"] = dict(it["line"], w=it["line"]["w"] * k)
                        it["radius"] = it.get("radius", 0) * k
                    add_shape(slide, it)
                elif it["type"] == "text":
                    if k != 1:
                        it["runs"] = [dict(r, size=r["size"] * k, ls=r.get("ls", 0) * k) if not r.get("br") else r for r in it["runs"]]
                        if it.get("lh"):
                            it["lh"] *= k
                    add_text(slide, it, args)
                elif it["type"] == "img":
                    raw = load_image_bytes(it.get("src"))
                    if raw is None:
                        raw = shoot(page, it["id"], "full")
                        add_picture(slide, raw, it["x"], it["y"], it["w"], it["h"])
                    else:
                        add_picture(slide, raw, it["x"], it["y"], it["w"], it["h"], it.get("fit"), it.get("nw"), it.get("nh"), it.get("op", 1))
                elif it["type"] == "shot":
                    png = shoot(page, it["id"], it["mode"])
                    add_picture(slide, png, it["x"], it["y"], it["w"], it["h"])
            except Exception as e:
                print(f"   ! 슬라이드 {si + 1}: 요소 하나를 건너뜀 ({it['type']}: {e})")
        write_toggle_animations(slide, toggles)
        if s.get("notes"):
            slide.notes_slide.notes_text_frame.text = s["notes"]


def build_images(prs, page, data, args, sel_used):
    loc = page.locator(sel_used) if sel_used else None
    for i in range(data["count"]):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        if loc is not None:
            png = loc.nth(i).screenshot(animations="disabled")
        else:
            png = page.screenshot(full_page=True, animations="disabled")
        slide.shapes.add_picture(io.BytesIO(png), 0, 0, prs.slide_width, prs.slide_height)
        n = data["slides"][i].get("notes")
        if n:
            slide.notes_slide.notes_text_frame.text = n


def convert(files, out_path, args, browser):
    prs = Presentation()
    slide_px = None
    total = 0
    for f in files:
        ctx = browser.new_context(viewport={"width": args.width, "height": args.height}, device_scale_factor=args.scale)
        page = ctx.new_page()
        page.goto(Path(f).resolve().as_uri(), wait_until="load", timeout=60000)
        try:
            page.wait_for_load_state("networkidle", timeout=8000)
        except Exception:
            pass
        page.add_style_tag(content=NO_ANIM_CSS)
        page.wait_for_timeout(args.wait)
        selectors = [args.selector] if args.selector else [".slide", "section"]
        data = page.evaluate(EXTRACT_JS, {
            "selectors": selectors, "notesSelector": args.notes, "generics": sorted(GENERIC_FONTS),
        })
        sel_used = None
        if not data["wholePage"]:
            for sel in selectors:
                if page.locator(sel).count():
                    sel_used = sel
                    break
        if slide_px is None:
            s0 = data["slides"][0]
            slide_px = (round(s0["w"]), round(s0["h"]))
            prs.slide_width = emu(slide_px[0])
            prs.slide_height = emu(slide_px[1])
        print(f" - {Path(f).name}: 슬라이드 {data['count']}장 ({slide_px[0]}×{slide_px[1]}px)")
        if args.mode == "image":
            build_images(prs, page, data, args, sel_used)
        else:
            build_slides(prs, page, data, args, slide_px)
        total += data["count"]
        ctx.close()
    prs.save(out_path)
    print(f"완료 → {out_path}  (총 {total}장)")


def natural_key(p):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", Path(p).name)]


def main():
    ap = argparse.ArgumentParser(description="HTML 슬라이드 → 편집 가능한 PPTX 변환기")
    ap.add_argument("inputs", nargs="+", help="HTML 파일 또는 HTML이 들어 있는 폴더")
    ap.add_argument("-o", "--output", help="저장할 .pptx 경로 (기본: 원본과 같은 이름)")
    ap.add_argument("--merge", action="store_true", help="여러 파일을 한 PPT로 합치기")
    ap.add_argument("--mode", choices=["edit", "image"], default="edit",
                    help="edit=도형·텍스트로 변환(기본), image=슬라이드를 통째로 그림으로")
    ap.add_argument("--selector", help='슬라이드 선택자 (기본: ".slide", 없으면 "section")')
    ap.add_argument("--notes", default="aside.notes, .notes", help="발표자 노트로 쓸 요소 선택자")
    ap.add_argument("--font", help="모든 글자를 이 글꼴로 강제 (예: \"맑은 고딕\")")
    ap.add_argument("--default-font", default="Malgun Gothic", help="글꼴을 못 찾을 때 쓸 고딕 글꼴")
    ap.add_argument("--serif-font", default="Batang", help="글꼴을 못 찾을 때 쓸 명조 글꼴")
    ap.add_argument("--width", type=int, default=1280, help="브라우저 창 너비(px)")
    ap.add_argument("--height", type=int, default=720, help="브라우저 창 높이(px)")
    ap.add_argument("--scale", type=float, default=2, help="그림으로 들어가는 부분의 해상도 배율")
    ap.add_argument("--wait", type=int, default=300, help="렌더링 후 기다릴 시간(ms)")
    args = ap.parse_args()

    groups = []  # (파일 목록, 출력 경로)
    loose = []
    for inp in args.inputs:
        p = Path(inp)
        if p.is_dir():
            files = sorted([str(x) for x in p.iterdir() if x.suffix.lower() in (".html", ".htm")], key=natural_key)
            if not files:
                print(f"! {p} 안에 HTML 파일이 없습니다")
                continue
            groups.append((files, str(p / (p.name + ".pptx"))))
        elif p.is_file():
            loose.append(str(p))
        else:
            print(f"! 파일을 찾을 수 없습니다: {inp}")
    if loose:
        if args.merge or args.output and len(loose) > 1 and not groups:
            out = args.output or str(Path(loose[0]).with_name(Path(loose[0]).stem + "_합본.pptx"))
            groups.append((loose, out))
        else:
            for f in loose:
                groups.append(([f], str(Path(f).with_suffix(".pptx"))))
    if not groups:
        sys.exit(1)
    if args.output and len(groups) == 1:
        groups[0] = (groups[0][0], args.output)

    with sync_playwright() as p:
        browser = launch_browser(p)
        try:
            for files, out in groups:
                convert(files, out, args, browser)
        finally:
            browser.close()


if __name__ == "__main__":
    main()
