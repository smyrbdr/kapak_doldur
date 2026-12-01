'use strict';

pdfjsLib.GlobalWorkerOptions.workerSrc = 'lib/pdf.worker.min.js';
const { PDFDocument, rgb } = PDFLib;

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const W14_NS = 'http://schemas.microsoft.com/office/word/2010/wordml';
const PKG_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const XML_NS = 'http://www.w3.org/XML/1998/namespace';

const st = {
  excel: null,      // {rows, qCount, sheet, fileName}
  cover: null,      // {type, bytes, fileName, layout}
  grid: null,       // {x0, y0, dx, dy, r, n}
  fonts: null,
  out: null,        // {blob, name, pdfBytes}
  page: 1,
};

const $ = id => document.getElementById(id);
// karşılaştırmada ı/i ayrımı yapılmaz (İngilizce "ID" gibi yazımlar için)
const norm = s => String(s ?? '').toLocaleLowerCase('tr').replace(/ı/g, 'i').replace(/\s+/g, ' ').trim();
const blank = v => v === null || v === undefined || String(v).trim() === '';

// kapak etiketleri (Türkçe / İngilizce)
const RX = {
  name: /ad\s*-?\s*soyad|name\s*-|name\s*surname|student.?s name/,
  surname: /^soyad|^surname/,
  course: /ders kodu|course id|course code/,
  max: /soru\s*puan|question\s*(score|point)/,
  score: /alinan\s*puan|received\s*(score|point)|points?\s*received/,
  omr: /numaran|kodlay|student number|encode/,
  sign: /imza|sign/,
  en: /name|surname|course|question|received|encode|student/,
};
const ABSENT = { tr: 'GİRMEDİ', en: 'ABSENT' };

// ---------- Excel ----------

function parseExcel(buf) {
  const wb = XLSX.read(buf, { type: 'array' });
  for (const sheet of wb.SheetNames) {
    const a = XLSX.utils.sheet_to_json(wb.Sheets[sheet], { header: 1, raw: true, defval: null });
    for (let h = 0; h < Math.min(a.length, 20); h++) {
      const hdr = (a[h] || []).map(norm);
      const iNo = hdr.findIndex(x => x.includes('numara') || x === 'no' || x === 'öğrenci no');
      if (iNo < 0) continue;
      const qs = [];
      hdr.forEach((x, i) => {
        const m = x.match(/^(soru|s)\s*\.?\s*(\d+)$/);
        if (m) qs.push({ i, n: +m[2] });
      });
      if (!qs.length) continue;
      qs.sort((p, q) => p.n - q.n);
      const iAd = hdr.findIndex(x => x === 'ad' || x === 'adi' || x === 'isim');
      const iSoyad = hdr.findIndex(x => x.startsWith('soyad'));
      const iAdSoyad = hdr.findIndex(x => /ad.*soyad/.test(x));
      const iTot = hdr.findIndex(x => /^(total|toplam)/.test(x));

      const rows = [];
      for (let r = h + 1; r < a.length; r++) {
        const row = a[r] || [];
        if (blank(row[iNo])) continue;
        let name;
        if (iAd >= 0 || iSoyad >= 0) {
          name = [row[iAd], row[iSoyad]].filter(v => !blank(v)).map(v => String(v).trim()).join(' ');
        } else if (iAdSoyad >= 0) {
          name = String(row[iAdSoyad] ?? '').trim();
        } else name = '';
        const sc = qs.map(q => (blank(row[q.i]) ? null : Number(row[q.i])));
        const total = iTot >= 0 && !blank(row[iTot]) ? Number(row[iTot]) : null;
        let no = row[iNo];
        no = typeof no === 'number' ? String(Math.round(no)) : String(no).trim();
        rows.push({ no, name, sc, total, absent: sc.every(v => v === null) });
      }
      return { sheet, rows, qCount: qs.length };
    }
  }
  throw new Error('Excel\'de "Öğrenci Numarası" ve "Soru 1, Soru 2, …" başlıkları bulunamadı.');
}

// ---------- Baloncuk ızgarası bulma ----------
// Pembe/mor çizgileri maskeler, uzun düz çizgileri (tablo kenarları) atar,
// kalan dairelerin sütun ve satır izdüşümlerinden merkezleri çıkarır.
function detectGrid(img, rect) {
  const { data, width: W } = img;
  const x0 = Math.max(0, Math.floor(rect.x0)), y0 = Math.max(0, Math.floor(rect.y0));
  const x1 = Math.min(img.width, Math.ceil(rect.x1)), y1 = Math.min(img.height, Math.ceil(rect.y1));
  const w = x1 - x0, h = y1 - y0;
  if (w < 20 || h < 20) return null;

  const m = new Uint8Array(w * h);
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      const k = ((y0 + y) * W + (x0 + x)) * 4;
      const r = data[k], g = data[k + 1], b = data[k + 2];
      if (r > 150 && r - g > 60 && b - g > 20) m[y * w + x] = 1;
    }
  }

  // kaba sınırlar
  const colC = new Int32Array(w), rowC = new Int32Array(h);
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) if (m[y * w + x]) { colC[x]++; rowC[y]++; }
  const first = (arr, t) => arr.findIndex(v => v >= t);
  const last = (arr, t) => { for (let i = arr.length - 1; i >= 0; i--) if (arr[i] >= t) return i; return -1; };
  const bx0 = first(colC, 3), bx1 = last(colC, 3), by0 = first(rowC, 3), by1 = last(rowC, 3);
  if (bx0 < 0 || by0 < 0) return null;
  const bw = bx1 - bx0 + 1, bh = by1 - by0 + 1;

  // uzun çizgileri temizle
  const kill = new Uint8Array(w * h);
  const hLines = new Set();
  const pad = Math.max(1, Math.round(Math.min(bw, bh) / 250));
  const Lv = bh * 0.3, Lh = bw * 0.3;
  for (let x = bx0; x <= bx1; x++) {
    let s = -1;
    for (let y = by0; y <= by1 + 1; y++) {
      const on = y <= by1 && m[y * w + x];
      if (on && s < 0) s = y;
      if (!on && s >= 0) {
        if (y - s > Lv) for (let yy = s; yy < y; yy++) for (let d = -pad; d <= pad; d++) {
          const xx = x + d; if (xx >= 0 && xx < w) kill[yy * w + xx] = 1;
        }
        s = -1;
      }
    }
  }
  for (let y = by0; y <= by1; y++) {
    let s = -1;
    for (let x = bx0; x <= bx1 + 1; x++) {
      const on = x <= bx1 && m[y * w + x];
      if (on && s < 0) s = x;
      if (!on && s >= 0) {
        if (x - s > Lh) hLines.add(y);
        if (x - s > Lh) for (let xx = s; xx < x; xx++) for (let d = -pad; d <= pad; d++) {
          const yy = y + d; if (yy >= 0 && yy < h) kill[yy * w + xx] = 1;
        }
        s = -1;
      }
    }
  }

  const pc = new Float64Array(w), pr = new Float64Array(h);
  for (let y = by0; y <= by1; y++) for (let x = bx0; x <= bx1; x++) {
    const i = y * w + x;
    if (m[i] && !kill[i]) { pc[x]++; pr[y]++; }
  }

  const runs = (p, lo, hi) => {
    let mx = 0;
    for (let i = lo; i <= hi; i++) mx = Math.max(mx, p[i]);
    const t = mx * 0.08;
    let out = [], s = -1;
    for (let i = lo; i <= hi + 1; i++) {
      const on = i <= hi && p[i] > t;
      if (on && s < 0) s = i;
      if (!on && s >= 0) { out.push([s, i - 1]); s = -1; }
    }
    // yakın parçaları birleştir
    const merged = [];
    for (const r of out) {
      const prev = merged[merged.length - 1];
      if (prev && r[0] - prev[1] <= 2) prev[1] = r[1]; else merged.push(r.slice());
    }
    const lens = merged.map(r => r[1] - r[0] + 1).sort((a, b) => a - b);
    const med = lens[Math.floor(lens.length / 2)] || 0;
    return merged.filter(r => r[1] - r[0] + 1 > med * 0.6);
  };

  const cr = runs(pc, bx0, bx1);
  let rr = runs(pr, by0, by1);
  if (rr.length > 10) rr = rr.slice(rr.length - 10);
  if (cr.length < 2 || rr.length !== 10) return null;

  const cx = cr.map(r => x0 + (r[0] + r[1]) / 2);
  const cy = rr.map(r => y0 + (r[0] + r[1]) / 2);
  const fit = arr => {
    const n = arr.length, mi = (n - 1) / 2, ma = arr.reduce((s, v) => s + v, 0) / n;
    let num = 0, den = 0;
    arr.forEach((v, i) => { num += (i - mi) * (v - ma); den += (i - mi) ** 2; });
    const d = num / den;
    return { a: ma - d * mi, d };
  };
  const fc = fit(cx), fr = fit(cy);
  const diam = cr.reduce((s, r) => s + r[1] - r[0] + 1, 0) / cr.length;
  // numaranın elle yazıldığı kutu satırı: ızgaranın üstü ile ilk baloncuk satırının üstündeki çizgi arası
  const rowTop = rr[0][0];
  const above = [...hLines].filter(y => y < rowTop - 1);
  const boxBot = above.length ? Math.max(...above) - pad : rowTop - 2;
  // kutunun üstü: çizginin üstünden yukarı, koyu çerçeveye ya da bölgenin başına kadar
  const dark = (X, Y) => { const k = (Y * W + X) * 4; return data[k] < 100 && data[k + 1] < 100 && data[k + 2] < 100; };
  const tops = cx.map(X => {
    const xa = Math.round(X);
    let y = boxBot;
    while (y > 0 && boxBot - y < (rr[1][0] - rr[0][0]) * 1.6 && !dark(xa, y0 + y - 1)) y--;
    return y;
  }).sort((a, b) => a - b);
  const boxTop = tops[Math.floor(tops.length / 2)];
  const boxH = Math.max(0, boxBot - boxTop);
  return { x0: fc.a, y0: fr.a, dx: fc.d, dy: fr.d, r: diam / 2, n: cx.length, by: fr.a - (y0 + (boxTop + boxBot) / 2), bh: boxH };
}

// ---------- PDF kapak ----------

async function analyzePdf(bytes) {
  const doc = await pdfjsLib.getDocument({ data: bytes.slice() }).promise;
  const page = await doc.getPage(1);
  const vp1 = page.getViewport({ scale: 1 });
  const tc = await page.getTextContent();
  const items = tc.items
    .filter(it => it.str && it.str.trim())
    .map(it => ({ s: it.str, n: norm(it.str), x: it.transform[4], y: it.transform[5], w: it.width, h: Math.abs(it.transform[3]) || it.height || 8 }));
  const find = re => items.find(it => re.test(it.n));
  const sameLine = (a, b) => Math.abs(a.y - b.y) < 3;

  const lblName = find(RX.name);
  const lblScore = find(RX.score);
  const lblMax = find(RX.max);
  if (!lblName || !lblScore || !lblMax) {
    throw new Error('Kapakta ad-soyad, soru puanı ve alınan puan etiketleri bulunamadı (Öğrenci Ad-Soyad / Student\'s Name-Surname, Soru Puanı / Question Score, Alınan Puan / Received Score). PDF taranmış (resim) olabilir; Word\'den "PDF olarak kaydet" ile alınmış bir kapak yükleyin.');
  }
  const lang = RX.en.test(lblName.n + ' ' + lblScore.n) ? 'en' : 'tr';
  // etiket iki satıra bölünmüşse ismi iki satırın ortasına yaz
  const lblSur = items.find(it => it !== lblName && RX.surname.test(it.n) && Math.abs(it.x - lblName.x) < 6 && lblName.y - it.y > 0 && lblName.y - it.y < 20);
  const nameY = lblSur ? (lblName.y + lblSur.y) / 2 : lblName.y;

  const lblCourse = find(RX.course);
  let nameX = lblName.x + lblName.w + 15;
  if (lblCourse) {
    const v = items.filter(it => sameLine(it, lblCourse) && it.x > lblCourse.x + lblCourse.w + 2).sort((a, b) => a.x - b.x)[0];
    if (v) nameX = v.x;
  }
  const lblOmr = items.filter(it => RX.omr.test(it.n));
  const omrLeft = lblOmr.length ? Math.min(...lblOmr.map(i => i.x)) : vp1.width * 0.5;
  const nameMaxW = Math.max(60, omrLeft - nameX - 12);

  const cells = items
    .filter(it => sameLine(it, lblMax) && it.x > lblMax.x + lblMax.w && /^\d+([.,]\d+)?$/.test(it.s.trim()))
    .sort((a, b) => a.x - b.x)
    .map(it => ({ cx: it.x + it.w / 2, v: Number(it.s.trim().replace(',', '.')) }));
  if (cells.length < 2) throw new Error('Kapaktaki "Soru Puanı" satırında soru puanları okunamadı.');
  const gaps = cells.slice(1).map((c, i) => c.cx - cells[i].cx);
  const colW = Math.min(...gaps);

  // ızgarayı bulmak için sayfayı yüksek çözünürlükte çiz
  const scale = 4;
  const vp = page.getViewport({ scale });
  const cv = document.createElement('canvas');
  cv.width = Math.ceil(vp.width); cv.height = Math.ceil(vp.height);
  const ctx = cv.getContext('2d', { willReadFrequently: true });
  ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, cv.width, cv.height);
  await page.render({ canvasContext: ctx, viewport: vp }).promise;
  const img = ctx.getImageData(0, 0, cv.width, cv.height);

  // tablo çizgisini yatay tarayarak bul (pt cinsinden x döner)
  const scanBorder = (xPt, yPt, dir, maxPt) => {
    const [sx, sy] = vp.convertToViewportPoint(xPt, yPt);
    const py = Math.round(sy), d = Math.round(1.5 * scale);
    const dark = (x, y) => {
      if (x < 0 || y < 0 || x >= img.width || y >= img.height) return false;
      const k = (y * img.width + x) * 4;
      return img.data[k] < 110 && img.data[k + 1] < 110 && img.data[k + 2] < 110;
    };
    for (let i = 0; i < maxPt * scale; i++) {
      const x = Math.round(sx + dir * i);
      if (dark(x, py) && dark(x, py - d) && dark(x, py + d)) return xPt + (dir * i) / scale;
    }
    return null;
  };

  const nameRight = scanBorder(nameX + 2, nameY + 3, 1, 300);
  const nameMaxW2 = nameRight ? nameRight - nameX - 4 : nameMaxW;

  for (const c of cells) {
    const l = scanBorder(c.cx, lblScore.y + 3, -1, colW);
    const r = scanBorder(c.cx, lblScore.y + 3, 1, colW * 1.5);
    if (l !== null && r !== null) { c.cx = (l + r) / 2; c.w = r - l; }
  }

  const lblSign = items.find(it => RX.sign.test(it.n) && it.x < omrLeft && it.y < lblName.y);
  const topY = lblOmr.length ? Math.min(...lblOmr.map(i => i.y)) - 1 : vp1.height;
  const botY = lblSign ? lblSign.y + lblSign.h + 1 : lblScore.y + 20;
  const [ax, ay] = vp.convertToViewportPoint(omrLeft - 40, topY);
  const [bx, by] = vp.convertToViewportPoint(vp1.width, botY);
  let g = detectGrid(img, { x0: Math.min(ax, bx), y0: Math.min(ay, by), x1: Math.max(ax, bx), y1: Math.max(ay, by) });
  if (!g) g = detectGrid(img, { x0: 0, y0: 0, x1: cv.width, y1: cv.height });

  let grid = null;
  if (g) {
    const [px0, py0] = vp.convertToPdfPoint(g.x0, g.y0);
    grid = { x0: px0, y0: py0, dx: g.dx / scale, dy: g.dy / scale, r: g.r / scale, n: g.n, by: g.by / scale, bh: g.bh / scale };
  }
  await doc.destroy();

  return {
    lang,
    width: vp1.width, height: vp1.height,
    name: { x: nameX, y: nameY, maxW: Math.min(nameMaxW, nameMaxW2) },
    scoreY: lblScore.y,
    cells, colW,
    maxPts: cells.map(c => c.v),
    grid,
  };
}

async function loadFonts() {
  if (st.fonts) return st.fonts;
  const get = u => fetch(u).then(r => { if (!r.ok) throw new Error('Yazı tipi yüklenemedi: ' + u); return r.arrayBuffer(); });
  const [reg, bold] = await Promise.all([get('fonts/LiberationSansNarrow-Regular.ttf'), get('fonts/LiberationSansNarrow-Bold.ttf')]);
  st.fonts = { reg, bold };
  try {
    const ff = new FontFace('KDNarrowBold', bold);
    await ff.load(); document.fonts.add(ff);
  } catch (e) { /* canvas için yedek yazı tipi kullanılır */ }
  return st.fonts;
}

function fitSize(font, text, maxW, start, min) {
  let s = start;
  while (s > min && font.widthOfTextAtSize(text, s) > maxW) s -= 0.25;
  return s;
}

async function buildPdf(students) {
  const L = st.cover.layout, G = st.grid;
  const fonts = await loadFonts();
  const src = await PDFDocument.load(st.cover.bytes, { ignoreEncryption: true });
  const out = await PDFDocument.create();
  out.registerFontkit(fontkit);
  const fReg = await out.embedFont(fonts.reg, { subset: true });
  const fBold = await out.embedFont(fonts.bold, { subset: true });
  const [tpl] = await out.embedPdf(src, [0]);
  const black = rgb(0, 0, 0), ink = rgb(0.06, 0.06, 0.06);
  const nQ = st.excel.qCount;
  const absentTxt = $('absentText').value.trim() || 'GİRMEDİ';

  for (const s of students) {
    const p = out.addPage([L.width, L.height]);
    p.drawPage(tpl, { x: 0, y: 0, width: L.width, height: L.height });

    // ad soyad
    let size = fitSize(fReg, s.name, L.name.maxW, 9, 7.5);
    if (fReg.widthOfTextAtSize(s.name, size) <= L.name.maxW) {
      p.drawText(s.name, { x: L.name.x, y: L.name.y, size, font: fReg, color: black });
    } else {
      const words = s.name.split(' ');
      let l1 = '', i = 0;
      while (i < words.length && fReg.widthOfTextAtSize((l1 + ' ' + words[i]).trim(), size) <= L.name.maxW) l1 = (l1 + ' ' + words[i++]).trim();
      const l2 = words.slice(i).join(' ');
      p.drawText(l1, { x: L.name.x, y: L.name.y + size * 0.6, size, font: fReg, color: black });
      p.drawText(l2, { x: L.name.x, y: L.name.y - size * 0.6, size: fitSize(fReg, l2, L.name.maxW, size, 5), font: fReg, color: black });
    }

    // puanlar
    const center = (txt, cx, sz) => {
      const w = fBold.widthOfTextAtSize(txt, sz);
      p.drawText(txt, { x: cx - w / 2, y: L.scoreY, size: sz, font: fBold, color: black });
    };
    const totCell = L.cells[L.cells.length - 1];
    if (s.absent) {
      center(absentTxt, totCell.cx, fitSize(fBold, absentTxt, (totCell.w || L.colW) * 0.88, 8, 4));
    } else {
      for (let q = 0; q < Math.min(nQ, L.cells.length - 1); q++) {
        if (s.sc[q] !== null) center(fmt(s.sc[q]), L.cells[q].cx, 10);
      }
      center(fmt(s.sum), totCell.cx, 10);
    }

    // öğrenci numarası
    if (G) {
      const no = s.no.padStart(G.n, '0');
      const B = boxOf(G);
      for (let i = 0; i < Math.min(no.length, G.n); i++) {
        const x = G.x0 + G.dx * i;
        const dg = +no[i];
        if (B.size > 0) {
          const w = fBold.widthOfTextAtSize(no[i], B.size);
          p.drawText(no[i], { x: x - w / 2, y: G.y0 + B.off - B.size * 0.35, size: B.size, font: fBold, color: black });
        }
        p.drawCircle({ x, y: G.y0 - Math.abs(G.dy) * dg, size: G.r * 0.85, color: ink });
      }
    }
  }
  return out.save();
}

// yazma kutusunun konumu ve rakam boyutu; kutu çok dar kırpılmışsa rakam yazılmaz
function boxOf(G) {
  const dy = Math.abs(G.dy);
  const off = isFinite(G.by) ? G.by : dy * 1.04;
  const bh = isFinite(G.bh) ? G.bh : dy;
  const size = bh < dy * 0.35 ? 0 : Math.min(dy * 0.62, bh * 0.8);
  return { off, size };
}

const fmt = v => (Number.isInteger(v) ? String(v) : String(Math.round(v * 100) / 100).replace('.', ','));

// ---------- Word kapak ----------

const wEls = (el, name) => [...el.getElementsByTagNameNS(W_NS, name)];
const wText = el => wEls(el, 't').map(t => t.textContent).join('');
const kids = el => [...el.childNodes].filter(n => n.nodeType === 1);
const wAttr = (el, a) => el.getAttributeNS(W_NS, a) ?? el.getAttribute('w:' + a);

const ORDER = {
  pPr: ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr', 'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap', 'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd', 'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange'],
  rPr: ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath'],
  tcPr: ['cnfStyle', 'tcW', 'gridSpan', 'hMerge', 'vMerge', 'tcBorders', 'shd', 'noWrap', 'tcMar', 'textDirection', 'tcFitText', 'vAlign', 'hideMark'],
};

function setChild(parent, name, attrs) {
  const doc = parent.ownerDocument;
  kids(parent).filter(n => n.localName === name).forEach(n => parent.removeChild(n));
  const el = doc.createElementNS(W_NS, 'w:' + name);
  for (const [k, v] of Object.entries(attrs || {})) el.setAttributeNS(W_NS, 'w:' + k, v);
  const order = ORDER[parent.localName] || [];
  const pos = order.indexOf(name);
  const after = kids(parent).find(n => order.indexOf(n.localName) > pos);
  parent.insertBefore(el, after || null);
  return el;
}

function ensure(parent, name, atStart) {
  let el = kids(parent).find(n => n.localName === name);
  if (!el) {
    el = parent.ownerDocument.createElementNS(W_NS, 'w:' + name);
    parent.insertBefore(el, atStart ? parent.firstChild : null);
  }
  return el;
}

function setCell(tc, text, o) {
  const doc = tc.ownerDocument;
  const ps = kids(tc).filter(n => n.localName === 'p');
  const p = ps[0];
  ps.slice(1).forEach(x => tc.removeChild(x));
  kids(p).forEach(n => { if (n.localName !== 'pPr') p.removeChild(n); });
  const pPr = ensure(p, 'pPr', true);
  setChild(pPr, 'jc', { val: o.align });
  if (o.vCenter) setChild(ensure(tc, 'tcPr', true), 'vAlign', { val: 'center' });
  const r = doc.createElementNS(W_NS, 'w:r');
  const rPr = o.rPr ? o.rPr.cloneNode(true) : doc.createElementNS(W_NS, 'w:rPr');
  if (!o.rPr) setChild(rPr, 'rFonts', { ascii: 'Arial Narrow', hAnsi: 'Arial Narrow', cs: 'Arial Narrow' });
  if (o.bold) setChild(rPr, 'b', {}); else setChild(rPr, 'b', { val: '0' });
  setChild(rPr, 'sz', { val: String(o.sz) });
  setChild(rPr, 'szCs', { val: String(o.sz) });
  r.appendChild(rPr);
  const t = doc.createElementNS(W_NS, 'w:t');
  t.setAttributeNS(XML_NS, 'xml:space', 'preserve');
  t.textContent = text;
  r.appendChild(t);
  p.appendChild(r);
}

const firstRPr = tc => { const r = tc && wEls(tc, 'r')[0]; const p = r && kids(r).find(n => n.localName === 'rPr'); return p || null; };
const nextTc = tc => { let n = tc.nextSibling; while (n && !(n.nodeType === 1 && n.localName === 'tc')) n = n.nextSibling; return n; };

async function analyzeDocx(bytes) {
  const zip = await JSZip.loadAsync(bytes);
  const xml = await zip.file('word/document.xml').async('string');
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  const body = doc.getElementsByTagNameNS(W_NS, 'body')[0];
  const all = kids(body);
  const bodySect = all.find(n => n.localName === 'sectPr');

  const isBreak = n => n.localName === 'p' && (wEls(n, 'br').some(b => wAttr(b, 'type') === 'page') || wEls(n, 'sectPr').length > 0);
  const cut = all.findIndex(isBreak);
  let page1 = (cut < 0 ? all : all.slice(0, cut)).filter(n => n.localName !== 'sectPr');
  const breakP = cut >= 0 ? all[cut] : null;
  const page1Sect = breakP ? wEls(breakP, 'sectPr')[0] || null : null;

  const tcs = page1.flatMap(n => (n.localName === 'tbl' ? wEls(n, 'tc') : []));
  let lblName = tcs.find(tc => RX.name.test(norm(wText(tc))));
  const lblCourse = tcs.find(tc => RX.course.test(norm(wText(tc))));
  const trs = page1.flatMap(n => (n.localName === 'tbl' ? wEls(n, 'tr') : []));
  const firstCellText = tr => norm(wText(kids(tr).find(n => n.localName === 'tc') || tr));
  let trScore = trs.find(tr => RX.score.test(firstCellText(tr)));
  let trMax = trs.find(tr => RX.max.test(firstCellText(tr)));
  const lang = RX.en.test(norm(wText(lblName || doc.documentElement)).slice(0, 200)) ? 'en' : 'tr';
  // etiket tanınmazsa şablondaki konuma göre: ilk tablonun ilk satırı ad-soyad, son tablonun son iki satırı puanlar
  const tbls = page1.filter(n => n.localName === 'tbl');
  if (!lblName && tbls.length) {
    const tr0 = kids(tbls[0]).find(n => n.localName === 'tr');
    lblName = tr0 && kids(tr0).find(n => n.localName === 'tc');
  }
  if ((!trScore || !trMax) && tbls.length) {
    const rows = kids(tbls[tbls.length - 1]).filter(n => n.localName === 'tr');
    if (rows.length >= 2) { trMax = trMax || rows[rows.length - 2]; trScore = trScore || rows[rows.length - 1]; }
  }
  if (!lblName || !trScore || !trMax) throw new Error('Kapakta ad-soyad, soru puanı ve alınan puan hücreleri bulunamadı.');
  const nameTc = nextTc(lblName);
  const scoreTcs = kids(trScore).filter(n => n.localName === 'tc').slice(1);
  const maxTcs = kids(trMax).filter(n => n.localName === 'tc').slice(1);
  const maxPts = maxTcs.map(tc => Number(wText(tc).trim().replace(',', '.')));

  // numara ızgarası resmi
  const omrTc = tcs.find(tc => RX.omr.test(norm(wText(tc))));
  let blips = omrTc ? [...omrTc.getElementsByTagNameNS(A_NS, 'blip')] : [];
  if (!blips.length) blips = page1.flatMap(n => [...n.getElementsByTagNameNS(A_NS, 'blip')]);
  if (!blips.length) throw new Error('Kapakta öğrenci numarası ızgarası (resim) bulunamadı.');
  const rid = blips[0].getAttributeNS(R_NS, 'embed') || blips[0].getAttribute('r:embed');

  const relsXml = await zip.file('word/_rels/document.xml.rels').async('string');
  const rels = new DOMParser().parseFromString(relsXml, 'application/xml');
  const rel = [...rels.getElementsByTagNameNS(PKG_NS, 'Relationship')].find(r => r.getAttribute('Id') === rid);
  const imgPath = 'word/' + rel.getAttribute('Target').replace(/^\/?word\//, '').replace(/^\.\//, '');
  const imgBlob = new Blob([await zip.file(imgPath).async('uint8array')]);
  const bmp = await createImageBitmap(imgBlob);
  const sc = Math.max(1, Math.ceil(1400 / bmp.width));
  const cv = document.createElement('canvas');
  cv.width = bmp.width * sc; cv.height = bmp.height * sc;
  const ctx = cv.getContext('2d', { willReadFrequently: true });
  ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, cv.width, cv.height);
  ctx.imageSmoothingQuality = 'high';
  ctx.drawImage(bmp, 0, 0, cv.width, cv.height);
  const g = detectGrid(ctx.getImageData(0, 0, cv.width, cv.height), { x0: 0, y0: 0, x1: cv.width, y1: cv.height });

  return {
    lang, zip, doc, body, bodySect, page1, breakP, page1Sect, rels, rid,
    nameTc, nameRPr: firstRPr(lblCourse && nextTc(lblCourse)),
    scoreTcs, maxTcs, maxPts, imgCanvas: cv,
    grid: g,
  };
}

async function omrImage(L, no) {
  const G = st.grid;
  const src = L.imgCanvas;
  const cv = document.createElement('canvas');
  cv.width = src.width; cv.height = src.height;
  const ctx = cv.getContext('2d');
  ctx.drawImage(src, 0, 0);
  if (G) {
    const n = no.padStart(G.n, '0');
    const B = boxOf(G);
    ctx.font = `bold ${B.size}px KDNarrowBold, "Arial Narrow", Arial, sans-serif`;
    ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
    for (let i = 0; i < Math.min(n.length, G.n); i++) {
      const x = G.x0 + G.dx * i;
      ctx.fillStyle = '#000';
      if (B.size > 0) ctx.fillText(n[i], x, G.y0 - B.off);
      ctx.fillStyle = '#101010';
      ctx.beginPath();
      ctx.arc(x, G.y0 + Math.abs(G.dy) * +n[i], G.r * 0.85, 0, Math.PI * 2);
      ctx.fill();
    }
  }
  return new Promise(res => cv.toBlob(b => res(b), 'image/png'));
}

async function buildDocx(students) {
  await loadFonts();
  const L = st.cover.layout;
  // her seferinde temiz bir kopya ile çalış
  const fresh = await analyzeDocx(st.cover.bytes);
  Object.assign(L, { ...fresh, imgCanvas: L.imgCanvas });
  const { zip, doc, body, bodySect, page1, breakP, page1Sect, rels, rid } = L;
  const nQ = st.excel.qCount;
  const absentTxt = $('absentText').value.trim() || 'GİRMEDİ';
  const scoreRPr = L.maxTcs.map(firstRPr);

  kids(body).forEach(n => { if (n !== bodySect) body.removeChild(n); });

  const relRoot = rels.documentElement;
  let docPrId = 5000;
  for (let k = 0; k < students.length; k++) {
    const s = students[k];
    setCell(L.nameTc, s.name, { align: 'left', sz: 18, rPr: L.nameRPr, vCenter: true });
    L.scoreTcs.forEach((tc, i) => {
      let txt = '';
      const isTot = i === L.scoreTcs.length - 1;
      if (s.absent) txt = isTot ? absentTxt : '';
      else if (isTot) txt = fmt(s.sum);
      else if (i < nQ && s.sc[i] !== null) txt = fmt(s.sc[i]);
      setCell(tc, txt, { align: 'center', sz: s.absent ? 16 : 20, bold: true, rPr: scoreRPr[i] });
    });

    const newRid = 'rIdKD' + (k + 1);
    const media = `media/kd_omr_${k + 1}.png`;
    zip.file('word/' + media, await omrImage(L, s.no));
    const rel = rels.createElementNS(PKG_NS, 'Relationship');
    rel.setAttribute('Id', newRid);
    rel.setAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image');
    rel.setAttribute('Target', media);
    relRoot.appendChild(rel);

    for (const n of page1) {
      const c = n.cloneNode(true);
      [...c.getElementsByTagNameNS(A_NS, 'blip')].forEach(b => {
        const e = b.getAttributeNS(R_NS, 'embed') || b.getAttribute('r:embed');
        if (e === rid) b.setAttributeNS(R_NS, 'r:embed', newRid);
      });
      [c, ...c.getElementsByTagName('*')].forEach(el => {
        el.removeAttributeNS(W14_NS, 'paraId');
        el.removeAttributeNS(W14_NS, 'textId');
      });
      [...c.getElementsByTagNameNS(WP_NS, 'docPr')].forEach(d => d.setAttribute('id', String(docPrId++)));
      body.insertBefore(c, bodySect);
    }
    if (k < students.length - 1) {
      const p = doc.createElementNS(W_NS, 'w:p');
      const bpPr = breakP && kids(breakP).find(n => n.localName === 'pPr');
      if (bpPr) {
        const cp = bpPr.cloneNode(true);
        kids(cp).filter(n => n.localName === 'sectPr').forEach(n => cp.removeChild(n));
        p.appendChild(cp);
      }
      const r = doc.createElementNS(W_NS, 'w:r');
      const br = doc.createElementNS(W_NS, 'w:br');
      br.setAttributeNS(W_NS, 'w:type', 'page');
      r.appendChild(br); p.appendChild(r);
      body.insertBefore(p, bodySect);
    }
  }

  // tüm sayfalarda ilk sayfanın üst/alt bilgisi kullanılsın
  let sect = bodySect;
  if (page1Sect) {
    sect = page1Sect.cloneNode(true);
    body.replaceChild(sect, bodySect);
  }
  const titlePg = kids(sect).find(n => n.localName === 'titlePg');
  const useFirst = titlePg && wAttr(titlePg, 'val') !== '0' && wAttr(titlePg, 'val') !== 'false';
  for (const kind of ['headerReference', 'footerReference']) {
    const refs = kids(sect).filter(n => n.localName === kind);
    const keep = refs.find(r => wAttr(r, 'type') === (useFirst ? 'first' : 'default')) || refs.find(r => wAttr(r, 'type') === 'default');
    refs.forEach(r => { if (r !== keep) sect.removeChild(r); });
    if (keep) keep.setAttributeNS(W_NS, 'w:type', 'default');
  }
  if (titlePg) sect.removeChild(titlePg);

  const settingsF = zip.file('word/settings.xml');
  if (settingsF) {
    const s = await settingsF.async('string');
    zip.file('word/settings.xml', s.replace(/<w:evenAndOddHeaders[^>]*\/>/g, ''));
  }
  const ctF = zip.file('[Content_Types].xml');
  let ct = await ctF.async('string');
  if (!/Extension="png"/i.test(ct)) ct = ct.replace(/<Types([^>]*)>/, '<Types$1><Default Extension="png" ContentType="image/png"/>');
  zip.file('[Content_Types].xml', ct);

  const ser = x => {
    const s = new XMLSerializer().serializeToString(x);
    return s.startsWith('<?xml') ? s : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + s;
  };
  zip.file('word/document.xml', ser(doc));
  zip.file('word/_rels/document.xml.rels', ser(rels));
  return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', compression: 'DEFLATE' });
}

// ---------- arayüz ----------

function students() {
  const incl = $('optAbsent').checked;
  return st.excel.rows
    .filter(r => incl || !r.absent)
    .map(r => ({ ...r, sum: r.sc.reduce((s, v) => s + (v || 0), 0) }));
}

function checks() {
  const msgs = { err: [], warn: [] };
  const E = st.excel, L = st.cover.layout, G = st.grid;
  const coverQ = L.maxPts.length - 1;
  if (coverQ !== E.qCount) msgs.warn.push(`Excel'de ${E.qCount} soru, kapakta ${coverQ} soru sütunu var. Puanlar soru sırasına göre yerleştirilir.`);
  if (!G) msgs.err.push('Numara ızgarası otomatik bulunamadı. "Numara alanı ayarı" bölümünden değerleri girin; girene kadar numaralar işaretlenmez.');
  const over = [], tot = [], longNo = [];
  for (const r of E.rows) {
    if (r.absent) continue;
    r.sc.forEach((v, i) => { if (v !== null && i < coverQ && v > L.maxPts[i]) over.push(`${r.no} ${r.name}: Soru ${i + 1} = ${v} (üst sınır ${L.maxPts[i]})`); });
    const sum = r.sc.reduce((s, v) => s + (v || 0), 0);
    if (r.total !== null && Math.abs(r.total - sum) > 1e-9) tot.push(`${r.no} ${r.name}: Excel toplamı ${r.total}, soruların toplamı ${fmt(sum)} (kapağa ${fmt(sum)} yazılır)`);
  }
  if (G) E.rows.forEach(r => { if (r.no.length > G.n) longNo.push(`${r.no} ${r.name} (${r.no.length} hane, ızgarada ${G.n} sütun)`); });
  if (over.length) msgs.warn.push(['Soru üst sınırını aşan puanlar:', over]);
  if (tot.length) msgs.warn.push(['Toplamı tutmayan satırlar:', tot]);
  if (longNo.length) msgs.err.push(['Numarası ızgaraya sığmayan öğrenciler (son haneler kesilir):', longNo]);
  return msgs;
}

function renderMsgs(box, list, cls) {
  for (const m of list) {
    const d = document.createElement('div');
    d.className = 'msg ' + cls;
    if (Array.isArray(m)) {
      d.textContent = m[0];
      const ul = document.createElement('ul');
      m[1].forEach(t => { const li = document.createElement('li'); li.textContent = t; ul.appendChild(li); });
      d.appendChild(ul);
    } else d.textContent = m;
    box.appendChild(d);
  }
}

function showStatus() {
  $('secStatus').hidden = false;
  const sum = $('summary'), warn = $('warnings');
  sum.innerHTML = ''; warn.innerHTML = '';
  const t = document.createElement('table');
  const row = (k, v) => { const tr = t.insertRow(); tr.insertCell().textContent = k; tr.insertCell().textContent = v; };
  if (st.excel) {
    const n = st.excel.rows.length, a = st.excel.rows.filter(r => r.absent).length;
    row('Excel', `${st.excel.fileName} (sayfa: ${st.excel.sheet})`);
    row('Öğrenci', `${n} kişi, ${a} kişi sınava girmemiş`);
    row('Soru sayısı', String(st.excel.qCount));
  }
  if (st.cover) {
    row('Kapak', `${st.cover.fileName} (${st.cover.type === 'pdf' ? 'PDF → PDF çıktı' : 'Word → Word çıktı'}, ${st.cover.layout.lang === 'en' ? 'İngilizce' : 'Türkçe'})`);
    row('Soru puanları', st.cover.layout.maxPts.join(' · '));
    row('Numara ızgarası', st.grid ? `${st.grid.n} sütun bulundu` : 'bulunamadı');
  }
  sum.appendChild(t);
  if (st.excel && st.cover) {
    const m = checks();
    renderMsgs(warn, m.err, 'err');
    renderMsgs(warn, m.warn, 'warn');
    if (!m.err.length && !m.warn.length) renderMsgs(warn, ['Her şey yolunda görünüyor.'], 'ok');
  }
  $('btnBuild').disabled = !(st.excel && st.cover);
}

function gridToFields() {
  const G = st.grid || { x0: 0, y0: 0, dx: 0, dy: 0, r: 0, n: 9 };
  $('gUnit').textContent = st.cover && st.cover.type === 'pdf' ? 'pt (sayfa koordinatı, y yukarı doğru)' : 'piksel (ızgara resmi üzerinde, y aşağı doğru)';
  $('gX0').value = G.x0.toFixed(2); $('gY0').value = G.y0.toFixed(2);
  $('gDX').value = G.dx.toFixed(3); $('gDY').value = Math.abs(G.dy).toFixed(3);
  $('gR').value = G.r.toFixed(2); $('gN').value = G.n;
}

function fieldsToGrid() {
  const v = id => parseFloat($(id).value);
  const g = { x0: v('gX0'), y0: v('gY0'), dx: v('gDX'), dy: v('gDY'), r: v('gR'), n: parseInt($('gN').value, 10) };
  if (Object.values(g).some(x => !isFinite(x)) || g.dx <= 0 || g.dy <= 0 || g.r <= 0 || g.n < 1) return;
  st.grid = { ...(st.grid || {}), ...g };
}
['gX0', 'gY0', 'gDX', 'gDY', 'gR', 'gN'].forEach(id => $(id).addEventListener('change', () => { fieldsToGrid(); showStatus(); }));

function setLoaded(drop, nameEl, text, ok) {
  $(nameEl).textContent = text;
  $(drop).classList.toggle('loaded', !!ok);
}

function clearOut() {
  if (st.out && st.out.url) URL.revokeObjectURL(st.out.url);
  st.out = null;
  $('dl').hidden = true;
  $('secPreview').hidden = true;
}

async function onExcel(file) {
  clearOut();
  try {
    const buf = await file.arrayBuffer();
    st.excel = { ...parseExcel(buf), fileName: file.name };
    setLoaded('dropExcel', 'nExcel', file.name, true);
  } catch (e) {
    st.excel = null;
    setLoaded('dropExcel', 'nExcel', 'Hata: ' + e.message, false);
  }
  showStatus();
}

async function onCover(file) {
  clearOut();
  setLoaded('dropCover', 'nCover', 'İnceleniyor…', false);
  try {
    const bytes = new Uint8Array(await file.arrayBuffer());
    const isPdf = /\.pdf$/i.test(file.name) || (bytes[0] === 0x25 && bytes[1] === 0x50);
    const layout = isPdf ? await analyzePdf(bytes) : await analyzeDocx(bytes);
    st.cover = { type: isPdf ? 'pdf' : 'docx', bytes, fileName: file.name, layout };
    st.grid = layout.grid;
    const at = $('absentText');
    if (Object.values(ABSENT).includes(at.value.trim()) || !at.value.trim()) at.value = ABSENT[layout.lang] || ABSENT.tr;
    if (st.grid) st.grid.dy = Math.abs(st.grid.dy);
    gridToFields();
    $('gridBox').open = !st.grid;
    setLoaded('dropCover', 'nCover', file.name, true);
  } catch (e) {
    console.error(e);
    st.cover = null;
    setLoaded('dropCover', 'nCover', 'Hata: ' + e.message, false);
  }
  showStatus();
}

async function renderPreview() {
  const c = $('preview');
  if (st.cover.type === 'pdf') {
    const doc = await pdfjsLib.getDocument({ data: st.out.pdfBytes.slice() }).promise;
    const total = doc.numPages;
    st.page = Math.min(Math.max(1, st.page), total);
    const page = await doc.getPage(st.page);
    const vp = page.getViewport({ scale: 1.6 });
    c.width = vp.width; c.height = vp.height;
    await page.render({ canvasContext: c.getContext('2d'), viewport: vp }).promise;
    $('pageInfo').textContent = `${st.page} / ${total}`;
    const s = st.out.list[st.page - 1];
    $('previewNote').textContent = `${s.no} – ${s.name}`;
    await doc.destroy();
  } else {
    const list = st.out.list;
    st.page = Math.min(Math.max(1, st.page), list.length);
    const s = list[st.page - 1];
    const blob = await omrImage(st.cover.layout, s.no);
    const bmp = await createImageBitmap(blob);
    const k = Math.min(1, 420 / bmp.width);
    c.width = bmp.width * k; c.height = bmp.height * k;
    c.getContext('2d').drawImage(bmp, 0, 0, c.width, c.height);
    $('pageInfo').textContent = `${st.page} / ${list.length}`;
    const pts = s.absent ? ($('absentText').value || 'GİRMEDİ') : s.sc.map(v => (v === null ? '–' : fmt(v))).join(' · ') + '  =  ' + fmt(s.sum);
    $('previewNote').textContent = `${s.no} – ${s.name} | ${pts}. Word çıktısı tarayıcıda gösterilemediği için yalnızca numara alanı önizleniyor; dosyayı Word'de açıp Dosya › Farklı Kaydet › PDF ile PDF'e çevirin.`;
  }
  $('secPreview').hidden = false;
}

$('btnBuild').addEventListener('click', async () => {
  const btn = $('btnBuild');
  btn.disabled = true; btn.textContent = 'Oluşturuluyor…';
  try {
    clearOut();
    fieldsToGrid();
    const list = students();
    const base = (st.excel.fileName.replace(/\.[^.]+$/, '') || 'kapaklar') + '_kapaklar';
    if (st.cover.type === 'pdf') {
      const pdfBytes = await buildPdf(list);
      const blob = new Blob([pdfBytes], { type: 'application/pdf' });
      st.out = { blob, pdfBytes, list, name: base + '.pdf' };
    } else {
      const blob = await buildDocx(list);
      st.out = { blob, list, name: base + '.docx' };
    }
    st.out.url = URL.createObjectURL(st.out.blob);
    const a = $('dl');
    a.href = st.out.url; a.download = st.out.name;
    a.textContent = `İndir (${list.length} sayfa, ${st.cover.type === 'pdf' ? 'PDF' : 'Word'})`;
    a.hidden = false;
    st.page = 1;
    await renderPreview();
  } catch (e) {
    console.error(e);
    renderMsgs($('warnings'), ['Oluşturma hatası: ' + e.message], 'err');
  } finally {
    btn.disabled = false; btn.textContent = 'Kapakları oluştur';
  }
});

$('prev').addEventListener('click', () => { st.page--; renderPreview(); });
$('next').addEventListener('click', () => { st.page++; renderPreview(); });
$('optAbsent').addEventListener('change', () => { clearOut(); });

$('fExcel').addEventListener('change', e => e.target.files[0] && onExcel(e.target.files[0]));
$('fCover').addEventListener('change', e => e.target.files[0] && onCover(e.target.files[0]));

for (const [drop, fn] of [['dropExcel', onExcel], ['dropCover', onCover]]) {
  const el = $(drop);
  el.addEventListener('dragover', e => { e.preventDefault(); el.classList.add('over'); });
  el.addEventListener('dragleave', () => el.classList.remove('over'));
  el.addEventListener('drop', e => {
    e.preventDefault(); el.classList.remove('over');
    if (e.dataTransfer.files[0]) fn(e.dataTransfer.files[0]);
  });
}
