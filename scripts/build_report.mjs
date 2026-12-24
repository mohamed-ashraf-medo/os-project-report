import fs from 'node:fs';
import path from 'node:path';
import { execFileSync } from 'node:child_process';

const ROOT = path.resolve(process.cwd());
const TEMPLATE_PPTX = path.join(ROOT, 'MOHAMED ASHRAF MOBILE INTERNET.pptx');
const OUTPUT_PPTX = path.join(ROOT, 'OS_Project_Report.pptx');
const STAGE_DIR = path.join(ROOT, 'build', 'pptx_stage');
const ASSETS_DIR = path.join(ROOT, 'build', 'assets');
const METRICS_PATH = path.join(ROOT, 'build', 'outputs', 'metrics.json');

const EMU = 914400;
const emu = (inches) => Math.round(inches * EMU);
const SLIDE_W = 6858000; // 7.50 in (A4 Portrait)
const SLIDE_H = 9906000; // 10.833 in

// Verified 100% pure-white body box of image1.jpeg:
// Between y=1.88 and y=9.25, image1.jpeg is pure white across x=[0.77 .. 6.72].
// Between y=1.00 and y=1.80, image1.jpeg is pure white across x=[1.43 .. 5.96].
const SAFE_X = 0.90;
const SAFE_W = 5.70; // 0.90 -> 6.60

const C = {
  navy: '003757',
  cyan: '45B0E1',
  cyanLight: 'E8F6FC',
  ice: 'F1F6FA',
  white: 'FFFFFF',
  slate: '1E293B',
  muted: '64748B',
  border: 'CBD5E1',
  green: '15803D',
  greenBg: 'ECFDF5',
};

const FONT = 'Segoe UI';

function esc(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function readPngSize(filePath) {
  const buf = fs.readFileSync(filePath);
  return { w: buf.readUInt32BE(16), h: buf.readUInt32BE(20) };
}

class SlideBuilder {
  constructor(slideNum, totalSlides) {
    this.slideNum = slideNum;
    this.totalSlides = totalSlides;
    this.shapes = [];
    this.nextId = 10;
    this.rels = [
      { id: 'rId1', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout', target: '../slideLayouts/slideLayout7.xml' },
      { id: 'rId2', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image', target: '../media/image1.jpeg' },
    ];
    this.nextRel = 3;

    // Exact navy hexagonal border template background
    this.shapes.push(this._picXml(2, 'Background Frame', 'rId2', 0, 0, SLIDE_W, SLIDE_H));
  }

  _id() {
    return this.nextId++;
  }

  _addImageRel(mediaFileName) {
    const existing = this.rels.find((r) => r.target === `../media/${mediaFileName}`);
    if (existing) return existing.id;
    const id = `rId${this.nextRel++}`;
    this.rels.push({
      id,
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
      target: `../media/${mediaFileName}`,
    });
    return id;
  }

  _picXml(id, name, rId, x, y, cx, cy, borderHex = null, borderPt = 0) {
    const lnXml = borderHex
      ? `<a:ln w="${Math.round(borderPt * 12700)}"><a:solidFill><a:srgbClr val="${borderHex}"/></a:solidFill></a:ln>`
      : `<a:ln><a:noFill/></a:ln>`;
    return `<p:pic>
      <p:nvPicPr>
        <p:cNvPr id="${id}" name="${esc(name)}"/>
        <p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>
        <p:nvPr/>
      </p:nvPicPr>
      <p:blipFill>
        <a:blip r:embed="${rId}"/>
        <a:stretch><a:fillRect/></a:stretch>
      </p:blipFill>
      <p:spPr>
        <a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>
        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        ${lnXml}
      </p:spPr>
    </p:pic>`;
  }

  addRect(x, y, w, h, { fill = null, border = null, borderPt = 1, rounded = false, radius = 12000 } = {}) {
    const id = this._id();
    const geom = rounded
      ? `<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val ${radius}"/></a:avLst></a:prstGeom>`
      : `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`;
    const fillXml = fill ? `<a:solidFill><a:srgbClr val="${fill}"/></a:solidFill>` : `<a:noFill/>`;
    const lnXml = border
      ? `<a:ln w="${Math.round(borderPt * 12700)}"><a:solidFill><a:srgbClr val="${border}"/></a:solidFill></a:ln>`
      : `<a:ln><a:noFill/></a:ln>`;
    this.shapes.push(`<p:sp>
      <p:nvSpPr><p:cNvPr id="${id}" name="Rect ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr>
        <a:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm>
        ${geom}
        ${fillXml}
        ${lnXml}
      </p:spPr>
      <p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>
    </p:sp>`);
  }

  _runXml(text, { size = 10, bold = false, italic = false, color = C.slate, font = FONT } = {}) {
    return `<a:r>
      <a:rPr lang="en-US" sz="${Math.round(size * 100)}" b="${bold ? 1 : 0}" i="${italic ? 1 : 0}" dirty="0">
        <a:solidFill><a:srgbClr val="${color}"/></a:solidFill>
        <a:latin typeface="${esc(font)}"/><a:ea typeface="${esc(font)}"/><a:cs typeface="${esc(font)}"/>
      </a:rPr>
      <a:t>${esc(text)}</a:t>
    </a:r>`;
  }

  addTextBox(x, y, w, h, paragraphs, {
    fill = null,
    border = null,
    borderPt = 1,
    rounded = false,
    radius = 8000,
    anchor = 't',
    padX = 0.05,
    padY = 0.03,
  } = {}) {
    const id = this._id();
    const geom = rounded
      ? `<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val ${radius}"/></a:avLst></a:prstGeom>`
      : `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`;
    const fillXml = fill ? `<a:solidFill><a:srgbClr val="${fill}"/></a:solidFill>` : `<a:noFill/>`;
    const lnXml = border
      ? `<a:ln w="${Math.round(borderPt * 12700)}"><a:solidFill><a:srgbClr val="${border}"/></a:solidFill></a:ln>`
      : `<a:ln><a:noFill/></a:ln>`;

    const pXml = paragraphs
      .map((p) => {
        const algn = p.align || 'l';
        const spcAfter = p.spaceAfter !== undefined ? `<a:spcAft><a:spcPts val="${Math.round(p.spaceAfter * 100)}"/></a:spcAft>` : '';
        const spcBefore = p.spaceBefore !== undefined ? `<a:spcBef><a:spcPts val="${Math.round(p.spaceBefore * 100)}"/></a:spcBef>` : '';
        const lnSpc = p.lineHeight ? `<a:lnSpc><a:spcPct val="${Math.round(p.lineHeight * 100000)}"/></a:lnSpc>` : '';
        const runs = Array.isArray(p.runs)
          ? p.runs.map((r) => this._runXml(r.text, { ...p, ...r })).join('')
          : this._runXml(p.text || '', p);
        return `<a:p><a:pPr algn="${algn}">${lnSpc}${spcBefore}${spcAfter}</a:pPr>${runs}</a:p>`;
      })
      .join('');

    this.shapes.push(`<p:sp>
      <p:nvSpPr><p:cNvPr id="${id}" name="TextBox ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
      <p:spPr>
        <a:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm>
        ${geom}
        ${fillXml}
        ${lnXml}
      </p:spPr>
      <p:txBody>
        <a:bodyPr wrap="square" lIns="${emu(padX)}" rIns="${emu(padX)}" tIns="${emu(padY)}" bIns="${emu(padY)}" anchor="${anchor}"/>
        <a:lstStyle/>
        ${pXml}
      </p:txBody>
    </p:sp>`);
  }

  // Clean centered slide title strictly inside pure-white top band (x: 1.50..6.00, y: 1.12..1.72)
  // Zero header strip, zero corner hexagon collision.
  addCleanTitle(title) {
    const titleSize = title.length > 34 ? 14.5 : title.length > 28 ? 15.5 : 16.5;
    this.addTextBox(1.50, 1.14, 4.50, 0.46, [
      { text: title, size: titleSize, bold: true, color: C.navy, align: 'ctr' },
    ], { padX: 0, padY: 0, anchor: 'ctr' });
    this.addRect(3.15, 1.66, 1.20, 0.04, { fill: C.cyan });
  }

  addSubHeading(x, y, w, text) {
    this.addRect(x, y + 0.035, 0.055, 0.19, { fill: C.cyan });
    this.addTextBox(x + 0.11, y, w - 0.11, 0.26, [
      { text, size: 11.0, bold: true, color: C.navy },
    ], { padX: 0, padY: 0 });
  }

  addBullets(x, y, w, h, items, { size = 9.0, spaceAfter = 3.5 } = {}) {
    const paragraphs = items.map((item) => {
      if (typeof item === 'string') {
        return {
          lineHeight: 1.16,
          spaceAfter,
          runs: [
            { text: '▸  ', bold: true, color: C.cyan, size },
            { text: item, color: C.slate, size },
          ],
        };
      }
      return {
        lineHeight: 1.16,
        spaceAfter,
        runs: [
          { text: '▸  ', bold: true, color: C.cyan, size },
          { text: item.lead + ' ', bold: true, color: C.navy, size },
          { text: item.body, color: C.slate, size },
        ],
      };
    });
    this.addTextBox(x, y, w, h, paragraphs, { padX: 0.02, padY: 0.02 });
  }

  addCallout(x, y, w, h, title, body, { bg = C.ice, accent = C.navy } = {}) {
    this.addRect(x, y, w, h, { fill: bg, border: C.border, borderPt: 0.75, rounded: true, radius: 7000 });
    this.addRect(x, y, 0.07, h, { fill: accent });
    this.addTextBox(x + 0.14, y + 0.05, w - 0.20, h - 0.09, [
      { text: title, size: 9.4, bold: true, color: accent, spaceAfter: 2 },
      { text: body, size: 8.7, color: C.slate, lineHeight: 1.16 },
    ], { padX: 0, padY: 0 });
  }

  addImageFit(mediaFileName, diskPath, x, y, maxW, maxH, { caption = null } = {}) {
    const { w: pw, h: ph } = readPngSize(diskPath);
    const captionH = caption ? 0.22 : 0;
    const availH = maxH - captionH;
    const scale = Math.min(maxW / pw, availH / ph);
    const drawW = pw * scale;
    const drawH = ph * scale;
    const drawX = x + (maxW - drawW) / 2;
    const drawY = y;

    const rId = this._addImageRel(mediaFileName);
    const id = this._id();
    this.shapes.push(
      this._picXml(id, mediaFileName, rId, emu(drawX), emu(drawY), emu(drawW), emu(drawH))
    );
    if (caption) {
      this.addTextBox(x, drawY + drawH + 0.02, maxW, 0.20, [
        { text: caption, size: 7.9, italic: true, color: C.muted, align: 'ctr' },
      ], { padX: 0, padY: 0 });
    }
    return drawY + drawH + (caption ? 0.22 : 0);
  }

  addExactImage(mediaFileName, x, y, w, h) {
    const rId = this._addImageRel(mediaFileName);
    const id = this._id();
    this.shapes.push(this._picXml(id, mediaFileName, rId, emu(x), emu(y), emu(w), emu(h)));
  }

  addTable(x, y, w, colWidths, headers, rows, {
    rowH = 0.26,
    headerH = 0.27,
    fontSize = 8.1,
    headerSize = 8.4,
    alignments = [],
    highlightRowIdx = -1,
  } = {}) {
    const id = this._id();
    const totalH = headerH + rows.length * rowH;
    const totalColsW = colWidths.reduce((a, b) => a + b, 0);
    const scaledCols = colWidths.map((cw) => emu((cw / totalColsW) * w));

    const gridCols = scaledCols.map((cw) => `<a:gridCol w="${cw}"/>`).join('');

    const makeCell = (text, { bg, color, bold, size, align = 'ctr' }) => `
      <a:tc>
        <a:txBody>
          <a:bodyPr anchor="ctr" lIns="50000" rIns="50000" tIns="22000" bIns="22000"/>
          <a:lstStyle/>
          <a:p>
            <a:pPr algn="${align}"/>
            ${this._runXml(text, { size, bold, color, font: FONT })}
          </a:p>
        </a:txBody>
        <a:tcPr marL="50000" marR="50000" marT="22000" marB="22000" anchor="ctr">
          <a:lnL w="6350"><a:solidFill><a:srgbClr val="${C.border}"/></a:solidFill></a:lnL>
          <a:lnR w="6350"><a:solidFill><a:srgbClr val="${C.border}"/></a:solidFill></a:lnR>
          <a:lnT w="6350"><a:solidFill><a:srgbClr val="${C.border}"/></a:solidFill></a:lnT>
          <a:lnB w="6350"><a:solidFill><a:srgbClr val="${C.border}"/></a:solidFill></a:lnB>
          <a:solidFill><a:srgbClr val="${bg}"/></a:solidFill>
        </a:tcPr>
      </a:tc>`;

    const headerCells = headers
      .map((h, i) => makeCell(h, { bg: C.navy, color: C.white, bold: true, size: headerSize, align: alignments[i] || 'ctr' }))
      .join('');
    const headerRow = `<a:tr h="${emu(headerH)}">${headerCells}</a:tr>`;

    const bodyRows = rows
      .map((row, rIdx) => {
        const isHl = rIdx === highlightRowIdx;
        const bg = isHl ? C.cyanLight : rIdx % 2 === 1 ? C.ice : C.white;
        const cells = row
          .map((val, cIdx) =>
            makeCell(val, {
              bg,
              color: isHl || cIdx === 0 ? C.navy : C.slate,
              bold: isHl || cIdx === 0,
              size: fontSize,
              align: alignments[cIdx] || 'ctr',
            })
          )
          .join('');
        return `<a:tr h="${emu(rowH)}">${cells}</a:tr>`;
      })
      .join('');

    this.shapes.push(`<p:graphicFrame>
      <p:nvGraphicFramePr>
        <p:cNvPr id="${id}" name="Table ${id}"/>
        <p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>
        <p:nvPr/>
      </p:nvGraphicFramePr>
      <p:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(totalH)}"/></p:xfrm>
      <a:graphic>
        <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
          <a:tbl>
            <a:tblPr firstRow="1" bandRow="1"/>
            <a:tblGrid>${gridCols}</a:tblGrid>
            ${headerRow}
            ${bodyRows}
          </a:tbl>
        </a:graphicData>
      </a:graphic>
    </p:graphicFrame>`);

    return y + totalH;
  }

  toXml() {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      ${this.shapes.join('\n')}
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>`;
  }

  toRelsXml() {
    const items = this.rels
      .map((r) => `<Relationship Id="${r.id}" Type="${r.type}" Target="${r.target}"/>`)
      .join('');
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items}</Relationships>`;
  }
}

function buildAllSlides(metrics) {
  const TOTAL = 15;
  const slides = [];
  const fmt2 = (n) => Number(n).toFixed(2);
  const asset = (name) => path.join(ASSETS_DIR, name);

  // ==================== SLIDE 1: COVER PAGE ====================
  {
    const s = new SlideBuilder(1, TOTAL);
    s.addExactImage('image2.png', 2.55, 1.00, 2.40, 2.40);

    s.addTextBox(SAFE_X, 3.48, SAFE_W, 0.58, [
      { text: 'HELWAN NATIONAL UNIVERSITY', size: 15, bold: true, color: C.navy, align: 'ctr', spaceAfter: 2 },
      { text: 'Operating Systems Course  •  Technical Report', size: 10.5, bold: true, color: C.cyan, align: 'ctr' },
    ]);

    s.addRect(2.35, 4.14, 2.80, 0.045, { fill: C.cyan });

    s.addRect(SAFE_X, 4.30, SAFE_W, 1.28, { fill: C.ice, border: C.border, borderPt: 1, rounded: true, radius: 9000 });
    s.addRect(SAFE_X, 4.30, SAFE_W, 0.08, { fill: C.navy });
    s.addTextBox(SAFE_X + 0.16, 4.44, SAFE_W - 0.32, 1.06, [
      { text: 'Interactive CPU Scheduling Simulator', size: 20.5, bold: true, color: C.navy, align: 'ctr', spaceAfter: 5 },
      { text: 'Process Management, CPU Scheduling Algorithms, Memory Allocation & Deadlock Avoidance in C++', size: 10.0, color: C.slate, align: 'ctr', lineHeight: 1.22 },
    ], { anchor: 'ctr' });

    s.addRect(1.55, 5.76, 4.40, 0.58, { fill: C.navy, rounded: true, radius: 12000 });
    s.addTextBox(1.65, 5.81, 4.20, 0.48, [
      { text: 'SUPERVISED BY', size: 8, bold: true, color: C.cyan, align: 'ctr', spaceAfter: 1 },
      { text: 'Dr. Samar Ashraf', size: 13.5, bold: true, color: C.white, align: 'ctr' },
    ], { padX: 0, padY: 0, anchor: 'ctr' });

    s.addTextBox(SAFE_X, 6.50, SAFE_W, 0.26, [
      { text: 'PREPARED BY — PROJECT TEAM', size: 10, bold: true, color: C.navy, align: 'ctr' },
    ], { padX: 0, padY: 0 });

    s.addTable(
      SAFE_X + 0.15,
      6.82,
      SAFE_W - 0.30,
      [0.6, 3.26, 1.54],
      ['#', 'Student Name', 'Student ID'],
      [
        ['1', 'Mohamed Ashraf Mohamed', '921230114'],
        ['2', 'Youssef Mahmoud Ali', '921230171'],
        ['3', 'Youssef Mohamed Abdelfattah', '921240241'],
        ['4', 'Islam Othman Safaa', '921240031'],
        ['5', 'Mazen Ahmed Kamal', '921230108'],
      ],
      { rowH: 0.35, headerH: 0.35, fontSize: 9.8, headerSize: 9.8, alignments: ['ctr', 'l', 'ctr'] }
    );
    slides.push(s);
  }

  // ==================== SLIDE 2: TOC & OVERVIEW ====================
  {
    const s = new SlideBuilder(2, TOTAL);
    s.addCleanTitle('Table of Contents & Overview');

    s.addCallout(
      SAFE_X, 1.88, SAFE_W, 1.06,
      'Executive Summary',
      'This report documents our C++ Interactive CPU Scheduling Simulator, covering six core CPU scheduling algorithms with proportional ASCII Gantt charts plus both Operating Systems bonus modules: Contiguous Memory Allocation (First, Best, Worst Fit) and Deadlock Avoidance via Banker\'s Algorithm.',
      { bg: C.ice, accent: C.navy }
    );

    const kpis = [
      { num: '6', label: 'CPU Scheduling\nAlgorithms' },
      { num: '3', label: 'Memory Fit\nStrategies' },
      { num: '2', label: 'Banker\'s Safety\nScenarios' },
      { num: '13', label: 'Verified Terminal\nCaptures' },
    ];
    const cardW = (SAFE_W - 0.30) / 4;
    kpis.forEach((k, idx) => {
      const cx = SAFE_X + idx * (cardW + 0.10);
      s.addRect(cx, 3.08, cardW, 0.86, { fill: C.navy, rounded: true, radius: 10000 });
      s.addRect(cx, 3.08, cardW, 0.06, { fill: C.cyan });
      s.addTextBox(cx + 0.04, 3.16, cardW - 0.08, 0.74, [
        { text: k.num, size: 18, bold: true, color: C.cyan, align: 'ctr', spaceAfter: 1 },
        { text: k.label, size: 8.0, bold: true, color: C.white, align: 'ctr', lineHeight: 1.12 },
      ], { padX: 0, padY: 0, anchor: 'ctr' });
    });

    s.addSubHeading(SAFE_X, 4.10, SAFE_W, 'Report Structure & Page Map');
    s.addTable(
      SAFE_X,
      4.42,
      SAFE_W,
      [0.62, 4.30, 0.78],
      ['#', 'Topic', 'Page'],
      [
        ['—', 'Cover Page & Project Team Identification', '01'],
        ['01', 'Introduction, Problem Statement & Project Objectives', '03'],
        ['02', 'System Architecture, Data Structures & Main Menu', '04'],
        ['03', 'Process Management & Performance Metrics', '05'],
        ['04', 'Non-Preemptive CPU Scheduling: FCFS & SJF', '06'],
        ['05', 'Preemptive CPU Scheduling: SRTF', '07'],
        ['06', 'Priority Scheduling: Non-Preemptive & Preemptive', '08'],
        ['07', 'Round Robin (RR) Time-Quantum Scheduling', '09'],
        ['08', 'Comparative Performance Analysis & Visual Benchmark', '10'],
        ['09', 'Bonus Module 1: Memory Allocation & First Fit', '11'],
        ['10', 'Bonus Module 1: Best Fit, Worst Fit & Comparison', '12'],
        ['11', 'Bonus Module 2: Banker\'s Algorithm (Safe State)', '13'],
        ['12', 'Banker\'s Algorithm (Unsafe State) & Input Validation', '14'],
        ['13', 'Conclusion & Key Learning Outcomes', '15'],
      ],
      { rowH: 0.30, headerH: 0.30, fontSize: 8.5, headerSize: 8.8, alignments: ['ctr', 'l', 'ctr'] }
    );
    slides.push(s);
  }

  // ==================== SLIDE 3: INTRODUCTION, PROBLEM & OBJECTIVES ====================
  {
    const s = new SlideBuilder(3, TOTAL);
    s.addCleanTitle('Introduction & Project Objectives');

    s.addSubHeading(SAFE_X, 1.88, SAFE_W, '1.1 Project Overview');
    s.addTextBox(SAFE_X, 2.16, SAFE_W, 1.24, [
      {
        text: 'CPU scheduling is a core kernel responsibility determining which ready process receives processor time and for how long. Our Interactive CPU Scheduling Simulator is developed in C++ (main.cpp) to turn theoretical OS scheduling policies into an observable console application.',
        size: 9.0, color: C.slate, lineHeight: 1.18, spaceAfter: 5,
      },
      {
        text: 'Users dynamically add, display, and delete processes, execute six scheduling policies on the identical workload, view aligned ASCII Gantt charts, and compare Waiting Time (WT) and Turnaround Time (TAT). It also implements Contiguous Memory Allocation and Banker\'s Algorithm.',
        size: 9.0, color: C.slate, lineHeight: 1.18,
      },
    ], { padX: 0.02, padY: 0 });

    s.addSubHeading(SAFE_X, 3.52, SAFE_W, '1.2 Problem Statement');
    s.addCallout(
      SAFE_X, 3.80, SAFE_W, 1.06,
      'Bridging the Gap Between Theory and Practical OS Behavior',
      'Studying scheduling algorithms, memory fragmentation, and deadlock safety solely through static tables makes it difficult to compare preemptions, convoy effects, and resource allocation trade-offs. Students need an interactive simulator that validates inputs, draws execution timelines, and computes exact metrics immediately.',
      { bg: C.ice, accent: C.cyan }
    );

    s.addSubHeading(SAFE_X, 5.00, SAFE_W, '1.3 Project Objectives');
    s.addBullets(SAFE_X, 5.28, SAFE_W, 2.66, [
      { lead: 'Six Scheduling Algorithms in C++:', body: 'Implement FCFS, SJF, SRTF, Priority (Non-Preemptive & Preemptive), and Round Robin with configurable Time Quantum.' },
      { lead: 'Dynamic Process Lifecycle:', body: 'Provide creation, tabular display, and ID-based deletion with automatic re-indexing and input validation.' },
      { lead: 'Proportional ASCII Gantt Charts:', body: 'Render execution intervals, preempted segments, merged consecutive bursts, and CPU IDLE periods dynamically.' },
      { lead: 'Quantitative Metric Evaluation:', body: 'Compute per-process Completion Time (CT), Waiting Time (WT), Turnaround Time (TAT), and exact averages.' },
      { lead: 'Fair Cross-Algorithm Comparison:', body: 'Run every scheduling policy on the exact same dataset to analyze responsiveness vs. throughput trade-offs.' },
      { lead: 'Full Bonus Scope Coverage:', body: 'Extend the simulator with Memory Allocation (First/Best/Worst Fit) and Banker\'s Deadlock Avoidance.' },
    ], { size: 8.9, spaceAfter: 3.5 });

    s.addRect(SAFE_X, 8.08, SAFE_W, 1.04, { fill: C.navy, rounded: true, radius: 9000 });
    s.addTextBox(SAFE_X + 0.16, 8.15, SAFE_W - 0.32, 0.90, [
      { text: 'IMPLEMENTATION ENVIRONMENT & STANDARDS', size: 8.5, bold: true, color: C.cyan, spaceAfter: 3 },
      { text: 'Language: C++17 (GCC / MinGW-w64 g++)   •   Libraries: <iostream>, <iomanip>, <algorithm>, <string>', size: 8.8, color: C.white, spaceAfter: 3 },
      { text: 'Architecture: Modular functional decomposition with fixed-capacity arrays (MAX_PROCESSES = 100, MAX_SEGMENTS = 10000) and deterministic formatted console output.', size: 8.5, color: 'CBD5E1', lineHeight: 1.18 },
    ], { padX: 0, padY: 0 });
    slides.push(s);
  }

  // ==================== SLIDE 4: ARCHITECTURE & MAIN MENU ====================
  {
    const s = new SlideBuilder(4, TOTAL);
    s.addCleanTitle('System Architecture & Main Menu');

    s.addRect(2.15, 1.88, 3.20, 0.44, { fill: C.navy, rounded: true, radius: 10000 });
    s.addTextBox(2.15, 1.91, 3.20, 0.38, [
      { text: 'main()  →  Interactive Console menu()', size: 10.0, bold: true, color: C.white, align: 'ctr' },
    ], { anchor: 'ctr' });

    s.addRect(3.74, 2.32, 0.025, 0.14, { fill: C.cyan });
    s.addRect(1.56, 2.46, 4.38, 0.025, { fill: C.cyan });

    const mods = [
      { title: 'Process Manager', body: 'addProcesses()\ndisplayProcesses()\ndeleteProcess()', accent: C.navy },
      { title: 'CPU Schedulers', body: 'FCFS / SJF / SRTF\nPriority (NP & P)\nRound Robin + Gantt', accent: C.cyan },
      { title: 'Memory Allocator', body: 'enterMemoryData()\nFirst / Best / Worst\nRemaining Space', accent: C.navy },
      { title: 'Banker\'s Safety', body: 'Need = Max − Alloc\nSafe Sequence Loop\nDeadlock Avoidance', accent: C.cyan },
    ];
    const mw = (SAFE_W - 0.24) / 4;
    mods.forEach((m, i) => {
      const mx = SAFE_X + i * (mw + 0.08);
      s.addRect(mx + mw / 2 - 0.012, 2.46, 0.024, 0.12, { fill: C.cyan });
      s.addRect(mx, 2.58, mw, 0.98, { fill: C.ice, border: C.border, borderPt: 0.75, rounded: true, radius: 7000 });
      s.addRect(mx, 2.58, mw, 0.23, { fill: m.accent });
      s.addTextBox(mx + 0.03, 2.59, mw - 0.06, 0.20, [
        { text: m.title, size: 8.0, bold: true, color: C.white, align: 'ctr' },
      ], { padX: 0, padY: 0, anchor: 'ctr' });
      s.addTextBox(mx + 0.04, 2.83, mw - 0.08, 0.70, [
        { text: m.body, size: 7.7, color: C.slate, align: 'ctr', lineHeight: 1.18 },
      ], { padX: 0, padY: 0, anchor: 'ctr' });
    });

    s.addSubHeading(SAFE_X, 3.72, SAFE_W, '2.1 Core Data Structures in main.cpp');
    s.addTable(
      SAFE_X,
      4.00,
      SAFE_W,
      [1.70, 1.32, 2.68],
      ['Structure / Array', 'Fields / Capacity', 'Role in Simulator'],
      [
        ['struct Process', 'id, at, bt, priority', 'Stores registered process attributes'],
        ['struct Segment', 'pid, start, end', 'Contiguous CPU or IDLE Gantt interval'],
        ['gantt[MAX_SEGMENTS]', '10,000 segments', 'Merged execution timeline for printGantt()'],
        ['ready[MAX_QUEUE]', '100,000 slots', 'FIFO ready queue for Round Robin'],
        ['memoryBlocks / Reqs', '100 items each', 'Memory partitions & incoming requests'],
        ['alloc / max / need', '100 × 100 grids', 'Banker\'s matrices & Available vector'],
      ],
      { rowH: 0.24, headerH: 0.26, fontSize: 7.9, headerSize: 8.3, alignments: ['l', 'l', 'l'] }
    );

    s.addSubHeading(SAFE_X, 5.90, SAFE_W, '2.2 Interactive Main Menu — Terminal Capture');
    s.addImageFit(
      'term_01_menu.png',
      asset('term_01_menu.png'),
      SAFE_X, 6.18, SAFE_W, 3.04,
      { caption: 'Figure 1: Compiled C++ simulator main menu exposing CPU Scheduling, Memory Allocation, and Banker\'s Algorithm.' }
    );
    slides.push(s);
  }

  // ==================== SLIDE 5: PROCESS MANAGEMENT & METRICS ====================
  {
    const s = new SlideBuilder(5, TOTAL);
    s.addCleanTitle('Process Management & Metrics');

    s.addSubHeading(SAFE_X, 1.88, SAFE_W, '3.1 Supported Process Operations');
    s.addBullets(SAFE_X, 2.15, SAFE_W, 1.18, [
      { lead: 'Add Processes (Option 1):', body: 'Prompts for count (1–100), Arrival Time (AT ≥ 0), Burst Time (BT > 0), and Priority (lower = higher); rejects invalid inputs interactively.' },
      { lead: 'Display Process Table (Option 2):', body: 'Formats all active processes in aligned columns via <iomanip> (setw) for instant verification.' },
      { lead: 'Delete Process (Option 3):', body: 'Deletes a process by ID, shifts entries cleanly, and re-indexes remaining IDs sequentially (P1..Pn).' },
    ], { size: 8.7, spaceAfter: 3 });

    s.addSubHeading(SAFE_X, 3.40, SAFE_W, '3.2 Scheduling Performance Metrics & Gantt Formulas');
    s.addTable(
      SAFE_X,
      3.68,
      SAFE_W,
      [1.50, 1.38, 2.82],
      ['Metric', 'Formula', 'Operational Meaning'],
      [
        ['Completion Time (CT)', 'Last segment end', 'Clock tick when process completes'],
        ['Turnaround Time (TAT)', 'TAT = CT − AT', 'Elapsed time from arrival to completion'],
        ['Waiting Time (WT)', 'WT = TAT − BT', 'Total time spent waiting in ready queue'],
        ['Average WT / TAT', 'Σ(metric) / n', 'Overall averages printed to 2 decimals'],
      ],
      { rowH: 0.24, headerH: 0.26, fontSize: 8.0, headerSize: 8.3, alignments: ['l', 'ctr', 'l'] }
    );

    s.addSubHeading(SAFE_X, 5.10, SAFE_W, '3.3 Live Terminal Capture — Add, Display & Delete');
    s.addImageFit(
      'term_02_process_mgmt.png',
      asset('term_02_process_mgmt.png'),
      SAFE_X, 5.38, SAFE_W, 3.84,
      { caption: 'Figure 2: Adding P1–P5, displaying the Process Table, and deleting P5 to form the 4-process benchmark.' }
    );
    slides.push(s);
  }

  // ==================== SLIDE 6: FCFS & SJF ====================
  {
    const s = new SlideBuilder(6, TOTAL);
    s.addCleanTitle('FCFS & SJF Scheduling');

    const fcfs = metrics.scheduling['FCFS'];
    const sjf = metrics.scheduling['SJF'];

    s.addCallout(
      SAFE_X, 1.88, SAFE_W, 0.66,
      'Unified 4-Process Benchmark (Used Across All 6 Scheduling Algorithms)',
      'P1 (AT=0, BT=6, Pri=2)  |  P2 (AT=1, BT=3, Pri=1)  |  P3 (AT=2, BT=8, Pri=4)  |  P4 (AT=3, BT=2, Pri=3)  — Total Burst = 19.',
      { bg: C.cyanLight, accent: C.navy }
    );

    s.addSubHeading(SAFE_X, 2.66, SAFE_W, `4.1 FCFS (Non-Preemptive) — Avg WT = ${fmt2(fcfs.avgWT)}, Avg TAT = ${fmt2(fcfs.avgTAT)}`);
    s.addTextBox(SAFE_X, 2.92, SAFE_W, 0.40, [
      {
        text: 'Executes ready processes strictly by Arrival Time (P1 → P2 → P3 → P4). Simple and starvation-free, but shows the convoy effect: P4 (BT=2) waits 14 units behind P3 (BT=8).',
        size: 8.5, color: C.slate, lineHeight: 1.15,
      },
    ], { padX: 0.02, padY: 0 });
    s.addImageFit(
      'term_03_fcfs.png',
      asset('term_03_fcfs.png'),
      SAFE_X, 3.34, SAFE_W, 2.52,
      { caption: 'Figure 3: Authentic FCFS terminal output and proportional ASCII Gantt chart.' }
    );

    s.addSubHeading(SAFE_X, 6.00, SAFE_W, `4.2 SJF (Non-Preemptive) — Avg WT = ${fmt2(sjf.avgWT)}, Avg TAT = ${fmt2(sjf.avgTAT)}`);
    s.addTextBox(SAFE_X, 6.26, SAFE_W, 0.40, [
      {
        text: 'After P1 completes at t=6, dispatches the shortest available burst (P4: BT=2, then P2: BT=3, then P3: BT=8). Cuts Avg Waiting Time by 26.9% vs. FCFS (6.50 → 4.75).',
        size: 8.5, color: C.slate, lineHeight: 1.15,
      },
    ], { padX: 0.02, padY: 0 });
    s.addImageFit(
      'term_04_sjf.png',
      asset('term_04_sjf.png'),
      SAFE_X, 6.68, SAFE_W, 2.54,
      { caption: 'Figure 4: Authentic SJF (Non-Preemptive) terminal results and Gantt chart.' }
    );
    slides.push(s);
  }

  // ==================== SLIDE 7: SRTF ====================
  {
    const s = new SlideBuilder(7, TOTAL);
    s.addCleanTitle('Shortest Remaining Time First (SRTF)');

    const srtf = metrics.scheduling['SRTF'];

    s.addSubHeading(SAFE_X, 1.88, SAFE_W, '5.1 Preemptive Execution Mechanics in main.cpp');
    s.addBullets(SAFE_X, 2.15, SAFE_W, 1.38, [
      { lead: '1-Unit Discrete Time Stepping:', body: 'runPreemptive() checks all arrived unfinished processes at every tick and dispatches the smallest remaining[i].' },
      { lead: 'Automatic Segment Merging:', body: 'addSegment(pid, t, t+1) merges consecutive ticks of the same PID into clean Gantt bars while separating preemptions.' },
      { lead: 'Optimal Waiting Time:', body: 'Minimizes Average Waiting Time among all scheduling policies when burst times are known.' },
    ], { size: 8.9, spaceAfter: 3.5 });

    s.addSubHeading(SAFE_X, 3.64, SAFE_W, '5.2 Step-by-Step Execution & Preemption Trace');
    s.addTable(
      SAFE_X,
      3.92,
      SAFE_W,
      [0.82, 0.72, 4.16],
      ['Interval', 'PID', 'Scheduling Decision & Preemption Event'],
      [
        ['0 → 1', 'P1', 'Only P1 arrived (remaining: 6 → 5).'],
        ['1 → 4', 'P2', 'P2 arrives (BT=3 < P1 rem=5) → Preempts P1; completes at t=4.'],
        ['4 → 6', 'P4', 'Ready: P1(5), P3(8), P4(2). P4 runs shortest burst → ends at t=6.'],
        ['6 → 11', 'P1', 'P1 resumes (rem=5 < P3=8) and finishes at t=11 (WT=5, TAT=11).'],
        ['11 → 19', 'P3', 'Longest job P3 completes last without interruption at t=19.'],
      ],
      { rowH: 0.27, headerH: 0.27, fontSize: 8.1, headerSize: 8.4, alignments: ['ctr', 'ctr', 'l'] }
    );

    s.addSubHeading(SAFE_X, 5.74, SAFE_W, `5.3 Terminal Output — SRTF (Avg WT = ${fmt2(srtf.avgWT)}, Avg TAT = ${fmt2(srtf.avgTAT)})`);
    s.addImageFit(
      'term_05_srtf.png',
      asset('term_05_srtf.png'),
      SAFE_X, 6.02, SAFE_W, 3.20,
      { caption: 'Figure 5: SRTF achieves the lowest Avg WT (3.75) and Avg TAT (8.50), splitting P1 across two Gantt segments.' }
    );
    slides.push(s);
  }

  // ==================== SLIDE 8: PRIORITY SCHEDULING ====================
  {
    const s = new SlideBuilder(8, TOTAL);
    s.addCleanTitle('Priority Scheduling (NP & Preemptive)');

    const pnp = metrics.scheduling['Priority Non-Preemptive'];
    const pp = metrics.scheduling['Priority Preemptive'];

    s.addCallout(
      SAFE_X, 1.88, SAFE_W, 0.68,
      'Priority Convention & Trade-Off (Lower Integer = Higher Priority)',
      'P2 holds top priority (1), followed by P1 (2), P4 (3), and P3 (4). Preemptive mode immediately switches CPU control to P2 at t=1 (WT=0), while Non-Preemptive lets P1 finish first (t=6).',
      { bg: C.ice, accent: C.navy }
    );

    s.addSubHeading(SAFE_X, 2.68, SAFE_W, `6.1 Priority Non-Preemptive — Avg WT = ${fmt2(pnp.avgWT)}, Avg TAT = ${fmt2(pnp.avgTAT)}`);
    s.addImageFit(
      'term_06_priority_np.png',
      asset('term_06_priority_np.png'),
      SAFE_X, 2.96, SAFE_W, 2.94,
      { caption: 'Figure 6: Priority Non-Preemptive (P1 → P2 → P4 → P3) — zero preemptions, P2 waits 5 units.' }
    );

    s.addSubHeading(SAFE_X, 6.02, SAFE_W, `6.2 Priority Preemptive — Avg WT = ${fmt2(pp.avgWT)}, Avg TAT = ${fmt2(pp.avgTAT)}`);
    s.addImageFit(
      'term_07_priority_p.png',
      asset('term_07_priority_p.png'),
      SAFE_X, 6.30, SAFE_W, 2.94,
      { caption: 'Figure 7: Priority Preemptive (P1 → P2 → P1 → P4 → P3) — P2 achieves 0 wait time on arrival.' }
    );
    slides.push(s);
  }

  // ==================== SLIDE 9: ROUND ROBIN ====================
  {
    const s = new SlideBuilder(9, TOTAL);
    s.addCleanTitle('Round Robin (RR) Scheduling');

    const rr = metrics.scheduling['Round Robin'];

    s.addSubHeading(SAFE_X, 1.88, SAFE_W, '7.1 Time-Quantum Dispatching & Ready Queue Design');
    s.addBullets(SAFE_X, 2.15, SAFE_W, 1.62, [
      { lead: 'Fair Time Slicing (Q = 3):', body: 'Each process executes at most Q = 3 CPU units per turn via min(quantum, remaining[i]), preventing starvation.' },
      { lead: 'Arrival Enqueueing:', body: 'addArrivalsToQueue() appends newly arrived processes up to newTime before re-queuing the preempted process.' },
      { lead: 'Quantum Sensitivity:', body: 'Small Q increases context-switch segments; overly large Q degenerates Round Robin into FCFS.' },
      { lead: 'Merged Tail Burst:', body: 'When P3 is the only remaining job (t=14..19), addSegment() merges its final turns into a single 14→19 bar.' },
    ], { size: 8.8, spaceAfter: 3.5 });

    s.addSubHeading(SAFE_X, 3.90, SAFE_W, '7.2 Per-Process Round Robin Breakdown (Q = 3)');
    s.addTable(
      SAFE_X,
      4.18,
      SAFE_W,
      [0.84, 0.78, 0.78, 0.78, 0.78, 0.78, 0.96],
      ['Process', 'AT', 'BT', 'CT', 'WT', 'TAT', 'Turns'],
      [
        ['P1', '0', '6', '14', '8', '14', '2 slices'],
        ['P2', '1', '3', '6', '2', '5', '1 slice'],
        ['P3', '2', '8', '19', '9', '17', '3 slices'],
        ['P4', '3', '2', '11', '6', '8', '1 slice'],
      ],
      { rowH: 0.25, headerH: 0.26, fontSize: 8.3, headerSize: 8.5 }
    );

    s.addSubHeading(SAFE_X, 5.64, SAFE_W, `7.3 Terminal Output — Round Robin (Avg WT = ${fmt2(rr.avgWT)}, Avg TAT = ${fmt2(rr.avgTAT)})`);
    s.addImageFit(
      'term_08_rr.png',
      asset('term_08_rr.png'),
      SAFE_X, 5.92, SAFE_W, 3.30,
      { caption: 'Figure 8: Authentic Round Robin (Time Quantum = 3) terminal results and 6-segment Gantt chart.' }
    );
    slides.push(s);
  }

  // ==================== SLIDE 10: COMPARATIVE ANALYSIS ====================
  {
    const s = new SlideBuilder(10, TOTAL);
    s.addCleanTitle('Scheduling Performance Comparison');

    const rows = [
      ['FCFS', 'Non-Preemptive', fmt2(metrics.scheduling['FCFS'].avgWT), fmt2(metrics.scheduling['FCFS'].avgTAT), String(metrics.scheduling['FCFS'].segmentCount), 'Simple; convoy effect'],
      ['SJF', 'Non-Preemptive', fmt2(metrics.scheduling['SJF'].avgWT), fmt2(metrics.scheduling['SJF'].avgTAT), String(metrics.scheduling['SJF'].segmentCount), 'Low WT; starves long jobs'],
      ['SRTF (Optimal)', 'Preemptive', fmt2(metrics.scheduling['SRTF'].avgWT), fmt2(metrics.scheduling['SRTF'].avgTAT), String(metrics.scheduling['SRTF'].segmentCount), 'Lowest Avg WT & TAT'],
      ['Priority (NP)', 'Non-Preemptive', fmt2(metrics.scheduling['Priority Non-Preemptive'].avgWT), fmt2(metrics.scheduling['Priority Non-Preemptive'].avgTAT), String(metrics.scheduling['Priority Non-Preemptive'].segmentCount), 'Priority after burst'],
      ['Priority (P)', 'Preemptive', fmt2(metrics.scheduling['Priority Preemptive'].avgWT), fmt2(metrics.scheduling['Priority Preemptive'].avgTAT), String(metrics.scheduling['Priority Preemptive'].segmentCount), 'Zero wait for top prio'],
      ['Round Robin (Q=3)', 'Preemptive', fmt2(metrics.scheduling['Round Robin'].avgWT), fmt2(metrics.scheduling['Round Robin'].avgTAT), String(metrics.scheduling['Round Robin'].segmentCount), 'Fair response; 6 segs'],
    ];

    s.addSubHeading(SAFE_X, 1.88, SAFE_W, '8.1 Master Performance Benchmark Table');
    s.addTable(
      SAFE_X,
      2.16,
      SAFE_W,
      [1.22, 0.96, 0.66, 0.70, 0.56, 1.60],
      ['Algorithm', 'Mode', 'Avg WT', 'Avg TAT', 'Segs', 'Key Observation'],
      rows,
      { rowH: 0.27, headerH: 0.28, fontSize: 8.0, headerSize: 8.3, alignments: ['l', 'ctr', 'ctr', 'ctr', 'ctr', 'l'], highlightRowIdx: 2 }
    );

    s.addSubHeading(SAFE_X, 4.24, SAFE_W, '8.2 Visual Comparison — Average WT vs. Average TAT');
    s.addImageFit(
      'chart_scheduling_comparison.png',
      asset('chart_scheduling_comparison.png'),
      SAFE_X, 4.52, SAFE_W, 2.94,
      { caption: 'Figure 9: Quantitative comparison across all six scheduling algorithms rendered from real simulator output.' }
    );

    s.addCallout(
      SAFE_X, 7.60, SAFE_W, 1.56,
      'Key Analytical Findings',
      '1. SRTF achieved the lowest Average Waiting Time (3.75) and Average Turnaround Time (8.50) — a 42.3% reduction in waiting time versus FCFS (6.50).\n2. Preemptive Priority outperformed Non-Preemptive Priority (4.50 vs. 5.00 Avg WT) by immediately serving high-priority P2 at arrival.\n3. Round Robin (Q = 3) traded higher Avg WT (6.25) and 6 segments in exchange for bounded response time and guaranteed fairness.',
      { bg: C.ice, accent: C.navy }
    );
    slides.push(s);
  }

  // ==================== SLIDE 11: BONUS 1 — MEMORY ALLOCATION & FIRST FIT ====================
  {
    const s = new SlideBuilder(11, TOTAL);
    s.addCleanTitle('Memory Allocation & First Fit');

    s.addSubHeading(SAFE_X, 1.88, SAFE_W, '9.1 Contiguous Memory Partitioning Strategies');
    s.addTextBox(SAFE_X, 2.14, SAFE_W, 0.56, [
      {
        text: 'Option 10 implements the Memory Allocation bonus module. Users define memory block sizes and process requests, then evaluate three classic placement strategies on the same partitions:',
        size: 8.8, color: C.slate, lineHeight: 1.18,
      },
    ], { padX: 0.02, padY: 0 });

    s.addTable(
      SAFE_X,
      2.74,
      SAFE_W,
      [1.05, 2.40, 2.25],
      ['Strategy', 'Selection Rule', 'Fragmentation Trade-Off'],
      [
        ['First Fit', 'Scans partitions sequentially for space', 'Fast scan; leaves front fragments'],
        ['Best Fit', 'Picks smallest block ≥ request size', 'Tight fit; creates tiny leftovers'],
        ['Worst Fit', 'Picks largest block ≥ request size', 'Bigger leftovers; may reject large reqs'],
      ],
      { rowH: 0.28, headerH: 0.28, fontSize: 8.0, headerSize: 8.3, alignments: ['l', 'l', 'l'] }
    );

    s.addSubHeading(SAFE_X, 4.10, SAFE_W, '9.2 Terminal Capture — Memory Menu, Input & First Fit');
    s.addImageFit(
      'term_09_mem_first_fit.png',
      asset('term_09_mem_first_fit.png'),
      SAFE_X, 4.38, SAFE_W, 4.82,
      { caption: 'Figure 10: Memory Allocation menu, input setup (Blocks: 100, 500, 200, 300, 600; Requests: 212, 417, 112, 426) & First Fit.' }
    );
    slides.push(s);
  }

  // ==================== SLIDE 12: BONUS 1 — BEST FIT, WORST FIT & COMPARISON ====================
  {
    const s = new SlideBuilder(12, TOTAL);
    s.addCleanTitle('Best Fit & Worst Fit Comparison');

    const ff = metrics.memory.firstFit;
    const bf = metrics.memory.bestFit;
    const wf = metrics.memory.worstFit;

    s.addSubHeading(SAFE_X, 1.88, SAFE_W, '10.1 Best Fit Execution — Terminal Capture');
    s.addImageFit(
      'term_10_mem_best_fit.png',
      asset('term_10_mem_best_fit.png'),
      SAFE_X, 2.14, SAFE_W, 2.34,
      { caption: 'Figure 11: Best Fit satisfies all 4 requests (4/4 allocated) with tight partition utilization.' }
    );

    s.addSubHeading(SAFE_X, 4.58, SAFE_W, '10.2 Worst Fit Execution — Terminal Capture');
    s.addImageFit(
      'term_11_mem_worst_fit.png',
      asset('term_11_mem_worst_fit.png'),
      SAFE_X, 4.84, SAFE_W, 2.34,
      { caption: 'Figure 12: Worst Fit splits Block 5 (600) across R1 & R3, leaving R4 (426) unallocated (3/4 allocated).' }
    );

    s.addSubHeading(SAFE_X, 7.28, SAFE_W, '10.3 Side-by-Side Placement Results');
    const compRows = [0, 1, 2, 3].map((i) => [
      `${ff.rows[i].request} (${ff.rows[i].needed})`,
      ff.rows[i].block,
      bf.rows[i].block,
      wf.rows[i].block,
    ]);
    compRows.push([
      'Remaining Free',
      ff.remaining.map((b) => b.remaining).join(', '),
      bf.remaining.map((b) => b.remaining).join(', '),
      wf.remaining.map((b) => b.remaining).join(', '),
    ]);

    s.addTable(
      SAFE_X,
      7.54,
      SAFE_W,
      [1.24, 1.48, 1.48, 1.50],
      ['Request (Size)', 'First Fit', 'Best Fit', 'Worst Fit'],
      compRows,
      { rowH: 0.26, headerH: 0.27, fontSize: 7.9, headerSize: 8.3, highlightRowIdx: 4 }
    );
    slides.push(s);
  }

  // ==================== SLIDE 13: BONUS 2 — BANKER'S ALGORITHM (SAFE) ====================
  {
    const s = new SlideBuilder(13, TOTAL);
    s.addCleanTitle('Banker\'s Algorithm (Safe State)');

    s.addSubHeading(SAFE_X, 1.88, SAFE_W, '11.1 Mathematical Formulation & Safety Algorithm');
    s.addBullets(SAFE_X, 2.14, SAFE_W, 1.50, [
      { lead: 'Need Matrix:', body: 'Computes Need[i][j] = Maximum[i][j] − Allocation[i][j] and rejects invalid entries where Maximum < Allocation.' },
      { lead: 'Safety Initialization:', body: 'Copies Available[] into Work[] and sets Finish[i] = false for all n processes.' },
      { lead: 'Safe Progression:', body: 'Finds an unfinished Pi with Need[i][j] ≤ Work[j] for all j, adds Allocation[i] back to Work[], and appends Pi.' },
      { lead: 'Verdict:', body: 'If safeCount == n, system is in a SAFE STATE (deadlock-free); otherwise no safe sequence exists.' },
    ], { size: 8.7, spaceAfter: 3 });

    s.addCallout(
      SAFE_X, 3.74, SAFE_W, 0.68,
      'Verified Safe Sequence (5 Processes, 3 Resource Types: A, B, C)',
      `Starting from Available = [3, 3, 2], bankerAlgorithm() computes the Need Matrix and finds the safe sequence: ${metrics.banker.safeSequence}.`,
      { bg: C.greenBg, accent: C.green }
    );

    s.addSubHeading(SAFE_X, 4.56, SAFE_W, '11.2 Terminal Capture — Banker\'s Algorithm (Safe State)');
    s.addImageFit(
      'term_12_banker_safe.png',
      asset('term_12_banker_safe.png'),
      SAFE_X, 4.84, SAFE_W, 4.36,
      { caption: 'Figure 13: Classic 5-process Banker\'s Algorithm snapshot verified in a SAFE STATE (P1 → P3 → P4 → P0 → P2).' }
    );
    slides.push(s);
  }

  // ==================== SLIDE 14: BANKER'S UNSAFE & VALIDATION ====================
  {
    const s = new SlideBuilder(14, TOTAL);
    s.addCleanTitle('Unsafe State & Input Validation');

    s.addSubHeading(SAFE_X, 1.88, SAFE_W, '12.1 Unsafe State Detection Scenario');
    s.addTextBox(SAFE_X, 2.14, SAFE_W, 0.62, [
      {
        text: 'To verify accurate deadlock risk detection, we tested a 3-process constrained snapshot (Available = [1, 0, 0]). Because every process\'s Need exceeds Work in resources B and C, the safety check ends with safeCount = 0 and flags an UNSAFE STATE.',
        size: 8.7, color: C.slate, lineHeight: 1.16,
      },
    ], { padX: 0.02, padY: 0 });

    s.addImageFit(
      'term_13_banker_unsafe.png',
      asset('term_13_banker_unsafe.png'),
      SAFE_X, 2.80, SAFE_W, 3.06,
      { caption: 'Figure 14: Banker\'s Algorithm detecting an UNSAFE STATE where no process can satisfy its Need.' }
    );

    s.addSubHeading(SAFE_X, 6.02, SAFE_W, '12.2 Implemented Input Validation & Edge-Case Guards');
    s.addTable(
      SAFE_X,
      6.30,
      SAFE_W,
      [1.55, 1.95, 2.20],
      ['Edge Case', 'Validation Rule in Code', 'System Behavior'],
      [
        ['Empty Process List', 'processCount == 0', 'Prompts "Add processes first."'],
        ['Invalid Process Input', 'at < 0 || bt <= 0 || pri < 0', 'Rejects & re-prompts process'],
        ['Bad Time Quantum', 'quantum <= 0', 'Prints error & returns to menu'],
        ['CPU Idle Intervals', 'chosen == -1', 'Inserts IDLE Gantt segment'],
        ['Invalid Banker Max', 'maximum[i][j] < alloc[i][j]', 'Aborts with error message'],
        ['Memory Bounds', 'blocks/reqs <= 0 or > 100', 'Prevents overflow safely'],
      ],
      { rowH: 0.29, headerH: 0.28, fontSize: 8.0, headerSize: 8.3, alignments: ['l', 'l', 'l'] }
    );
    slides.push(s);
  }

  // ==================== SLIDE 15: CONCLUSION & LEARNING OUTCOMES (NO REFERENCES) ====================
  {
    const s = new SlideBuilder(15, TOTAL);
    s.addCleanTitle('Conclusion & Learning Outcomes');

    s.addSubHeading(SAFE_X, 1.88, SAFE_W, '13.1 Conclusion');
    s.addCallout(
      SAFE_X, 2.18, SAFE_W, 1.46,
      'Complete Delivery of Core & Bonus Operating Systems Objectives',
      'Our C++ Interactive CPU Scheduling Simulator fulfills all requirements specified by Helwan National University\'s Operating Systems project. By unifying six CPU scheduling algorithms, proportional ASCII Gantt charts, exact WT/TAT analytics, Contiguous Memory Allocation (First, Best, Worst Fit), and Banker\'s Algorithm for Deadlock Avoidance, the simulator transforms theoretical OS algorithms into a clear, verifiable interactive tool.',
      { bg: C.ice, accent: C.navy }
    );

    s.addSubHeading(SAFE_X, 3.84, SAFE_W, '13.2 Key Learning Outcomes Achieved');
    s.addBullets(SAFE_X, 4.14, SAFE_W, 2.75, [
      { lead: 'Process Scheduling Mastery:', body: 'Hands-on comparison of non-preemptive vs. preemptive policies, starvation, convoy effect, and Round Robin quantum sizing.' },
      { lead: 'Gantt Chart & Metric Engineering:', body: 'Proportional ASCII timeline rendering with automatic segment merging, CPU IDLE intervals, and verified CT/WT/TAT formulas.' },
      { lead: 'Memory Management & Fragmentation:', body: 'Direct observation of how First Fit, Best Fit, and Worst Fit impact partition utilization and request rejection.' },
      { lead: 'Deadlock Avoidance Modeling:', body: 'Matrix-based safety checking (Allocation, Maximum, Need, Work) distinguishing Safe sequences from Unsafe states.' },
      { lead: 'Modular C++ System Design:', body: 'Clean functional architecture, defensive input validation, and formatted console reporting in standard C++17.' },
    ], { size: 9.2, spaceAfter: 5 });

    s.addSubHeading(SAFE_X, 7.06, SAFE_W, '13.3 Delivered Simulator Modules Summary');
    const summaryCards = [
      { title: 'Core CPU Scheduling', body: '6 Algorithms\nAdd / Display / Delete\nASCII Gantt + WT / TAT', accent: C.navy },
      { title: 'Bonus 1: Memory Fit', body: 'First Fit, Best Fit,\nWorst Fit Placement\nRemaining Space Table', accent: C.cyan },
      { title: 'Bonus 2: Deadlock', body: 'Banker\'s Safety Check\nNeed Matrix Output\nSafe & Unsafe States', accent: C.navy },
    ];
    const sw = (SAFE_W - 0.24) / 3;
    summaryCards.forEach((c, idx) => {
      const sx = SAFE_X + idx * (sw + 0.12);
      s.addRect(sx, 7.38, sw, 1.54, { fill: C.ice, border: C.border, borderPt: 0.75, rounded: true, radius: 8000 });
      s.addRect(sx, 7.38, sw, 0.30, { fill: c.accent });
      s.addTextBox(sx + 0.06, 7.40, sw - 0.12, 0.26, [
        { text: c.title, size: 8.8, bold: true, color: C.white, align: 'ctr' },
      ], { padX: 0, padY: 0, anchor: 'ctr' });
      s.addTextBox(sx + 0.08, 7.76, sw - 0.16, 1.08, [
        { text: c.body, size: 8.6, color: C.slate, align: 'ctr', lineHeight: 1.28 },
      ], { padX: 0, padY: 0, anchor: 'ctr' });
    });
    slides.push(s);
  }

  return slides;
}

function main() {
  console.log('[1/5] Loading verified simulator metrics...');
  const metrics = JSON.parse(fs.readFileSync(METRICS_PATH, 'utf8').replace(/^\uFEFF/, ''));

  console.log('[2/5] Extracting base A4 template package...');
  if (fs.existsSync(STAGE_DIR)) fs.rmSync(STAGE_DIR, { recursive: true, force: true });
  fs.mkdirSync(STAGE_DIR, { recursive: true });

  const extractPs = `
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::ExtractToDirectory('${TEMPLATE_PPTX.replace(/'/g, "''")}', '${STAGE_DIR.replace(/'/g, "''")}')
`;
  execFileSync('powershell.exe', ['-NoProfile', '-Command', extractPs]);

  const slidesDir = path.join(STAGE_DIR, 'ppt', 'slides');
  const slidesRelsDir = path.join(slidesDir, '_rels');
  fs.rmSync(slidesDir, { recursive: true, force: true });
  fs.mkdirSync(slidesRelsDir, { recursive: true });

  const mediaDir = path.join(STAGE_DIR, 'ppt', 'media');
  for (const f of fs.readdirSync(mediaDir)) {
    if (f !== 'image1.jpeg' && f !== 'image2.png') {
      fs.unlinkSync(path.join(mediaDir, f));
    }
  }

  for (const f of fs.readdirSync(ASSETS_DIR)) {
    if (f.endsWith('.png')) {
      fs.copyFileSync(path.join(ASSETS_DIR, f), path.join(mediaDir, f));
    }
  }

  // Upgrade theme1.xml to Segoe UI + Navy/Cyan palette
  const themePath = path.join(STAGE_DIR, 'ppt', 'theme', 'theme1.xml');
  let themeXml = fs.readFileSync(themePath, 'utf8');
  themeXml = themeXml
    .replace(/typeface="Calibri Light"/g, 'typeface="Segoe UI"')
    .replace(/typeface="Calibri"/g, 'typeface="Segoe UI"')
    .replace(/Copperplate Gothic Bold/g, 'Segoe UI')
    .replace(/val="4472C4"/g, 'val="003757"')
    .replace(/val="ED7D31"/g, 'val="45B0E1"');
  fs.writeFileSync(themePath, themeXml, 'utf8');

  const coreXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>Operating Systems Technical Report — Interactive CPU Scheduling Simulator</dc:title>
  <dc:subject>Operating Systems (Dr. Samar Ashraf)</dc:subject>
  <dc:creator>Mohamed Ashraf Mohamed, Youssef Mahmoud Ali, Youssef Mohamed Abdelfattah, Islam Othman Safaa, Mazen Ahmed Kamal</dc:creator>
  <cp:lastModifiedBy>Helwan National University OS Team</cp:lastModifiedBy>
  <cp:revision>2</cp:revision>
</cp:coreProperties>`;
  fs.writeFileSync(path.join(STAGE_DIR, 'docProps', 'core.xml'), coreXml, 'utf8');

  const appPath = path.join(STAGE_DIR, 'docProps', 'app.xml');
  if (fs.existsSync(appPath)) {
    let appXml = fs.readFileSync(appPath, 'utf8');
    appXml = appXml.replace(/<Slides>\d+<\/Slides>/, '<Slides>15</Slides>');
    fs.writeFileSync(appPath, appXml, 'utf8');
  }

  console.log('[3/5] Generating 15 A4 Portrait OOXML slides...');
  const slides = buildAllSlides(metrics);
  slides.forEach((slide, idx) => {
    const n = idx + 1;
    fs.writeFileSync(path.join(slidesDir, `slide${n}.xml`), slide.toXml(), 'utf8');
    fs.writeFileSync(path.join(slidesRelsDir, `slide${n}.xml.rels`), slide.toRelsXml(), 'utf8');
  });

  console.log('[4/5] Updating presentation.xml, relationships, and [Content_Types].xml...');
  const slideCount = slides.length;
  const sldIdLst = Array.from({ length: slideCount }, (_, i) =>
    `<p:sldId id="${256 + i}" r:id="rId${i + 2}"/>`
  ).join('');

  const presPath = path.join(STAGE_DIR, 'ppt', 'presentation.xml');
  let presXml = fs.readFileSync(presPath, 'utf8');
  presXml = presXml.replace(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/, `<p:sldIdLst>${sldIdLst}</p:sldIdLst>`);
  fs.writeFileSync(presPath, presXml, 'utf8');

  const presRels = [
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>`,
    ...Array.from({ length: slideCount }, (_, i) =>
      `<Relationship Id="rId${i + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i + 1}.xml"/>`
    ),
    `<Relationship Id="rId${slideCount + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>`,
    `<Relationship Id="rId${slideCount + 3}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" Target="viewProps.xml"/>`,
    `<Relationship Id="rId${slideCount + 4}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>`,
    `<Relationship Id="rId${slideCount + 5}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>`,
  ].join('');
  fs.writeFileSync(
    path.join(STAGE_DIR, 'ppt', '_rels', 'presentation.xml.rels'),
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${presRels}</Relationships>`,
    'utf8'
  );

  const ctPath = path.join(STAGE_DIR, '[Content_Types].xml');
  let ctXml = fs.readFileSync(ctPath, 'utf8');
  ctXml = ctXml.replace(/<Override PartName="\/ppt\/slides\/slide\d+\.xml"[^>]*\/>/g, '');
  const slideOverrides = Array.from({ length: slideCount }, (_, i) =>
    `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`
  ).join('');
  ctXml = ctXml.replace('</Types>', `${slideOverrides}</Types>`);
  fs.writeFileSync(ctPath, ctXml, 'utf8');

  console.log('[5/5] Packaging OS_Project_Report.pptx...');
  if (fs.existsSync(OUTPUT_PPTX)) fs.unlinkSync(OUTPUT_PPTX);
  const zipPs = `
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$src = '${STAGE_DIR.replace(/'/g, "''")}'
$dst = '${OUTPUT_PPTX.replace(/'/g, "''")}'
$zip = [System.IO.Compression.ZipFile]::Open($dst, [System.IO.Compression.ZipArchiveMode]::Create)
try {
  Get-ChildItem -Path $src -Recurse -File | ForEach-Object {
    $rel = $_.FullName.Substring($src.Length + 1).Replace('\\', '/')
    [void][System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $_.FullName, $rel, [System.IO.Compression.CompressionLevel]::Optimal)
  }
} finally {
  $zip.Dispose()
}
`;
  execFileSync('powershell.exe', ['-NoProfile', '-Command', zipPs]);

  const sizeKB = Math.round(fs.statSync(OUTPUT_PPTX).size / 1024);
  console.log(`Success! Built OS_Project_Report.pptx (${sizeKB} KB, ${slideCount} A4 Portrait slides).`);
}

main();
