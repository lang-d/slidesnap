/**
 * SlideSnap — Pure-JS Native OOXML PowerPoint (.pptx) Presentation Builder
 * Zero external dependencies. Produces strict 16:9 widescreen PresentationML .pptx archives
 * compatible with Microsoft PowerPoint, WPS Office, Google Slides, Keynote & LibreOffice.
 *
 * Slide canvas: 13.333" x 7.5" (12,192,000 x 6,858,000 EMU)
 */

import { buildZipBytes, xmlEscape } from "./zip_builder.js";
import { parseInlineRuns, stripMarkdownFormatting } from "./slide_parser.js";

const SLIDE_W = 12192000;
const SLIDE_H = 6858000;
const EMU = 914400; // 1 inch

export const THEMES = {
  navy: {
    id: "navy",
    label: "Executive Navy",
    pro: false,
    coverBg: "0F172A",
    coverAccent: "2563EB",
    coverText: "F8FAFC",
    coverSub: "93C5FD",
    bg: "F8FAFC",
    surface: "FFFFFF",
    border: "CBD5E1",
    title: "0F172A",
    text: "1E293B",
    muted: "64748B",
    accent: "2563EB",
    accentSoft: "DBEAFE",
    accent2: "F59E0B",
    codeBg: "0F172A",
    codeText: "E2E8F0",
    tableHead: "1E3A8A",
    tableAlt: "F1F5F9",
  },
  slate: {
    id: "slate",
    label: "Minimal Slate",
    pro: true,
    coverBg: "18181B",
    coverAccent: "6366F1",
    coverText: "FAFAFA",
    coverSub: "C7D2FE",
    bg: "FFFFFF",
    surface: "F4F4F5",
    border: "D4D4D8",
    title: "18181B",
    text: "27272A",
    muted: "71717A",
    accent: "4F46E5",
    accentSoft: "EEF2FF",
    accent2: "14B8A6",
    codeBg: "18181B",
    codeText: "E4E4E7",
    tableHead: "27272A",
    tableAlt: "F4F4F5",
  },
  editorial: {
    id: "editorial",
    label: "Warm Editorial",
    pro: true,
    coverBg: "1C1917",
    coverAccent: "D97706",
    coverText: "FAFAF9",
    coverSub: "FDE68A",
    bg: "FAF7F2",
    surface: "FFFFFF",
    border: "E7E5E4",
    title: "1C1917",
    text: "292524",
    muted: "78716C",
    accent: "B45309",
    accentSoft: "FEF3C7",
    accent2: "9A3412",
    codeBg: "292524",
    codeText: "F5F5F4",
    tableHead: "78350F",
    tableAlt: "F5F0E6",
  },
  emerald: {
    id: "emerald",
    label: "Emerald Tech",
    pro: true,
    coverBg: "064E3B",
    coverAccent: "10B981",
    coverText: "ECFDF5",
    coverSub: "A7F3D0",
    bg: "F2FBF8",
    surface: "FFFFFF",
    border: "A7F3D0",
    title: "064E3B",
    text: "0F2D25",
    muted: "475569",
    accent: "059669",
    accentSoft: "D1FAE5",
    accent2: "F59E0B",
    codeBg: "06281F",
    codeText: "D1FAE5",
    tableHead: "065F46",
    tableAlt: "ECFDF5",
  },
};

function makeFontXml(latin = "Calibri", ea = "Microsoft YaHei") {
  return `<a:latin typeface="${latin}"/><a:ea typeface="${ea}"/><a:cs typeface="${latin}"/>`;
}

function makeSolidFill(hex) {
  return `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
}

function makeRectShape(id, name, x, y, cx, cy, fillHex, strokeHex = null, prst = "rect", adj = null) {
  const geom = adj
    ? `<a:prstGeom prst="${prst}"><a:avLst>${adj}</a:avLst></a:prstGeom>`
    : `<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>`;
  const ln = strokeHex
    ? `<a:ln w="12700">${makeSolidFill(strokeHex)}</a:ln>`
    : `<a:ln><a:noFill/></a:ln>`;
  return `<p:sp>
  <p:nvSpPr><p:cNvPr id="${id}" name="${xmlEscape(name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
  <p:spPr><a:xfrm><a:off x="${Math.round(x)}" y="${Math.round(y)}"/><a:ext cx="${Math.round(cx)}" cy="${Math.round(cy)}"/></a:xfrm>${geom}${fillHex ? makeSolidFill(fillHex) : "<a:noFill/>"}${ln}</p:spPr>
  <p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>
</p:sp>`;
}

function makeRunXml(text, opts = {}) {
  const sz = Math.round((opts.sizePt || 18) * 100);
  const b = opts.bold ? ' b="1"' : "";
  const it = opts.italic ? ' i="1"' : "";
  const color = opts.color || "1E293B";
  const latin = opts.mono ? "Consolas" : (opts.latin || "Calibri");
  const ea = opts.mono ? "Microsoft YaHei" : (opts.ea || "Microsoft YaHei");
  return `<a:r><a:rPr lang="en-US" sz="${sz}"${b}${it} dirty="0">${makeSolidFill(color)}${makeFontXml(latin, ea)}</a:rPr><a:t>${xmlEscape(text)}</a:t></a:r>`;
}

function makeTextBox(id, name, x, y, cx, cy, paragraphsXml, opts = {}) {
  const anchor = opts.anchor || "t"; // t | ctr | b
  const lIns = opts.padX ?? 45720;
  const tIns = opts.padY ?? 22860;
  return `<p:sp>
  <p:nvSpPr><p:cNvPr id="${id}" name="${xmlEscape(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
  <p:spPr><a:xfrm><a:off x="${Math.round(x)}" y="${Math.round(y)}"/><a:ext cx="${Math.round(cx)}" cy="${Math.round(cy)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>
  <p:txBody>
    <a:bodyPr wrap="square" lIns="${lIns}" tIns="${tIns}" rIns="${lIns}" bIns="${tIns}" anchor="${anchor}"><a:normAutofit/></a:bodyPr>
    <a:lstStyle/>
    ${paragraphsXml}
  </p:txBody>
</p:sp>`;
}

function makeParagraph(runsXml, opts = {}) {
  const algn = opts.align || "l";
  const spaceAfter = opts.spaceAfterPt != null ? `<a:spcAft><a:spcPts val="${Math.round(opts.spaceAfterPt * 100)}"/></a:spcAft>` : "";
  const lineSpc = opts.linePct != null ? `<a:lnSpc><a:spcPct val="${Math.round(opts.linePct * 1000)}"/></a:lnSpc>` : "";
  const marL = opts.bullet ? ` marL="274320" indent="-182880"` : "";
  const bulletXml = opts.bullet
    ? `<a:buClr><a:srgbClr val="${opts.bulletColor || "2563EB"}"/></a:buClr><a:buChar char="▪"/>`
    : `<a:buNone/>`;
  return `<a:p><a:pPr algn="${algn}"${marL}>${lineSpc}${spaceAfter}${bulletXml}</a:pPr>${runsXml}<a:endParaRPr lang="en-US" sz="${Math.round((opts.endSizePt || 16) * 100)}"/></a:p>`;
}

function renderInlineBulletParagraph(raw, sizePt, theme) {
  const runs = parseInlineRuns(raw).map((r) =>
    makeRunXml(r.text, {
      sizePt: r.code ? Math.max(12, sizePt - 1) : sizePt,
      bold: r.bold,
      italic: r.italic,
      mono: r.code,
      color: r.code ? theme.accent : theme.text,
    })
  ).join("");
  return makeParagraph(runs, {
    bullet: true,
    bulletColor: theme.accent,
    spaceAfterPt: 11,
    linePct: 122,
    endSizePt: sizePt,
  });
}

function makeTableGraphic(id, x, y, cx, cy, rows, theme) {
  const maxCols = Math.max(...rows.map((r) => r.length), 1);
  const colW = Math.floor(cx / maxCols);
  const rowCount = rows.length;
  const rowH = Math.max(360000, Math.min(680000, Math.floor(cy / Math.max(rowCount, 1))));
  const totalH = rowH * rowCount;

  const gridCols = Array.from({ length: maxCols }, (_, ci) =>
    `<a:gridCol w="${ci === maxCols - 1 ? cx - colW * (maxCols - 1) : colW}"/>`
  ).join("");

  const trXmls = rows.map((row, ri) => {
    const isHdr = ri === 0;
    const bgHex = isHdr ? theme.tableHead : (ri % 2 === 0 ? theme.surface : theme.tableAlt);
    const fgHex = isHdr ? "FFFFFF" : theme.text;
    const fontSz = rowCount > 7 ? 12 : (maxCols > 5 ? 12 : 13.5);
    const tcs = Array.from({ length: maxCols }, (_, ci) => {
      const cellText = String(row[ci] ?? "");
      const runs = makeRunXml(cellText, { sizePt: fontSz, bold: isHdr, color: fgHex });
      return `<a:tc>
        <a:txBody><a:bodyPr wrap="square" anchor="ctr" lIns="91440" rIns="91440" tIns="45720" bIns="45720"/><a:lstStyle/>
          <a:p><a:pPr algn="l"><a:buNone/></a:pPr>${runs}<a:endParaRPr lang="en-US" sz="${Math.round(fontSz * 100)}"/></a:p>
        </a:txBody>
        <a:tcPr marL="91440" marR="91440" marT="45720" marB="45720" anchor="ctr">
          <a:lnL w="6350">${makeSolidFill(theme.border)}</a:lnL>
          <a:lnR w="6350">${makeSolidFill(theme.border)}</a:lnR>
          <a:lnT w="6350">${makeSolidFill(isHdr ? theme.tableHead : theme.border)}</a:lnT>
          <a:lnB w="${isHdr ? "19050" : "6350"}">${makeSolidFill(isHdr ? theme.accent2 : theme.border)}</a:lnB>
          ${makeSolidFill(bgHex)}
        </a:tcPr>
      </a:tc>`;
    }).join("");
    return `<a:tr h="${rowH}">${tcs}</a:tr>`;
  }).join("");

  return `<p:graphicFrame>
  <p:nvGraphicFramePr><p:cNvPr id="${id}" name="Table ${id}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>
  <p:xfrm><a:off x="${Math.round(x)}" y="${Math.round(y)}"/><a:ext cx="${Math.round(cx)}" cy="${Math.round(totalH)}"/></p:xfrm>
  <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
    <a:tbl>
      <a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr>
      <a:tblGrid>${gridCols}</a:tblGrid>
      ${trXmls}
    </a:tbl>
  </a:graphicData></a:graphic>
</p:graphicFrame>`;
}

function buildSlideXml(slide, slideIndex, totalSlides, deckTitle, theme) {
  let nextId = 2;
  const uid = () => nextId++;
  const shapes = [];
  const bgHex = (slide.layout === "cover" || slide.layout === "section") ? theme.coverBg : theme.bg;

  if (slide.layout === "cover") {
    // Sleek executive geometric accent blocks
    shapes.push(makeRectShape(uid(), "LeftAccent", 0, 0, 220000, SLIDE_H, theme.coverAccent));
    shapes.push(makeRectShape(uid(), "CornerBlock", SLIDE_W - 2600000, 0, 2600000, SLIDE_H, theme.accent, null, "rect"));
    shapes.push(makeRectShape(uid(), "GoldStripe", 960000, 2150000, 1280000, 72000, theme.accent2));
    shapes.push(makeRectShape(uid(), "AccentCircle", SLIDE_W - 1850000, 2350000, 1150000, 1150000, theme.accent2, null, "ellipse"));

    shapes.push(makeTextBox(uid(), "DeckTitle", 960000, 2400000, 8200000, 1900000,
      makeParagraph(makeRunXml(slide.title, { sizePt: slide.title.length > 38 ? 34 : 42, bold: true, color: theme.coverText }), { linePct: 112 }),
      { anchor: "t" }
    ));
    if (slide.subtitle) {
      shapes.push(makeTextBox(uid(), "DeckSubtitle", 960000, 4420000, 7900000, 1000000,
        makeParagraph(makeRunXml(slide.subtitle, { sizePt: 20, color: theme.coverSub }), { linePct: 128 }),
        { anchor: "t" }
      ));
    }
    shapes.push(makeTextBox(uid(), "DeckFooter", 960000, SLIDE_H - 760000, 6000000, 360000,
      makeParagraph(makeRunXml("Editable Presentation  ·  SlideSnap", { sizePt: 12, color: "CBD5E1" }))
    ));
  } else if (slide.layout === "section") {
    shapes.push(makeRectShape(uid(), "TopBand", 0, 0, SLIDE_W, 130000, theme.accent2));
    shapes.push(makeRectShape(uid(), "Rule", 1000000, 2900000, 1100000, 65000, theme.accent2));
    shapes.push(makeTextBox(uid(), "SectionTag", 1000000, 2420000, 4000000, 360000,
      makeParagraph(makeRunXml(`SECTION ${String(slideIndex + 1).padStart(2, "0")}`, { sizePt: 13, bold: true, color: theme.accent2 }))
    ));
    shapes.push(makeTextBox(uid(), "SectionTitle", 1000000, 3120000, 9800000, 1400000,
      makeParagraph(makeRunXml(slide.title, { sizePt: 38, bold: true, color: theme.coverText }), { linePct: 112 })
    ));
    if (slide.subtitle) {
      shapes.push(makeTextBox(uid(), "SectionSub", 1000000, 4560000, 9000000, 700000,
        makeParagraph(makeRunXml(slide.subtitle, { sizePt: 19, color: theme.coverSub }))
      ));
    }
  } else {
    // Standard content chrome: subtle top stripe, crisp title bar, footer + page #
    shapes.push(makeRectShape(uid(), "TopBar", 0, 0, SLIDE_W, 88000, theme.accent));
    shapes.push(makeRectShape(uid(), "TitleAccent", 720000, 430000, 90000, 560000, theme.accent2));
    shapes.push(makeTextBox(uid(), "SlideTitle", 910000, 380000, 10560000, 680000,
      makeParagraph(makeRunXml(slide.title, { sizePt: slide.title.length > 44 ? 24 : 28, bold: true, color: theme.title }), { linePct: 108 }),
      { anchor: "ctr" }
    ));
    if (slide.subtitle) {
      shapes.push(makeTextBox(uid(), "SlideSub", 910000, 1020000, 10560000, 380000,
        makeParagraph(makeRunXml(slide.subtitle, { sizePt: 14, color: theme.muted }))
      ));
    }
    shapes.push(makeRectShape(uid(), "HeaderLine", 720000, 1420000, SLIDE_W - 1440000, 16000, theme.border));

    const contentTop = slide.subtitle ? 1580000 : 1560000;
    const footerY = SLIDE_H - 520000;

    if (slide.layout === "kpi" && slide.kpis?.length) {
      const count = slide.kpis.length;
      const gap = 280000;
      const totalW = SLIDE_W - 1440000;
      const cardW = Math.floor((totalW - gap * (count - 1)) / count);
      const cardH = 2650000;
      const cardY = 2100000;

      slide.kpis.forEach((k, idx) => {
        const cx = 720000 + idx * (cardW + gap);
        shapes.push(makeRectShape(uid(), `KpiCard${idx}`, cx, cardY, cardW, cardH, theme.surface, theme.border, "roundRect", `<a:gd name="adj" fmla="val 6000"/>`));
        shapes.push(makeRectShape(uid(), `KpiTop${idx}`, cx, cardY, cardW, 88000, idx % 2 === 0 ? theme.accent : theme.accent2));
        shapes.push(makeTextBox(uid(), `KpiVal${idx}`, cx + 160000, cardY + 580000, cardW - 320000, 900000,
          makeParagraph(makeRunXml(k.value, { sizePt: k.value.length > 7 ? 32 : 40, bold: true, color: theme.accent }), { align: "ctr" }),
          { anchor: "ctr" }
        ));
        shapes.push(makeTextBox(uid(), `KpiLbl${idx}`, cx + 180000, cardY + 1500000, cardW - 360000, 860000,
          makeParagraph(makeRunXml(k.label, { sizePt: 15, color: theme.text }), { align: "ctr", linePct: 120 }),
          { anchor: "t" }
        ));
      });
    } else if (slide.layout === "table" && slide.table?.length) {
      let tableTop = contentTop + 40000;
      if (slide.bullets?.length) {
        const noteCard = slide.bullets.map((b) => renderInlineBulletParagraph(b, 14, theme)).join("");
        shapes.push(makeTextBox(uid(), "TableIntro", 720000, tableTop, SLIDE_W - 1440000, 740000, noteCard));
        tableTop += 840000;
      }
      const availH = footerY - tableTop - 220000;
      shapes.push(makeTableGraphic(uid(), 720000, tableTop, SLIDE_W - 1440000, availH, slide.table, theme));
    } else if (slide.layout === "code" && slide.codeBlock?.code) {
      let codeTop = contentTop + 60000;
      if (slide.bullets?.length) {
        const ps = slide.bullets.slice(0, 3).map((b) => renderInlineBulletParagraph(b, 15, theme)).join("");
        shapes.push(makeTextBox(uid(), "CodeLead", 720000, codeTop, SLIDE_W - 1440000, 1080000, ps));
        codeTop += 1180000;
      }
      const codeH = Math.max(1800000, footerY - codeTop - 240000);
      shapes.push(makeRectShape(uid(), "CodeBox", 720000, codeTop, SLIDE_W - 1440000, codeH, theme.codeBg, theme.accent, "roundRect", `<a:gd name="adj" fmla="val 3000"/>`));
      if (slide.codeBlock.lang) {
        shapes.push(makeRectShape(uid(), "LangBadge", 920000, codeTop - 160000, 1380000, 320000, theme.accent2, null, "roundRect", `<a:gd name="adj" fmla="val 20000"/>`));
        shapes.push(makeTextBox(uid(), "LangText", 920000, codeTop - 160000, 1380000, 320000,
          makeParagraph(makeRunXml(slide.codeBlock.lang.toUpperCase(), { sizePt: 11, bold: true, color: "FFFFFF" }), { align: "ctr" }),
          { anchor: "ctr" }
        ));
      }
      const codeLines = slide.codeBlock.code.split("\n").slice(0, 16);
      const codeParas = codeLines.map((ln) =>
        makeParagraph(makeRunXml(ln || " ", { sizePt: codeLines.length > 11 ? 12 : 14, mono: true, color: theme.codeText }), { linePct: 116 })
      ).join("");
      shapes.push(makeTextBox(uid(), "CodeText", 960000, codeTop + 260000, SLIDE_W - 1920000, codeH - 400000, codeParas));
    } else if (slide.layout === "two_col" && slide.bullets?.length >= 4) {
      const mid = Math.ceil(slide.bullets.length / 2);
      const left = slide.bullets.slice(0, mid);
      const right = slide.bullets.slice(mid);
      const colW = Math.floor((SLIDE_W - 1440000 - 380000) / 2);
      const cardH = footerY - contentTop - 320000;

      [[left, 720000], [right, 720000 + colW + 380000]].forEach(([items, lx], ci) => {
        shapes.push(makeRectShape(uid(), `ColBg${ci}`, lx, contentTop + 80000, colW, cardH, theme.surface, theme.border, "roundRect", `<a:gd name="adj" fmla="val 4000"/>`));
        shapes.push(makeRectShape(uid(), `ColTop${ci}`, lx, contentTop + 80000, colW, 64000, ci === 0 ? theme.accent : theme.accent2));
        const ps = items.map((b) => renderInlineBulletParagraph(b, 18, theme)).join("");
        shapes.push(makeTextBox(uid(), `ColText${ci}`, lx + 260000, contentTop + 340000, colW - 520000, cardH - 420000, ps));
      });
    } else {
      // Crisp Bullets Card (+ optional Callout Quote)
      const hasQuote = Boolean(slide.quote);
      const boxH = hasQuote ? footerY - contentTop - 1250000 : footerY - contentTop - 280000;
      const bodySz = slide.bullets.length <= 3 ? 22 : (slide.bullets.length <= 5 ? 19 : 17);
      if (slide.bullets.length) {
        shapes.push(makeRectShape(uid(), "ContentCard", 720000, contentTop + 60000, SLIDE_W - 1440000, boxH, theme.surface, theme.border, "roundRect", `<a:gd name="adj" fmla="val 3000"/>`));
        const ps = slide.bullets.map((b) => renderInlineBulletParagraph(b, bodySz, theme)).join("");
        shapes.push(makeTextBox(uid(), "BulletBox", 1040000, contentTop + 280000, SLIDE_W - 2080000, boxH - 400000, ps));
      }
      if (hasQuote) {
        const qy = contentTop + boxH + 220000;
        shapes.push(makeRectShape(uid(), "QuoteBg", 720000, qy, SLIDE_W - 1440000, 820000, theme.accentSoft, null, "roundRect", `<a:gd name="adj" fmla="val 6000"/>`));
        shapes.push(makeRectShape(uid(), "QuoteBar", 720000, qy, 90000, 820000, theme.accent));
        shapes.push(makeTextBox(uid(), "QuoteText", 980000, qy + 80000, SLIDE_W - 1860000, 660000,
          makeParagraph(makeRunXml(slide.quote, { sizePt: 15, italic: true, bold: true, color: theme.title }), { linePct: 120 }),
          { anchor: "ctr" }
        ));
      }
    }

    // Footer bar
    shapes.push(makeRectShape(uid(), "FooterRule", 720000, footerY, SLIDE_W - 1440000, 10000, theme.border));
    shapes.push(makeTextBox(uid(), "FooterDeck", 720000, footerY + 55000, 8500000, 320000,
      makeParagraph(makeRunXml(stripMarkdownFormatting(deckTitle).slice(0, 72), { sizePt: 10.5, color: theme.muted }))
    ));
    shapes.push(makeTextBox(uid(), "FooterNum", SLIDE_W - 2100000, footerY + 55000, 1380000, 320000,
      makeParagraph(makeRunXml(`${String(slideIndex + 1).padStart(2, "0")} / ${String(totalSlides).padStart(2, "0")}`, { sizePt: 10.5, bold: true, color: theme.accent }), { align: "r" })
    ));
  }

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgPr>${makeSolidFill(bgHex)}<a:effectLst/></p:bgPr></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      ${shapes.join("\n")}
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>`;
}

function buildNotesSlideXml(notesText, slideNum) {
  const paras = String(notesText || "").split("\n").map((ln) =>
    makeParagraph(makeRunXml(ln, { sizePt: 12, color: "1E293B" }), { spaceAfterPt: 6 })
  ).join("");
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
        <p:txBody><a:bodyPr/><a:lstStyle/>${paras}</p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="4" name="Slide Number Placeholder 3"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldNum" sz="quarter" idx="10"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:fld id="{11111111-2222-3333-4444-555555555555}" type="slidenum"><a:rPr lang="en-US"/><a:t>${slideNum}</a:t></a:fld><a:endParaRPr lang="en-US"/></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:notes>`;
}

function buildThemeXml(theme) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="SlideSnap ${xmlEscape(theme.label)}">
  <a:themeElements>
    <a:clrScheme name="SlideSnap">
      <a:dk1><a:srgbClr val="${theme.title}"/></a:dk1>
      <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="${theme.coverBg}"/></a:dk2>
      <a:lt2><a:srgbClr val="${theme.bg}"/></a:lt2>
      <a:accent1><a:srgbClr val="${theme.accent}"/></a:accent1>
      <a:accent2><a:srgbClr val="${theme.accent2}"/></a:accent2>
      <a:accent3><a:srgbClr val="0D9488"/></a:accent3>
      <a:accent4><a:srgbClr val="7C3AED"/></a:accent4>
      <a:accent5><a:srgbClr val="DC2626"/></a:accent5>
      <a:accent6><a:srgbClr val="64748B"/></a:accent6>
      <a:hlink><a:srgbClr val="${theme.accent}"/></a:hlink>
      <a:folHlink><a:srgbClr val="${theme.muted}"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="SlideSnap">
      <a:majorFont><a:latin typeface="Calibri"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface="Calibri"/></a:majorFont>
      <a:minorFont><a:latin typeface="Calibri"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface="Calibri"/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="SlideSnap">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>`;
}

/**
 * Assemble a complete, valid OOXML PowerPoint (.pptx) binary Uint8Array.
 * @param {{title: string, subtitle?: string, slides: Array<Object>}} deck
 * @param {{themeId?: string, includeNotes?: boolean}} options
 */
export function buildPptxBytes(deck, options = {}) {
  const theme = THEMES[options.themeId] || THEMES.navy;
  const includeNotes = options.includeNotes !== false;
  const activeSlides = (deck?.slides || []).filter((s) => s.selected !== false);
  const slides = activeSlides.length ? activeSlides : [{
    layout: "cover",
    title: deck?.title || "SlideSnap Presentation",
    subtitle: deck?.subtitle || "Created locally",
    bullets: [],
    notes: "",
  }];
  const deckTitle = deck?.title || slides[0].title || "SlideSnap Presentation";

  const hasNotes = includeNotes && slides.some((s) => s.notes && String(s.notes).trim());
  const nowIso = new Date().toISOString().replace(/\.\d{3}Z$/, "Z");

  const entries = [];

  // Slide Master & Layout & Theme
  const slideMasterXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
  <p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles>
</p:sldMaster>`;

  const slideMasterRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>`;

  const slideLayoutXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">
  <p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>`;

  const slideLayoutRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>`;

  // Individual Slides & optional Notes Slides
  const contentTypeOverrides = [
    `<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>`,
    `<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>`,
    `<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>`,
    `<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>`,
    `<Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>`,
    `<Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>`,
    `<Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>`,
    `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>`,
    `<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>`,
  ];

  const notesMasterXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notesMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:notesStyle/>
</p:notesMaster>`;

  const notesMasterRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>`;

  const presRels = [
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>`,
    `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>`,
    `<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>`,
    `<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" Target="viewProps.xml"/>`,
    `<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>`,
  ];
  let nextPresRid = 6;
  if (hasNotes) {
    presRels.push(`<Relationship Id="rId${nextPresRid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster" Target="notesMasters/notesMaster1.xml"/>`);
    nextPresRid++;
    contentTypeOverrides.push(`<Override PartName="/ppt/notesMasters/notesMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"/>`);
    entries.push({ name: "ppt/notesMasters/notesMaster1.xml", content: notesMasterXml });
    entries.push({ name: "ppt/notesMasters/_rels/notesMaster1.xml.rels", content: notesMasterRels });
  }

  const sldIdLst = [];
  let noteCounter = 0;

  slides.forEach((slide, idx) => {
    const slideNum = idx + 1;
    const rid = `rId${nextPresRid++}`;
    sldIdLst.push(`<p:sldId id="${256 + idx}" r:id="${rid}"/>`);
    presRels.push(`<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${slideNum}.xml"/>`);
    contentTypeOverrides.push(`<Override PartName="/ppt/slides/slide${slideNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`);

    entries.push({
      name: `ppt/slides/slide${slideNum}.xml`,
      content: buildSlideXml(slide, idx, slides.length, deckTitle, theme),
    });

    const slideRelItems = [
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>`,
    ];

    if (includeNotes && slide.notes && String(slide.notes).trim()) {
      noteCounter++;
      const notePath = `ppt/notesSlides/notesSlide${noteCounter}.xml`;
      slideRelItems.push(`<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide${noteCounter}.xml"/>`);
      contentTypeOverrides.push(`<Override PartName="/${notePath}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>`);
      entries.push({ name: notePath, content: buildNotesSlideXml(slide.notes, slideNum) });
      entries.push({
        name: `ppt/notesSlides/_rels/notesSlide${noteCounter}.xml.rels`,
        content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster" Target="../notesMasters/notesMaster1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide${slideNum}.xml"/>
</Relationships>`,
      });
    }

    entries.push({
      name: `ppt/slides/_rels/slide${slideNum}.xml.rels`,
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${slideRelItems.join("")}</Relationships>`,
    });
  });

  const presentationXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" saveSubsetFonts="1">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  ${hasNotes ? `<p:notesMasterIdLst><p:notesMasterId r:id="rId6"/></p:notesMasterIdLst>` : ""}
  <p:sldIdLst>${sldIdLst.join("")}</p:sldIdLst>
  <p:sldSz cx="${SLIDE_W}" cy="${SLIDE_H}" type="screen16x9"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`;

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  ${contentTypeOverrides.join("\n  ")}
</Types>`;

  const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>`;

  const coreXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>${xmlEscape(deckTitle)}</dc:title>
  <dc:creator>SlideSnap</dc:creator>
  <dcterms:created xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:modified>
</cp:coreProperties>`;

  const appXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>SlideSnap</Application>
  <PresentationFormat>Widescreen</PresentationFormat>
  <Slides>${slides.length}</Slides>
  <Notes>${noteCounter}</Notes>
</Properties>`;

  const presPropsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentationPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>`;
  const viewPropsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:viewPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>`;
  const tableStylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`;

  entries.unshift(
    { name: "[Content_Types].xml", content: contentTypesXml },
    { name: "_rels/.rels", content: rootRelsXml },
    { name: "docProps/core.xml", content: coreXml },
    { name: "docProps/app.xml", content: appXml },
    { name: "ppt/presentation.xml", content: presentationXml },
    { name: "ppt/_rels/presentation.xml.rels", content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${presRels.join("")}</Relationships>` },
    { name: "ppt/presProps.xml", content: presPropsXml },
    { name: "ppt/viewProps.xml", content: viewPropsXml },
    { name: "ppt/tableStyles.xml", content: tableStylesXml },
    { name: "ppt/theme/theme1.xml", content: buildThemeXml(theme) },
    { name: "ppt/slideMasters/slideMaster1.xml", content: slideMasterXml },
    { name: "ppt/slideMasters/_rels/slideMaster1.xml.rels", content: slideMasterRels },
    { name: "ppt/slideLayouts/slideLayout1.xml", content: slideLayoutXml },
    { name: "ppt/slideLayouts/_rels/slideLayout1.xml.rels", content: slideLayoutRels }
  );

  return buildZipBytes(entries);
}
