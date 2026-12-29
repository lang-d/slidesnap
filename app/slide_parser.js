/**
 * SlideSnap — AI Chat / Markdown to Structured Presentation Deck Parser
 * Handles:
 * - Explicit "---" slide breaks, Markdown headings (#/##/###), "Slide N:" / "第N页：" markers
 * - Bullet lists (with bold/inline code), Markdown tables, fenced code blocks, blockquotes
 * - Speaker Notes extraction ("Notes:", "Speaker Notes:", "备注：", "演讲备注：")
 * - Smart KPI card detection (e.g. "+42% | YoY Revenue Growth")
 * - Automatic overflow pagination so slide content never runs off the canvas
 * - LaTeX math prettifier to clean editable Unicode math inside PowerPoint text runs
 */

const GREEK = {
  alpha: "α", beta: "β", gamma: "γ", delta: "δ", epsilon: "ε", theta: "θ",
  lambda: "λ", mu: "μ", pi: "π", sigma: "σ", tau: "τ", phi: "φ", omega: "ω",
  Delta: "Δ", Sigma: "Σ", Omega: "Ω", Lambda: "Λ", Pi: "Π",
  times: "×", cdot: "·", div: "÷", pm: "±", le: "≤", leq: "≤", ge: "≥", geq: "≥",
  ne: "≠", neq: "≠", approx: "≈", equiv: "≡", to: "→", rightarrow: "→",
  Rightarrow: "⇒", leftarrow: "←", infty: "∞", sum: "∑", prod: "∏", int: "∫",
  partial: "∂", in: "∈", subset: "⊂", forall: "∀", exists: "∃",
};

const SUPERS = { "0": "⁰", "1": "¹", "2": "²", "3": "³", "4": "⁴", "5": "⁵", "6": "⁶", "7": "⁷", "8": "⁸", "9": "⁹", "+": "⁺", "-": "⁻", "n": "ⁿ" };

export function prettifyLatex(latex = "") {
  let s = String(latex).trim();
  s = s.replace(/\\frac\{([^{}]+)\}\{([^{}]+)\}/g, "($1 / $2)");
  s = s.replace(/\\sqrt\{([^{}]+)\}/g, "√($1)");
  s = s.replace(/\\text\{([^{}]+)\}/g, "$1");
  s = s.replace(/\\mathrm\{([^{}]+)\}/g, "$1");
  s = s.replace(/\\mathbf\{([^{}]+)\}/g, "$1");
  s = s.replace(/\\left|\\right/g, "");
  s = s.replace(/\\([a-zA-Z]+)/g, (_, cmd) => GREEK[cmd] ?? cmd);
  s = s.replace(/\^\{([0-9+\-n]+)\}/g, (_, exp) => [...exp].map((c) => SUPERS[c] || c).join(""));
  s = s.replace(/\^([0-9n])/g, (_, ch) => SUPERS[ch] || `^${ch}`);
  s = s.replace(/[{}]/g, "");
  return s.replace(/\s+/g, " ").trim();
}

export function cleanInlineText(text = "") {
  return String(text)
    .replace(/\$\$([\s\S]+?)\$\$/g, (_, m) => prettifyLatex(m))
    .replace(/\\\((.+?)\\\)/g, (_, m) => prettifyLatex(m))
    .replace(/\$([^$\n]+?)\$/g, (_, m) => prettifyLatex(m))
    .replace(/\[([^\]]+)\]\((https?:\/\/[^)]+)\)/g, "$1")
    .trim();
}

/**
 * Parse inline markdown (**bold**, *italic*, `code`, $math$) into styled runs.
 */
export function parseInlineRuns(raw = "") {
  const s = cleanInlineText(raw);
  if (!s) return [{ text: "" }];
  const runs = [];
  const regex = /(\*\*([^*]+)\*\*|__([^_]+)__|`([^`]+)`|\*([^*]+)\*)/g;
  let last = 0;
  let m;
  while ((m = regex.exec(s)) !== null) {
    if (m.index > last) {
      runs.push({ text: s.slice(last, m.index) });
    }
    if (m[2] !== undefined || m[3] !== undefined) {
      runs.push({ text: m[2] ?? m[3], bold: true });
    } else if (m[4] !== undefined) {
      runs.push({ text: m[4], code: true });
    } else if (m[5] !== undefined) {
      runs.push({ text: m[5], italic: true });
    }
    last = regex.lastIndex;
  }
  if (last < s.length) runs.push({ text: s.slice(last) });
  return runs.length ? runs : [{ text: s }];
}

export function stripMarkdownFormatting(raw = "") {
  return parseInlineRuns(raw).map((r) => r.text).join("").trim();
}

function normalizeSlideMarkerHeading(line) {
  const trimmed = line.trim();
  // Match "Slide 1: Title", "**Slide 2 — Title**", "第 3 页：标题"
  const en = trimmed.match(/^(?:#{1,6}\s+)?(?:\*\*)?(?:Slide|Page)\s+\d+\s*[:\-–—.]\s*(.+?)(?:\*\*)?$/i);
  if (en) return en[1].trim();
  const zh = trimmed.match(/^(?:#{1,6}\s+)?(?:\*\*)?第\s*\d+\s*[页张幕]\s*[:\-–—.\s]\s*(.+?)(?:\*\*)?$/);
  if (zh) return zh[1].trim();
  return null;
}

function parseKpiLine(text) {
  const plain = stripMarkdownFormatting(text);
  // Match "+42%: Revenue growth" or "$1.2M — Annual recurring revenue"
  const m = plain.match(/^([+\-$¥€£]?\d+(?:[.,]\d+)?\s*(?:%|x|X|K|M|B|ms|s|万|亿|倍|天|小时|人|家)?)\s*[:\-–—|]\s*(.{2,64})$/);
  if (m) return { value: m[1].trim(), label: m[2].trim() };
  return null;
}

function chunkBullets(bullets, maxItems = 6, maxChars = 480) {
  if (bullets.length <= maxItems) {
    const totalChars = bullets.reduce((s, b) => s + stripMarkdownFormatting(b).length, 0);
    if (totalChars <= maxChars) return [bullets];
  }
  const chunks = [];
  let cur = [];
  let curChars = 0;
  for (const b of bullets) {
    const len = stripMarkdownFormatting(b).length;
    if (cur.length && (cur.length >= maxItems || curChars + len > maxChars)) {
      chunks.push(cur);
      cur = [];
      curChars = 0;
    }
    cur.push(b);
    curChars += len;
  }
  if (cur.length) chunks.push(cur);
  return chunks;
}

/**
 * Parse a Markdown/AI-outline string into an array of structured slides.
 * @param {string} markdown
 * @param {{deckTitle?: string, subtitle?: string, includeNotes?: boolean}} opts
 * @returns {{title: string, subtitle: string, slides: Array<Object>}}
 */
export function parseMarkdownToDeck(markdown = "", opts = {}) {
  const normalized = String(markdown || "").replace(/\r\n/g, "\n").trim();
  if (!normalized) {
    return {
      title: opts.deckTitle || "Untitled Presentation",
      subtitle: opts.subtitle || "Created with SlideSnap",
      slides: [{ id: "s_1", selected: true, layout: "cover", title: opts.deckTitle || "Untitled Presentation", subtitle: opts.subtitle || "Created with SlideSnap", bullets: [], table: null, codeBlock: null, kpis: [], notes: "" }],
    };
  }

  const lines = normalized.split("\n");
  const hasExplicitBreaks = lines.some((l) => /^\s*---+\s*$/.test(l));
  const hasH2 = lines.some((l) => /^##\s+/.test(l));
  const hasSlideMarkers = lines.some((l) => normalizeSlideMarkerHeading(l) !== null);

  // Split into raw slide sections
  const rawSections = [];
  let curLines = [];
  const flushSection = () => {
    if (curLines.some((l) => l.trim())) rawSections.push(curLines);
    curLines = [];
  };

  let inFence = false;
  for (const line of lines) {
    if (/^\s*```/.test(line)) {
      inFence = !inFence;
      curLines.push(line);
      continue;
    }
    if (!inFence) {
      if (hasExplicitBreaks && /^\s*---+\s*$/.test(line)) {
        flushSection();
        continue;
      }
      if (!hasExplicitBreaks) {
        if (hasSlideMarkers && normalizeSlideMarkerHeading(line) !== null) {
          flushSection();
          curLines.push(line);
          continue;
        }
        if (/^#\s+/.test(line) || (hasH2 && /^##\s+/.test(line)) || (!hasH2 && !hasSlideMarkers && /^###\s+/.test(line))) {
          flushSection();
          curLines.push(line);
          continue;
        }
      }
    }
    curLines.push(line);
  }
  flushSection();

  let deckTitle = opts.deckTitle || "";
  let deckSubtitle = opts.subtitle || "";
  const slides = [];

  for (let sIdx = 0; sIdx < rawSections.length; sIdx++) {
    const secLines = rawSections[sIdx];
    let title = "";
    let subtitle = "";
    const bullets = [];
    const notes = [];
    let table = null;
    let codeBlock = null;
    let quote = "";
    let i = 0;
    let capturingNotes = false;

    while (i < secLines.length) {
      const ln = secLines[i];
      const trimmed = ln.trim();
      if (!trimmed) { i++; continue; }

      // Speaker notes marker
      const noteMatch = trimmed.match(/^(?:\*\*)?(?:Speaker\s*Notes?|Presenter\s*Notes?|Notes?|演讲备注|备注|讲稿)(?:\*\*)?\s*[:：]\s*(.*)$/i);
      if (noteMatch) {
        capturingNotes = true;
        if (noteMatch[1]) notes.push(stripMarkdownFormatting(noteMatch[1]));
        i++;
        continue;
      }
      if (capturingNotes && !/^(#{1,6}\s|```|\|)/.test(trimmed)) {
        notes.push(stripMarkdownFormatting(trimmed.replace(/^[-*]\s+/, "")));
        i++;
        continue;
      }
      capturingNotes = false;

      // Fenced code block
      if (trimmed.startsWith("```")) {
        const lang = trimmed.slice(3).trim();
        const codeLines = [];
        i++;
        while (i < secLines.length && !secLines[i].trim().startsWith("```")) {
          codeLines.push(secLines[i]);
          i++;
        }
        if (i < secLines.length) i++;
        if (codeLines.length) codeBlock = { lang, code: codeLines.join("\n") };
        continue;
      }

      // Slide marker heading (Slide 1: ...)
      const markerTitle = normalizeSlideMarkerHeading(trimmed);
      if (markerTitle && !title) {
        title = cleanInlineText(markerTitle);
        i++;
        continue;
      }

      // Headings
      const hm = trimmed.match(/^(#{1,6})\s+(.+)$/);
      if (hm) {
        const level = hm[1].length;
        const hText = stripMarkdownFormatting(hm[2]);
        if (!title) {
          title = hText;
          if (level === 1 && !deckTitle) deckTitle = hText;
        } else if (!subtitle && level >= 2) {
          subtitle = hText;
        } else {
          bullets.push(`**${hText}**`);
        }
        i++;
        continue;
      }

      // Markdown table
      if (trimmed.includes("|") && i + 1 < secLines.length && /^\s*\|?[\s:-]+\|[\s|:-]*$/.test(secLines[i + 1])) {
        const parseRow = (rowStr) =>
          rowStr
            .trim()
            .replace(/^\|/, "")
            .replace(/\|$/, "")
            .split("|")
            .map((c) => stripMarkdownFormatting(c.trim()));
        const rows = [parseRow(trimmed)];
        i += 2;
        while (i < secLines.length && secLines[i].includes("|") && secLines[i].trim()) {
          rows.push(parseRow(secLines[i]));
          i++;
        }
        if (rows.length >= 2) table = rows;
        continue;
      }

      // Display math $$...$$
      if (trimmed.startsWith("$$")) {
        const single = trimmed.match(/^\$\$(.+)\$\$$/);
        if (single) {
          bullets.push(prettifyLatex(single[1]));
          i++;
          continue;
        }
        const mLines = [];
        i++;
        while (i < secLines.length && !secLines[i].trim().startsWith("$$")) {
          mLines.push(secLines[i]);
          i++;
        }
        if (i < secLines.length) i++;
        if (mLines.length) bullets.push(prettifyLatex(mLines.join(" ")));
        continue;
      }

      // Blockquote (highlight callout or speaker note hint)
      if (trimmed.startsWith(">")) {
        const q = stripMarkdownFormatting(trimmed.replace(/^>\s?/, ""));
        if (q) quote = quote ? `${quote} ${q}` : q;
        i++;
        continue;
      }

      // Bullet / numbered list
      if (/^[-*•]\s+/.test(trimmed) || /^\d+[.)]\s+/.test(trimmed)) {
        const item = trimmed.replace(/^([-*•]|\d+[.)])\s+/, "").trim();
        if (item) bullets.push(item);
        i++;
        continue;
      }

      // Plain line
      if (!title && sIdx === 0) {
        title = stripMarkdownFormatting(trimmed).slice(0, 90);
      } else if (title && !subtitle && !bullets.length && !table && !codeBlock && trimmed.length <= 96) {
        subtitle = stripMarkdownFormatting(trimmed);
      } else {
        bullets.push(trimmed);
      }
      i++;
    }

    if (!title) title = sIdx === 0 ? (deckTitle || "Presentation") : `Slide ${slides.length + 1}`;
    if (sIdx === 0) {
      if (!deckTitle) deckTitle = title;
      if (!deckSubtitle && subtitle) deckSubtitle = subtitle;
    }

    const noteText = notes.join("\n").trim();

    // Detect layout intelligently
    const isCover = sIdx === 0 && !table && !codeBlock && bullets.length <= 2;
    if (isCover) {
      slides.push({
        id: `s_${slides.length + 1}`,
        selected: true,
        layout: "cover",
        title: deckTitle || title,
        subtitle: subtitle || bullets.map(stripMarkdownFormatting).join(" · ") || opts.subtitle || "Editable PowerPoint generated locally by SlideSnap",
        bullets: [],
        table: null,
        codeBlock: null,
        kpis: [],
        quote,
        notes: noteText,
      });
      continue;
    }

    // Table slide
    if (table) {
      slides.push({
        id: `s_${slides.length + 1}`,
        selected: true,
        layout: "table",
        title,
        subtitle,
        bullets: bullets.slice(0, 3),
        table,
        codeBlock: null,
        kpis: [],
        quote,
        notes: noteText,
      });
      continue;
    }

    // Code slide
    if (codeBlock) {
      slides.push({
        id: `s_${slides.length + 1}`,
        selected: true,
        layout: "code",
        title,
        subtitle,
        bullets: bullets.slice(0, 4),
        table: null,
        codeBlock,
        kpis: [],
        quote,
        notes: noteText,
      });
      continue;
    }

    // KPI metric cards slide (3-4 structured numeric highlights)
    const parsedKpis = bullets.map(parseKpiLine).filter(Boolean);
    if (parsedKpis.length >= 2 && parsedKpis.length <= 4 && parsedKpis.length === bullets.length) {
      slides.push({
        id: `s_${slides.length + 1}`,
        selected: true,
        layout: "kpi",
        title,
        subtitle,
        bullets: [],
        table: null,
        codeBlock: null,
        kpis: parsedKpis,
        quote,
        notes: noteText,
      });
      continue;
    }

    // Section divider (no bullets, short title)
    if (!bullets.length && !quote) {
      slides.push({
        id: `s_${slides.length + 1}`,
        selected: true,
        layout: "section",
        title,
        subtitle: subtitle || "",
        bullets: [],
        table: null,
        codeBlock: null,
        kpis: [],
        quote: "",
        notes: noteText,
      });
      continue;
    }

    // Paginate long bullet lists into clean continuation slides
    const chunks = chunkBullets(bullets, 6, 480);
    chunks.forEach((chunk, ci) => {
      const useTwoCol = chunks.length === 1 && chunk.length === 6 && !quote;
      slides.push({
        id: `s_${slides.length + 1}`,
        selected: true,
        layout: useTwoCol ? "two_col" : "bullets",
        title: ci === 0 ? title : `${title} (${ci + 1}/${chunks.length})`,
        subtitle: ci === 0 ? subtitle : "",
        bullets: chunk,
        table: null,
        codeBlock: null,
        kpis: [],
        quote: ci === 0 ? quote : "",
        notes: ci === 0 ? noteText : "",
      });
    });
  }

  // Ensure slide 1 is a crisp Cover Slide if the user pasted raw content starting with bullet sections
  if (slides.length && slides[0].layout !== "cover") {
    slides.unshift({
      id: "s_cover",
      selected: true,
      layout: "cover",
      title: deckTitle || slides[0].title || "Presentation Deck",
      subtitle: opts.subtitle || deckSubtitle || "Generated locally from AI chat & Markdown",
      bullets: [],
      table: null,
      codeBlock: null,
      kpis: [],
      quote: "",
      notes: "",
    });
  }

  // Re-assign clean sequential IDs
  slides.forEach((s, idx) => { s.id = `s_${idx + 1}`; });

  return {
    title: deckTitle || slides[0]?.title || "SlideSnap Presentation",
    subtitle: deckSubtitle || "Editable PowerPoint Deck",
    slides,
  };
}

export function deckToMarkdown(deck) {
  const parts = [];
  for (const s of deck.slides || []) {
    const out = [];
    if (s.layout === "cover") {
      out.push(`# ${s.title}`);
      if (s.subtitle) out.push(s.subtitle);
    } else {
      out.push(`## ${s.title}`);
      if (s.subtitle) out.push(s.subtitle);
      if (s.kpis?.length) {
        for (const k of s.kpis) out.push(`- **${k.value}**: ${k.label}`);
      }
      if (s.bullets?.length) {
        for (const b of s.bullets) out.push(`- ${b}`);
      }
      if (s.table?.length) {
        const hdr = s.table[0];
        out.push(`| ${hdr.join(" | ")} |`);
        out.push(`| ${hdr.map(() => "---").join(" | ")} |`);
        for (let r = 1; r < s.table.length; r++) out.push(`| ${s.table[r].join(" | ")} |`);
      }
      if (s.codeBlock?.code) {
        out.push("```" + (s.codeBlock.lang || ""));
        out.push(s.codeBlock.code);
        out.push("```");
      }
      if (s.quote) out.push(`> ${s.quote}`);
    }
    if (s.notes) out.push(`Speaker Notes: ${s.notes}`);
    parts.push(out.join("\n"));
  }
  return parts.join("\n\n---\n\n");
}
