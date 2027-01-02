import { parseMarkdownToDeck, deckToMarkdown } from "./slide_parser.js";
import { buildPptxBytes, THEMES } from "./pptx_builder.js";
import {
  STORE_CONFIG,
  FREE_DAILY_PPTX_LIMIT,
  FREE_SLIDE_LIMIT,
  canExportPptx,
  recordPptxUsage,
  activateLicenseKey,
} from "./license.js";

const STORAGE_KEY = "slidesnap_web_state_v1";

const SAMPLE_DECK = `# Q4 Product Growth Review
AI-Powered Workflow Automation · Executive Briefing

---

## Executive Highlights
- +48%: YoY revenue growth across Pro & Team tiers
- 18.4K: Active paid workspaces worldwide
- 99.98%: Global platform uptime SLA
- 4.9: Average customer satisfaction rating

Speaker Notes: Lead with momentum metrics before diving into regional performance.

---

## Regional Revenue Breakdown
| Region | Q3 Revenue | Q4 Revenue | QoQ Growth |
| --- | --- | --- | --- |
| North America | $420,000 | $538,000 | +28.1% |
| Europe | $295,000 | $371,000 | +25.8% |
| Asia-Pacific | $190,000 | $264,000 | +38.9% |

Speaker Notes: APAC led growth following localized billing rollout.

---

## Next-Quarter Priorities
- Launch offline-first enterprise exports for compliance teams
- Expand distribution across VS Code, Open VSX, Edge & Firefox
- Ship automated formula & chart layout improvements
- Improve onboarding activation from 41% to 58%
- Reduce average support response time below 2 hours
- Deliver Q1 roadmap review by March 15

> Focus ruthlessly on high-intent B2B workflows with zero cloud lock-in.

---

## Quick Integration Snippet
- Drop-in keyless activation with zero backend infrastructure required
\`\`\`js
const res = await fetch("https://api.creem.io/v1/client/licenses/activate", {
  method: "POST",
  headers: { "Content-Type": "application/json" },
  body: JSON.stringify({ key: userLicenseKey, instance_name: "SlideSnap Web" }),
});
\`\`\`

Speaker Notes: Highlight zero-server privacy guarantees during technical Q&A.`;

let state = loadState();
let selectedTheme = "navy";
let deck = parseMarkdownToDeck(SAMPLE_DECK);

const $ = (id) => document.getElementById(id);

function loadState() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    return raw ? { isPro: false, lastPptxDate: "", pptxUsedToday: 0, licenseKey: "", ...JSON.parse(raw) } : { isPro: false, lastPptxDate: "", pptxUsedToday: 0, licenseKey: "" };
  } catch {
    return { isPro: false, lastPptxDate: "", pptxUsedToday: 0, licenseKey: "" };
  }
}

function saveState(next) {
  state = next;
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
  } catch {
    // ignore storage errors
  }
  renderQuota();
  renderThemes();
}

function toast(msg, isErr = false) {
  const el = $("appToast");
  if (!el) return;
  el.textContent = msg;
  el.className = `toast${isErr ? " err" : ""}`;
  el.hidden = false;
  clearTimeout(toast._t);
  toast._t = setTimeout(() => { el.hidden = true; }, 4500);
}

function renderQuota() {
  const q = canExportPptx(state);
  const badge = $("quotaBadge");
  if (!badge) return;
  if (q.isPro) {
    badge.textContent = "PRO ACTIVE · Unlimited .pptx & All 4 Themes";
    badge.className = "quota-pill pro";
  } else {
    badge.textContent = `Free today: ${q.remaining}/${FREE_DAILY_PPTX_LIMIT} .pptx decks left (up to ${FREE_SLIDE_LIMIT} slides)`;
    badge.className = "quota-pill";
  }
  const licStatus = $("licenseStatus");
  if (licStatus && state.isPro && state.licenseKey) {
    licStatus.textContent = `Pro License Active: ${state.licenseKey.slice(0, 8)}…`;
  }
}

function renderThemes() {
  const wrap = $("themePicker");
  if (!wrap) return;
  wrap.replaceChildren();
  for (const t of Object.values(THEMES)) {
    const locked = t.pro && !state.isPro;
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = `theme-btn${selectedTheme === t.id ? " active" : ""}`;
    const bar = document.createElement("span");
    bar.className = "swatches";
    for (const hex of [t.coverBg, t.accent, t.accent2]) {
      const dot = document.createElement("i");
      dot.style.background = `#${hex}`;
      bar.appendChild(dot);
    }
    const label = document.createElement("span");
    label.textContent = `${t.label.split(" ")[1] || t.label}${locked ? " (Pro)" : ""}`;
    btn.append(bar, label);
    btn.addEventListener("click", () => {
      if (locked) {
        const box = $("unlockDetails");
        if (box) box.open = true;
        toast(`${t.label} unlocks with SlideSnap Pro ($7.90 one-time).`, true);
        return;
      }
      selectedTheme = t.id;
      renderThemes();
    });
    wrap.appendChild(btn);
  }
}

function renderPreview() {
  const list = $("slidePreviewList");
  const count = $("slideCountBadge");
  if (!list) return;
  list.replaceChildren();
  const activeCount = deck.slides.filter((s) => s.selected !== false).length;
  if (count) count.textContent = `${activeCount} slide${activeCount === 1 ? "" : "s"} detected`;

  deck.slides.forEach((slide, idx) => {
    const card = document.createElement("div");
    card.className = "slide-mini";
    const head = document.createElement("div");
    head.className = "slide-mini-head";

    const chk = document.createElement("input");
    chk.type = "checkbox";
    chk.checked = slide.selected !== false;
    chk.addEventListener("change", () => {
      slide.selected = chk.checked;
      const n = deck.slides.filter((s) => s.selected !== false).length;
      if (count) count.textContent = `${n} slide${n === 1 ? "" : "s"} detected`;
    });

    const num = document.createElement("span");
    num.className = "s-num";
    num.textContent = String(idx + 1).padStart(2, "0");

    const title = document.createElement("strong");
    title.className = "s-title";
    title.textContent = slide.title || `Slide ${idx + 1}`;

    const tag = document.createElement("span");
    tag.className = `s-tag s-tag-${slide.layout}`;
    tag.textContent = slide.layout === "two_col" ? "2-COL" : slide.layout.toUpperCase();

    head.append(chk, num, title, tag);
    card.appendChild(head);

    if (slide.notes) {
      const note = document.createElement("div");
      note.className = "s-note";
      note.textContent = `Notes: ${slide.notes.slice(0, 90)}${slide.notes.length > 90 ? "…" : ""}`;
      card.appendChild(note);
    }
    list.appendChild(card);
  });
}

function downloadBytes(bytes, filename, mime) {
  const blob = new Blob([bytes], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

function safeName(raw) {
  return String(raw || "slidesnap-deck").replace(/[\\/:*?"<>|]+/g, "_").replace(/\s+/g, "_").slice(0, 64) || "slidesnap-deck";
}

function init() {
  const input = $("mdInput");
  if (!input) return;
  input.value = SAMPLE_DECK;
  deck = parseMarkdownToDeck(SAMPLE_DECK);
  renderQuota();
  renderThemes();
  renderPreview();

  let timer;
  input.addEventListener("input", () => {
    clearTimeout(timer);
    timer = setTimeout(() => {
      deck = parseMarkdownToDeck(input.value || SAMPLE_DECK);
      renderPreview();
    }, 180);
  });

  $("loadSampleBtn").addEventListener("click", () => {
    input.value = SAMPLE_DECK;
    deck = parseMarkdownToDeck(SAMPLE_DECK);
    renderPreview();
    toast("Loaded executive sample presentation.");
  });

  $("uploadMdInput").addEventListener("change", async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const text = await file.text();
    input.value = text;
    deck = parseMarkdownToDeck(text, { deckTitle: file.name.replace(/\.[^.]+$/, "") });
    renderPreview();
    toast(`Loaded ${file.name} (${deck.slides.length} slides).`);
  });

  $("downloadPptxBtn").addEventListener("click", () => {
    const quota = canExportPptx(state);
    if (!quota.allowed) {
      const box = $("unlockDetails");
      if (box) box.open = true;
      toast(`Daily free limit (${FREE_DAILY_PPTX_LIMIT} .pptx decks) reached. Unlock Pro Lifetime ($7.90, $6.32 w/ NEWYEAR27) for unlimited exports!`, true);
      return;
    }
    const active = deck.slides.filter((s) => s.selected !== false);
    if (!active.length) {
      toast("Select at least 1 slide to export.", true);
      return;
    }
    let slidesToExport = active;
    let truncated = false;
    if (!state.isPro && active.length > FREE_SLIDE_LIMIT) {
      slidesToExport = active.slice(0, FREE_SLIDE_LIMIT);
      truncated = true;
    }
    const themeId = !state.isPro && THEMES[selectedTheme]?.pro ? "navy" : selectedTheme;
    const bytes = buildPptxBytes(
      { ...deck, slides: slidesToExport },
      { themeId, includeNotes: $("includeNotesChk").checked }
    );
    downloadBytes(
      bytes,
      `${safeName(deck.title)}.pptx`,
      "application/vnd.openxmlformats-officedocument.presentationml.presentation"
    );
    if (!state.isPro) saveState(recordPptxUsage(state));
    toast(
      truncated
        ? `Exported first ${FREE_SLIDE_LIMIT} slides (Free cap). Pro unlocks unlimited slides!`
        : `Downloaded ${slidesToExport.length}-slide editable .pptx (${THEMES[themeId].label})!`
    );
  });

  $("downloadMdBtn").addEventListener("click", () => {
    const md = deckToMarkdown({ ...deck, slides: deck.slides.filter((s) => s.selected !== false) });
    downloadBytes(new TextEncoder().encode(md), `${safeName(deck.title)}.md`, "text/markdown;charset=utf-8");
    toast("Exported clean Markdown outline (.md).");
  });

  $("activateBtn").addEventListener("click", async () => {
    const key = $("licenseInput").value.trim();
    const st = $("licenseStatus");
    st.textContent = "Verifying license key with Creem…";
    const res = await activateLicenseKey(key, fetch, "SlideSnap Web");
    if (res.ok) {
      saveState({ ...state, isPro: true, licenseKey: res.licenseKey, instanceId: res.instanceId });
      st.textContent = "Pro activated! Unlimited .pptx decks, slides & all 4 themes unlocked.";
      toast("SlideSnap Pro unlocked!");
    } else {
      st.textContent = res.error;
      toast(res.error, true);
    }
  });

  const buyUrl = STORE_CONFIG.checkoutUrl;
  ["buyBtn", "buyBtn2", "buyBtnPlayground"].forEach((id) => {
    const el = $(id);
    if (el) el.href = buyUrl;
  });
}

init();

if (document.documentElement.lang === "zh-CN") {
  const m = {
    loadSampleBtn: "重置示例大纲",
    downloadPptxBtn: "下载可编辑 PPTX",
    downloadMdBtn: "导出 Markdown (.md)",
    buyBtnPlayground: "解锁 Pro 永久版 ($7.90)",
    buyBtn: "购买 SlideSnap Pro — $7.90",
    buyBundleBtn: "六合一套装 — $14.90",
    activateBtn: "激活密钥",
  };
  for (const [id, txt] of Object.entries(m)) { const el = document.getElementById(id); if (el) el.textContent = txt; }
  const li = document.getElementById("licenseInput"); if (li) li.placeholder = "粘贴 Creem.io 永久激活码…";
  const sm = document.querySelector("#unlockDetails summary"); if (sm) sm.textContent = "已有 Pro 激活码？点击此处直接激活（网页版 / VS Code / 浏览器扩展通用）";
  const qb = document.getElementById("quotaBadge"); if (qb && !qb.classList.contains("pro")) qb.textContent = qb.textContent.replace("Free today:", "今日免费额度:").replace(".pptx decks left (up to", "份 PPTX（每份≤").replace("slides)", "页）");
}
