/**
 * SlideSnap — Zero-Server Freemium Quota & Creem.io Keyless License Manager
 * - Free forever: Unlimited Markdown outline export + 2 native .pptx decks/day (up to 8 slides/deck, Executive Navy theme, tables & speaker notes included!)
 * - Pro Lifetime ($14.90 via Creem.io — direct Alipay RMB payout, $0 upfront):
 *   Unlimited .pptx decks/day, unlimited slides/deck, and all 4 Executive Themes
 */

export const FREE_DAILY_PPTX_LIMIT = 2;
export const FREE_SLIDE_LIMIT = 8;

export const STORE_CONFIG = {
  provider: "creem",
  creemProductId: "prod_2MrXJfu2EbZ429RIB7BkLB",
  checkoutUrl: "https://www.creem.io/product/prod_2MrXJfu2EbZ429RIB7BkLB",
  creemActivateEndpoint: "https://api.creem.io/v1/client/licenses/activate",
};

export function todayKey(now = new Date()) {
  return now.toISOString().slice(0, 10);
}

export function canExportPptx(state = {}, now = new Date()) {
  if (state.isPro) {
    return { allowed: true, remaining: Infinity, slideLimit: Infinity, isPro: true };
  }
  const today = todayKey(now);
  const used = state.lastPptxDate === today ? Number(state.pptxUsedToday || 0) : 0;
  const remaining = Math.max(0, FREE_DAILY_PPTX_LIMIT - used);
  return { allowed: remaining > 0, remaining, used, slideLimit: FREE_SLIDE_LIMIT, isPro: false };
}

export function recordPptxUsage(state = {}, now = new Date()) {
  const today = todayKey(now);
  const used = state.lastPptxDate === today ? Number(state.pptxUsedToday || 0) : 0;
  return {
    ...state,
    lastPptxDate: today,
    pptxUsedToday: used + 1,
  };
}

export async function activateLicenseKey(licenseKey, fetchImpl = fetch, instanceName = "SlideSnap Browser") {
  const cleanKey = String(licenseKey || "").trim();
  if (cleanKey.length < 8) {
    return { ok: false, error: "Please enter a valid license key." };
  }
  try {
    const res = await fetchImpl(STORE_CONFIG.creemActivateEndpoint, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ key: cleanKey, instance_name: instanceName }),
    });
    const data = await res.json().catch(() => ({}));
    if (res.ok && (data.status === "active" || data.activated === true || data.id)) {
      return {
        ok: true,
        isPro: true,
        licenseKey: cleanKey,
        instanceId: data.instance?.id || data.id || "",
        activatedAt: new Date().toISOString(),
      };
    }
    const errMsg = Array.isArray(data.message)
      ? data.message.join("; ")
      : (data.message || data.error || `Invalid license key (HTTP ${res.status})`);
    return { ok: false, error: errMsg };
  } catch (err) {
    return { ok: false, error: `Network error: ${err.message}` };
  }
}
