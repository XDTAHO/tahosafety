// Cloudflare Pages Function：/api/form
// GET：給首頁入口用，回傳標題和開放填寫的廠區（代碼、廠名）
// GET ?site=代碼：給表單用，回傳題目和這一廠的廠名
// GET（附發佈金鑰）：給試算表用，回傳完整內容
// POST（附發佈金鑰）：試算表發佈新內容

// 只有正式網址可以發佈，預覽與其他部署網址一律拒絕。換網址時 GAS/SYNC.gs 的 WORKER_URL 要一起改
const PRODUCTION_HOST = "tahosafety.pages.dev";
const PAYLOAD_KEY = "form_multi_v1"; // 和 submit.js 相同

export async function onRequest({ request, env }) {
  const url = new URL(request.url);
  const isPublisher = Boolean(env.CF_API_KEY) && url.hostname === PRODUCTION_HOST && request.headers.get("Authorization") === `Bearer ${env.CF_API_KEY}`;

  if (request.method === "POST") {
    if (!isPublisher) return reply(401, { code: "unauthorized" });
    const body = await request.text();
    let content;
    try { content = JSON.parse(body); } catch { content = null; }
    if (!content?.schema?.questions || !Array.isArray(content.sites)) return reply(400, { code: "invalid" });
    await env.KV_BINDING.put(PAYLOAD_KEY, body);
    return reply(200, { ok: true });
  }
  if (request.method !== "GET") return reply(405, { code: "method-not-allowed" });
  if (request.headers.has("Authorization") && !isPublisher) return reply(401, { code: "unauthorized" });

  const content = JSON.parse((await env.KV_BINDING?.get(PAYLOAD_KEY)) || "null");
  if (!content) return reply(503, { code: "not-published" });
  if (isPublisher) return reply(200, content);

  const code = (url.searchParams.get("site") || "").trim().toUpperCase();
  if (!code) {
    const isActive = String(content.config?.IS_ACTIVE).toUpperCase() !== "FALSE";
    return reply(200, {
      title: content.config?.FORM_TITLE || "",
      subtitle: content.config?.FORM_SUBTITLE || "",
      sites: isActive ? content.sites.filter((s) => s.open === true).map((s) => ({ code: s.code, name: s.name })) : []
    });
  }
  const site = content.sites.find((s) => s.code === code);
  if (!site) return reply(404, { code: "unknown-site" });

  const { sites, ...form } = content;
  // Turnstile 的網站金鑰是公開資訊；網站金鑰和密鑰都設定好才啟用機器人驗證
  return reply(200, { ...form, site }, { "X-Turnstile-Site-Key": (env.TURNSTILE_SECRET_KEY && env.TURNSTILE_SITE_KEY) || "" });
}

function reply(status, data, headers = {}) {
  return new Response(JSON.stringify(data), { status, headers: { "Content-Type": "application/json", "Cache-Control": "no-store", ...headers } });
}
