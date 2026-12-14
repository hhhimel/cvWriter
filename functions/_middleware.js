const BLOCKED_BOTS =
  /httrack|webcopier|sitesucker|teleport|offline explorer|webzip|webstripper|scrapy|wget|curl|libwww-perl|python-requests|bytespider|ccbot/i;
const BLOCKED_PATHS =
  /^\/(functions|\.git|\.github|node_modules)(\/|$)|\.(md|map|bak|env|lock|yml|yaml)$/i;

export async function onRequest(context) {
  const { request, next } = context;
  const url = new URL(request.url);
  const ua = request.headers.get("user-agent") || "";
  if (BLOCKED_PATHS.test(url.pathname) || BLOCKED_BOTS.test(ua)) {
    return new Response("Forbidden", { status: 403, headers: { "Cache-Control": "no-store" } });
  }
  const res = await next();
  const h = new Headers(res.headers);
  h.delete("X-Powered-By");
  h.delete("Server");
  return new Response(res.body, { status: res.status, statusText: res.statusText, headers: h });
}
