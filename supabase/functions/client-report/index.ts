// Private client report links.
//
//   POST /client-report   (JSON body, always)
//
//   { action: "link",  key }                          -> { client }
//       Which client a share key belongs to, so the page can refuse a key opened
//       on the wrong client's report.
//
//   { action: "meta",  key, path, params }            -> Meta Graph API response
//       Read-only proxy. The key decides the ONE ad account the visitor may see;
//       the Meta token (a system user token, secret META_SYSTEM_TOKEN) never leaves
//       this function. Only the endpoints and fields the report uses are allowed,
//       and objects fetched by id (ads, videos, posts) must belong to that account.
//       Paging links are replaced by cursors: the page asks again with `after`.
//
//   { action: "notes", key }                          -> { notes: { note_key: content } }
//   { action: "notes", client, metaToken }            -> same, for the agency
//   { action: "save_note", client, metaToken, note_key, content }
//       Notes are the agency's written Summary / Next Steps and Analysis targets.
//       Writing (and the agency read) needs a Meta token that can see EVERY client's
//       ad account in client_links: only the agency can. Tokens travel in the body,
//       never the URL, so they stay out of request logs.
//
// Deployed with verify_jwt = false: authentication is the share key or Meta check.

import { createClient } from "jsr:@supabase/supabase-js@2";

const META_API = "https://graph.facebook.com/v25.0";

const ALLOWED_ORIGINS = new Set([
  "https://accounts.scalescientist.com",
  "https://havinfun47.github.io",
]);

const db = createClient(Deno.env.get("SUPABASE_URL")!, Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!, {
  auth: { persistSession: false },
});

/* ── HTTP helpers ─────────────────────────────────────────── */

function cors(req: Request): Record<string, string> {
  const origin = req.headers.get("origin") ?? "";
  return {
    "Access-Control-Allow-Origin": ALLOWED_ORIGINS.has(origin) ? origin : "https://accounts.scalescientist.com",
    "Access-Control-Allow-Methods": "POST, OPTIONS",
    "Access-Control-Allow-Headers": "content-type",
    "Access-Control-Max-Age": "86400",
    "Vary": "Origin",
  };
}

function json(req: Request, body: unknown, status = 200): Response {
  return new Response(JSON.stringify(body), {
    status, headers: { ...cors(req), "content-type": "application/json", "cache-control": "no-store" },
  });
}

class HttpError extends Error {
  constructor(public status: number, message: string) { super(message); }
}

/* ── Share keys ───────────────────────────────────────────── */

type Link = { client_key: string; ad_account_id: string };

async function linkForKey(key: unknown): Promise<Link> {
  if (typeof key !== "string" || !/^[A-Za-z0-9_-]{20,64}$/.test(key)) {
    throw new HttpError(401, "This report link isn't valid.");
  }
  const { data, error } = await db.from("client_links")
    .select("client_key, ad_account_id, expires_at, revoked_at")
    .eq("key", key).maybeSingle();
  if (error) { console.error("link lookup failed", error.message); throw new HttpError(500, "Lookup failed"); }
  const expired = data?.expires_at && Date.parse(data.expires_at) <= Date.now();
  if (!data || data.revoked_at || expired) throw new HttpError(401, "This report link isn't valid or has expired.");
  return { client_key: data.client_key, ad_account_id: data.ad_account_id };
}

/* ── Agency check (for notes) ─────────────────────────────── */

async function tokenSeesAccount(token: string, adAccountId: string): Promise<boolean> {
  const res = await fetch(`${META_API}/${adAccountId}?fields=id`, { headers: { Authorization: `Bearer ${token}` } });
  if (!res.ok) return false;
  const body = await res.json().catch(() => ({}));
  return body.id === adAccountId;
}

// The agency is whoever can see every client's ad account. A client's own staff
// can see only theirs.
async function requireAgency(token: unknown, clientKey: unknown): Promise<string> {
  if (typeof token !== "string" || !token) throw new HttpError(401, "Missing Meta token");
  if (typeof clientKey !== "string" || !/^[a-z0-9]+$/.test(clientKey)) throw new HttpError(400, "Invalid client");
  const { data, error } = await db.from("client_links").select("client_key, ad_account_id");
  if (error) throw new HttpError(500, "Lookup failed");
  const accounts = [...new Set((data ?? []).map((r) => r.ad_account_id))];
  if (accounts.length < 2 || !(data ?? []).some((r) => r.client_key === clientKey)) {
    throw new HttpError(403, "Notes aren't set up for this client");
  }
  const seen = await Promise.all(accounts.map((a) => tokenSeesAccount(token, a)));
  if (!seen.every(Boolean)) throw new HttpError(403, "Only the agency can edit notes");
  return clientKey;
}

/* ── Meta proxy: what's allowed ───────────────────────────── */

const IDENT = /^[a-z_][a-z0-9_]*$/;
const NUM_ID = /^[0-9]{1,30}$/;
const STORY_ID = /^[0-9]{1,30}_[0-9]{1,30}$/;
const DENY_FIELDS = new Set([
  "business", "owner", "users", "assigned_users", "agencies", "funding_source", "funding_source_details",
  "access_token", "tos_accepted", "user_tasks", "partner", "end_advertiser", "media_agency",
]);

// Split "a,b,creative{x,y}" at top-level commas.
function splitFields(s: string): string[] {
  const out: string[] = [];
  let depth = 0, cur = "";
  for (const ch of s) {
    if (ch === "{") depth++;
    if (ch === "}") depth--;
    if (depth < 0) throw new HttpError(400, "Bad fields");
    if (ch === "," && depth === 0) { out.push(cur); cur = ""; } else cur += ch;
  }
  if (depth !== 0) throw new HttpError(400, "Bad fields");
  out.push(cur);
  return out.map((f) => f.trim()).filter(Boolean);
}

function plainField(f: string) {
  if (!IDENT.test(f) || DENY_FIELDS.has(f)) throw new HttpError(400, `Field not allowed: ${f}`);
}

// Plain identifiers; `creative{...}` (one level) only where nested is true.
function checkFields(value: unknown, opts: { only?: Set<string>; nested?: boolean } = {}) {
  if (value === undefined) return;
  if (typeof value !== "string" || value.length > 4000) throw new HttpError(400, "Bad fields");
  for (const f of splitFields(value)) {
    const m = f.match(/^creative\{(.*)\}$/);
    if (m && opts.nested) { splitFields(m[1]).forEach(plainField); continue; }
    plainField(f);
    if (opts.only && !opts.only.has(f)) throw new HttpError(400, `Field not allowed: ${f}`);
  }
}

const INSIGHTS_PARAMS = new Set([
  "fields", "time_range", "time_ranges", "level", "limit", "after", "time_increment", "breakdowns",
  "action_breakdowns", "action_attribution_windows", "filtering", "date_preset", "sort",
  "use_account_attribution_setting", "use_unified_attribution_setting",
]);

function onlyParams(params: Record<string, string>, allowed: Set<string>) {
  for (const k of Object.keys(params)) if (!allowed.has(k)) throw new HttpError(400, `Parameter not allowed: ${k}`);
}

// Videos and page posts used by an account's ads, cached per account for 10 minutes.
const assetCache = new Map<string, { at: number; ids: Set<string> }>();

async function accountAssetIds(adAccountId: string, fresh = false): Promise<Set<string>> {
  const hit = assetCache.get(adAccountId);
  if (hit && !fresh && Date.now() - hit.at < 10 * 60_000) return hit.ids;
  const ids = new Set<string>();
  let after: string | undefined;
  for (let page = 0; page < 40; page++) {
    const q: Record<string, string> = { fields: "creative{video_id,effective_object_story_id}", limit: "500" };
    if (after) q.after = after;
    const body = await metaGet(`${adAccountId}/ads`, q);
    for (const ad of body.data ?? []) {
      if (ad.creative?.video_id) ids.add(String(ad.creative.video_id));
      if (ad.creative?.effective_object_story_id) ids.add(String(ad.creative.effective_object_story_id));
    }
    after = body.paging?.next ? body.paging?.cursors?.after : undefined;
    if (!after) break;
  }
  assetCache.set(adAccountId, { at: Date.now(), ids });
  return ids;
}

async function requireAssets(adAccountId: string, ids: string[]) {
  if (!ids.length || ids.length > 50) throw new HttpError(400, "Bad ids");
  for (const id of ids) if (!NUM_ID.test(id) && !STORY_ID.test(id)) throw new HttpError(400, "Bad id");
  let known = await accountAssetIds(adAccountId);
  if (ids.every((id) => known.has(id))) return;
  const age = Date.now() - (assetCache.get(adAccountId)?.at ?? 0);
  if (age > 60_000) known = await accountAssetIds(adAccountId, true);
  if (!ids.every((id) => known.has(id))) throw new HttpError(403, "That item isn't part of this ad account");
}

async function requireAdInAccount(adAccountId: string, adId: string) {
  const ad = await metaGet(adId, { fields: "account_id" });
  if (`act_${ad.account_id}` !== adAccountId) throw new HttpError(403, "That ad isn't part of this ad account");
}

/* ── Meta calls ───────────────────────────────────────────── */

async function metaGet(path: string, params: Record<string, string>) {
  const token = Deno.env.get("META_SYSTEM_TOKEN");
  if (!token) throw new HttpError(503, "Report links aren't configured yet (no Meta token on the server).");
  const url = new URL(`${META_API}/${path}`);
  for (const [k, v] of Object.entries(params)) url.searchParams.set(k, v);
  const res = await fetch(url, { headers: { Authorization: `Bearer ${token}` } });
  const body = await res.json().catch(() => null);
  if (!body) throw new HttpError(502, "Meta returned an unreadable response");
  if (body.error) {
    console.error("meta error", path, res.status, body.error.code, body.error.message);
    throw new HttpError(502, body.error.message || "Meta API error");
  }
  return body;
}

// Paging links carry the server's token: drop them, keep the cursors, and mark
// that another page exists. Also scrub any other token-bearing URL defensively.
function scrub(v: unknown): unknown {
  if (Array.isArray(v)) return v.map(scrub);
  if (v && typeof v === "object") {
    const out: Record<string, unknown> = {};
    for (const [k, val] of Object.entries(v)) {
      if ((k === "next" || k === "previous") && typeof val === "string") { out[k] = "1"; continue; }
      out[k] = scrub(val);
    }
    return out;
  }
  if (typeof v === "string" && v.includes("access_token=")) {
    return v.replace(/([?&])access_token=[^&]*&?/g, "$1").replace(/[?&]$/, "");
  }
  return v;
}

async function proxyMeta(link: Link, path: unknown, rawParams: unknown) {
  if (typeof path !== "string" || path.length > 200) throw new HttpError(400, "Bad path");
  if (rawParams != null && (typeof rawParams !== "object" || Array.isArray(rawParams))) throw new HttpError(400, "Bad params");
  const params: Record<string, string> = {};
  for (const [k, v] of Object.entries((rawParams ?? {}) as Record<string, unknown>)) {
    if (!["string", "number", "boolean"].includes(typeof v)) throw new HttpError(400, `Bad parameter: ${k}`);
    params[k] = String(v);
    if (params[k].length > 8000) throw new HttpError(400, `Parameter too long: ${k}`);
  }
  const act = link.ad_account_id;

  if (path === act) {
    onlyParams(params, new Set(["fields"]));
    checkFields(params.fields, { only: new Set(["id", "name", "currency", "timezone_name", "account_status"]) });
  } else if (path === `${act}/insights`) {
    onlyParams(params, INSIGHTS_PARAMS);
    checkFields(params.fields);
  } else if (path === `${act}/ads`) {
    onlyParams(params, new Set(["fields", "limit", "after", "effective_status", "filtering"]));
    checkFields(params.fields, { nested: true });
  } else if (path === `${act}/adimages`) {
    onlyParams(params, new Set(["fields", "hashes", "limit", "after"]));
    checkFields(params.fields, { only: new Set(["hash", "url", "url_128", "permalink_url", "name", "width", "height"]) });
  } else if (path === "") {
    // ?ids=a,b — thumbnails for videos and page posts used by the account's ads
    onlyParams(params, new Set(["ids", "fields"]));
    checkFields(params.fields, { only: new Set(["picture", "full_picture"]) });
    await requireAssets(act, (params.ids ?? "").split(",").filter(Boolean));
  } else if (NUM_ID.test(path)) {
    // a video's source, for the creative download
    onlyParams(params, new Set(["fields"]));
    checkFields(params.fields, { only: new Set(["source", "picture"]) });
    await requireAssets(act, [path]);
  } else if (/^[0-9]{1,30}\/previews$/.test(path)) {
    onlyParams(params, new Set(["ad_format"]));
    if (!/^[A-Z_]{1,40}$/.test(params.ad_format ?? "")) throw new HttpError(400, "Bad ad_format");
    await requireAdInAccount(act, path.split("/")[0]);
  } else {
    throw new HttpError(403, "That request isn't available on a report link");
  }

  return scrub(await metaGet(path, params));
}

/* ── Notes ────────────────────────────────────────────────── */

const NOTE_KEY = /^[a-z0-9_:.-]{1,100}$/;
const MAX_NOTE_CHARS = 5_000_000; // pasted screenshots arrive as data: URLs

async function readNotes(clientKey: string) {
  const { data, error } = await db.from("client_notes").select("note_key, content").eq("client_key", clientKey);
  if (error) throw new HttpError(500, "Couldn't read notes");
  return Object.fromEntries((data ?? []).map((r) => [r.note_key, r.content]));
}

/* ── Router ───────────────────────────────────────────────── */

Deno.serve(async (req) => {
  if (req.method === "OPTIONS") return new Response(null, { status: 204, headers: cors(req) });
  if (req.method !== "POST") return json(req, { error: "Use POST" }, 405);

  let body: Record<string, unknown>;
  try { body = await req.json(); } catch { return json(req, { error: "Invalid JSON" }, 400); }

  try {
    switch (body.action) {
      case "link": {
        const link = await linkForKey(body.key);
        return json(req, { client: link.client_key });
      }
      case "meta": {
        const link = await linkForKey(body.key);
        return json(req, await proxyMeta(link, body.path, body.params));
      }
      case "notes": {
        const clientKey = body.key != null
          ? (await linkForKey(body.key)).client_key
          : await requireAgency(body.metaToken, body.client);
        return json(req, { notes: await readNotes(clientKey) });
      }
      case "save_note": {
        const clientKey = await requireAgency(body.metaToken, body.client);
        if (typeof body.note_key !== "string" || !NOTE_KEY.test(body.note_key)) throw new HttpError(400, "Bad note key");
        if (typeof body.content !== "string" || body.content.length > MAX_NOTE_CHARS) throw new HttpError(400, "Bad note content");
        const { error } = body.content === ""
          ? await db.from("client_notes").delete().eq("client_key", clientKey).eq("note_key", body.note_key)
          : await db.from("client_notes").upsert({
              client_key: clientKey, note_key: body.note_key, content: body.content, updated_at: new Date().toISOString(),
            });
        if (error) { console.error("save note failed", error.message); throw new HttpError(500, "Couldn't save note"); }
        return json(req, { ok: true });
      }
      default:
        return json(req, { error: "Unknown action" }, 400);
    }
  } catch (err) {
    if (err instanceof HttpError) return json(req, { error: err.message }, err.status);
    console.error("client-report failed", err);
    return json(req, { error: "Something went wrong" }, 500);
  }
});
