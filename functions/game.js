// Pushbike Game: only CorePushBike riders/parents, admin and coach get it.
// The game is stored encrypted (this repo is public). The key is the Cloudflare secret GAME_KEY.
import DATA from "./_game-data.js";

const FIREBASE_KEY = "AIzaSyCbnx37DZ_qn24snAHTptXkvkzh5nHNqdU"; // public web key, same as the app
const REG_URL = "https://script.google.com/macros/s/AKfycbzpASg3w93J9zZh2YWd_6rHsoozg0EUCsiClXiNpJdw_QlIgLZjFWOx_gCdPnb2VcI/exec";
const RIDER_DOMAIN = "rider.pushbikeleague.my";
const STAFF = { // same hashes as index.html
  admin: "cc0b7906c1de4708f8888a45850be22b430dcd643a3d082bb7c9ce15161512be",
  coach: "6cdd610fe93f8a300211543214c07d11734d23761c9d78dda8e9262d14d37616",
};

const json = (o, status = 200) => new Response(JSON.stringify(o), { status, headers: { "content-type": "application/json", "cache-control": "no-store" } });
const unb64 = (s) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));
const sha = async (s) => [...new Uint8Array(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(s)))].map((b) => b.toString(16).padStart(2, "0")).join("");

async function allowed(b) {
  if (b.staff) {
    const id = String(b.staff.id || "");
    return Object.hasOwn(STAFF, id) && (await sha("cpb|" + id + "|" + String(b.staff.pw || ""))) === STAFF[id];
  }
  if (!b.idToken) return false;
  const r = await fetch("https://identitytoolkit.googleapis.com/v1/accounts:lookup?key=" + FIREBASE_KEY,
    { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ idToken: b.idToken }) });
  if (!r.ok) return false;
  const u = ((await r.json()).users || [])[0];
  if (!u || u.disabled) return false;
  const email = String(u.email || "").toLowerCase();
  if (email.endsWith("@" + RIDER_DOMAIN)) {
    const m = email.split("@")[0].match(/^cpb(\d{3})$/);
    return !!m && +m[1] >= 1 && +m[1] <= 35;
  }
  if (!u.emailVerified) return false;
  const s = await (await fetch(REG_URL, { method: "POST", headers: { "content-type": "text/plain" }, body: JSON.stringify({ action: "mystatus", idToken: b.idToken }) })).json();
  if (String(s.status).toLowerCase() !== "approved") return false;
  return [s, ...(s.riders || [])].some((x) => /^CPB\d+$/i.test((x && x.riderId) || ""));
}

export const onRequestGet = ({ env }) => json({ game: "pushbike", keySet: !!env.GAME_KEY });

export async function onRequestPost({ request, env }) {
  try {
    if (!(await allowed(await request.json()))) return json({ error: "For CorePushBike team members only." }, 403);
    if (!env.GAME_KEY) return json({ error: "Game not switched on yet (GAME_KEY missing)." }, 503);
    const raw = unb64(DATA);
    const key = await crypto.subtle.importKey("raw", unb64(env.GAME_KEY.trim()), "AES-GCM", false, ["decrypt"]);
    const gz = await crypto.subtle.decrypt({ name: "AES-GCM", iv: raw.slice(0, 12) }, key, raw.slice(12));
    const body = new Response(gz).body.pipeThrough(new DecompressionStream("gzip"));
    return new Response(body, { headers: { "content-type": "text/plain; charset=utf-8", "cache-control": "no-store" } });
  } catch (_) {
    return json({ error: "Could not load the game. Please try again." }, 500);
  }
}
