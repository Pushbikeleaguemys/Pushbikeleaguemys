// Who may play: shared by /game and /scores
const FIREBASE_KEY = "AIzaSyCbnx37DZ_qn24snAHTptXkvkzh5nHNqdU"; // public web key, same as the app
const REG_URL = "https://script.google.com/macros/s/AKfycbzpASg3w93J9zZh2YWd_6rHsoozg0EUCsiClXiNpJdw_QlIgLZjFWOx_gCdPnb2VcI/exec";
const RIDER_DOMAIN = "rider.pushbikeleague.my";
const STAFF = { // same hashes as index.html
  admin: "cc0b7906c1de4708f8888a45850be22b430dcd643a3d082bb7c9ce15161512be",
  coach: "6cdd610fe93f8a300211543214c07d11734d23761c9d78dda8e9262d14d37616",
};

export const json = (o, status = 200) => new Response(JSON.stringify(o), { status, headers: { "content-type": "application/json", "cache-control": "no-store" } });
const sha = async (s) => [...new Uint8Array(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(s)))].map((b) => b.toString(16).padStart(2, "0")).join("");

// Returns null (not allowed), or {staff, riders:[CPB rider IDs]}
export async function identify(b) {
  if (b.staff) {
    const id = String(b.staff.id || "");
    const ok = Object.hasOwn(STAFF, id) && (await sha("cpb|" + id + "|" + String(b.staff.pw || ""))) === STAFF[id];
    return ok ? { staff: id, riders: [] } : null;
  }
  if (!b.idToken) return null;
  const r = await fetch("https://identitytoolkit.googleapis.com/v1/accounts:lookup?key=" + FIREBASE_KEY,
    { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ idToken: b.idToken }) });
  if (!r.ok) return null;
  const u = ((await r.json()).users || [])[0];
  if (!u || u.disabled) return null;
  const email = String(u.email || "").toLowerCase();
  if (email.endsWith("@" + RIDER_DOMAIN)) {
    const m = email.split("@")[0].match(/^cpb(\d{3})$/);
    return m && +m[1] >= 1 && +m[1] <= 35 ? { riders: ["CPB" + m[1]] } : null;
  }
  if (!u.emailVerified) return null;
  const s = await (await fetch(REG_URL, { method: "POST", headers: { "content-type": "text/plain" }, body: JSON.stringify({ action: "mystatus", idToken: b.idToken }) })).json();
  if (String(s.status).toLowerCase() !== "approved") return null;
  const ids = [s, ...(s.riders || [])].map((x) => String((x && x.riderId) || "").toUpperCase()).filter((x) => /^CPB\d+$/.test(x));
  return ids.length ? { riders: [...new Set(ids)] } : null;
}

