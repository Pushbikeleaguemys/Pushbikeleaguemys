// Top 10 fastest times. Only a rider's own CPB ID can be written; names are added by the app from its roster.
// Times are kept in the "Scores" Durable Object (binding name SCORES).
import { identify, json } from "./_auth.js";

export async function onRequestPost({ request, env }) {
  try {
    const b = await request.json();
    const who = await identify(b);
    if (!who) return json({ error: "For CorePushBike team members only." }, 403);
    if (!env.SCORES) return json({ error: "Top 10 is not switched on yet." }, 503);

    let lap = null;
    if (b.action === "submit") {
      const rid = String(b.rid || ""), ms = Math.round(Number(b.ms));
      if (!who.riders.includes(rid)) return json({ error: "You can only save your own rider's time." }, 403);
      if (!["full", "start"].includes(b.mode) || !(ms >= 2000 && ms <= 600000)) return json({ error: "Bad time." }, 400);
      lap = { rid, ms, mode: b.mode };
    }
    const db = env.SCORES.get(env.SCORES.idFromName("league"));
    const res = await db.fetch("https://scores/", { method: "POST", body: JSON.stringify({ lap }) });
    if (!res.ok) throw new Error("store");
    return json({ ...(await res.json()), mine: who.riders });
  } catch (_) {
    return json({ error: "Could not reach the Top 10. Please try again." }, 500);
  }
}
