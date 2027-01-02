// Pushbike Game: only CorePushBike riders/parents, admin and coach get it.
// The game is stored encrypted (this repo is public). The key is the Cloudflare secret GAME_KEY.
import DATA from "./_game-data.js";
import { identify, json } from "./_auth.js";

const unb64 = (s) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));

export const onRequestGet = ({ env }) => json({ game: "pushbike", keySet: !!env.GAME_KEY });

export async function onRequestPost({ request, env }) {
  try {
    if (!(await identify(await request.json()))) return json({ error: "For CorePushBike team members only." }, 403);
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
