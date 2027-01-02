// Used when Cloudflare deploys this repo as a Worker (wrangler deploy). Pages uses functions/ directly.
import { onRequestGet, onRequestPost } from "../functions/game.js";
import { onRequestPost as postScores } from "../functions/scores.js";

// One small store for the whole league: best time per rider per mode.
export class Scores {
  constructor(state) { this.storage = state.storage; }
  async fetch(request) {
    const { lap } = await request.json();
    const best = (await this.storage.get("best")) || { full: {}, start: {} };
    let improved = false;
    if (lap && !(best[lap.mode][lap.rid] <= lap.ms)) {
      best[lap.mode][lap.rid] = lap.ms;
      improved = true;
      await this.storage.put("best", best);
    }
    const list = (m) => Object.entries(best[m]).map(([rid, ms]) => ({ rid, ms })).sort((a, b) => a.ms - b.ms);
    return Response.json({ boards: { full: list("full"), start: list("start") }, improved });
  }
}

export default {
  fetch(request, env) {
    const path = new URL(request.url).pathname;
    if (path === "/game") {
      if (request.method === "POST") return onRequestPost({ request, env });
      if (request.method === "GET") return onRequestGet({ request, env });
    }
    if (path === "/scores" && request.method === "POST") return postScores({ request, env });
    return env.ASSETS.fetch(request);
  },
};
