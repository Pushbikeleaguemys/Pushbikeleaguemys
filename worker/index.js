// Used when Cloudflare deploys this repo as a Worker (wrangler deploy). Pages uses functions/ directly.
import { onRequestGet, onRequestPost } from "../functions/game.js";

export default {
  fetch(request, env) {
    if (new URL(request.url).pathname === "/game") {
      if (request.method === "POST") return onRequestPost({ request, env });
      if (request.method === "GET") return onRequestGet({ request, env });
    }
    return env.ASSETS.fetch(request);
  },
};
