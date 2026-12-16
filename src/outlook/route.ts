// The one page Microsoft sends the person back to after they allow Outlook.
//
// It reads Microsoft's code and the sealed state, finishes the sign-in, and
// answers a small page in French. It shows no token and no code.

import type { Env } from "../env";
import { completeSignIn, OUTLOOK_CALLBACK_PATH } from "./microsoft";

function page(title: string, text: string, status = 200): Response {
  const esc = (s: string) =>
    s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  const html = `<!DOCTYPE html><html lang="fr"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>${esc(title)}</title><style>body{font-family:-apple-system,system-ui,sans-serif;background:#fff;color:#111;display:flex;min-height:100vh;align-items:center;justify-content:center;margin:0}main{max-width:28rem;padding:2rem}h1{font-size:1.4rem;margin:0 0 .75rem}p{line-height:1.5;color:#333}</style></head><body><main><h1>${esc(title)}</h1><p>${esc(text)}</p></main></body></html>`;
  return new Response(html, {
    status,
    headers: {
      "content-type": "text/html; charset=utf-8",
      "cache-control": "no-store",
      "referrer-policy": "no-referrer",
      "x-frame-options": "DENY",
    },
  });
}

export async function handleOutlookRoute(request: Request, env: Env): Promise<Response> {
  const url = new URL(request.url);
  if (request.method !== "GET" || url.pathname !== OUTLOOK_CALLBACK_PATH) {
    return page("Page introuvable", "Cette adresse n'existe pas.", 404);
  }
  const error = url.searchParams.get("error");
  if (error !== null) {
    return page(
      "Outlook non connecté",
      "Microsoft n'a pas donné l'accès (tu as peut-être refusé). Tu peux recommencer depuis Claude.",
      400,
    );
  }
  const code = url.searchParams.get("code");
  const state = url.searchParams.get("state");
  if (code === null || state === null) {
    return page("Lien incomplet", "Il manque des informations. Recommence depuis Claude.", 400);
  }
  try {
    const result = await completeSignIn(env, code, state);
    if (!result.ok) {
      const text =
        result.reason === "lien-expire"
          ? "Le lien a expiré (10 minutes). Demande un nouveau lien à Claude."
          : "La connexion n'a pas abouti. Demande un nouveau lien à Claude.";
      return page("Outlook non connecté", text, 400);
    }
    return page(
      "Outlook connecté",
      `${result.email ?? "Ton compte Outlook"} est relié. Tu peux fermer cette page et revenir dans Claude.`,
    );
  } catch {
    return page("Outlook non connecté", "Une erreur est survenue. Recommence depuis Claude.", 500);
  }
}
