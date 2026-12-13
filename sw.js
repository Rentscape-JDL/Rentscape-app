// Rentscape Plaatsbeschrijving — service worker
// Doel: de app offline beschikbaar maken na de eerste keer laden.
// Strategie: MET bereik → altijd de nieuwste versie (max. 3 s wachten),
//            ZONDER bereik of bij zwak signaal → de bewaarde kopie.
// Er wordt hier bewust NIETS naar externe servers gestuurd — dit cachet enkel
// de bestanden van de app zelf, lokaal op het toestel.
const CACHE_NAME = "rentscape-pb-v5";
const APP_SHELL = ["./", "./index.html", "./manifest.json", "./icon.png",
  "./rapport-core.js", "./lib/docx.iife.js", "./logo_full.png", "./logo_badge.png"];
const TIMEOUT_MS = 3000;

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME)
      // één voor één en met "allSettled": een ontbrekend bestand blokkeert de installatie niet meer
      .then((cache) => Promise.allSettled(APP_SHELL.map((u) => cache.add(u))))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys().then((names) =>
      Promise.all(names.filter((n) => n !== CACHE_NAME).map((n) => caches.delete(n)))
    ).then(() => self.clients.claim())
  );
});

function fetchWithTimeout(req, ms) {
  const ctl = new AbortController();
  const t = setTimeout(() => ctl.abort(), ms);
  return fetch(req, { signal: ctl.signal, cache: "no-cache" }).finally(() => clearTimeout(t));
}

self.addEventListener("fetch", (event) => {
  const req = event.request;
  if (req.method !== "GET" || new URL(req.url).origin !== self.location.origin) return;
  event.respondWith((async () => {
    const cache = await caches.open(CACHE_NAME);
    try {
      const resp = await fetchWithTimeout(req, TIMEOUT_MS);
      if (resp && resp.ok) cache.put(req, resp.clone());
      return resp;
    } catch (e) {
      const cached = await cache.match(req, { ignoreSearch: true });
      if (cached) return cached;
      if (req.mode === "navigate") { const idx = await cache.match("./index.html"); if (idx) return idx; }
      return new Response("Offline", { status: 503, statusText: "Offline" });
    }
  })());
});
