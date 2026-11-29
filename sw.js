// Rentscape Plaatsbeschrijving — service worker
// Doel: de app (index.html + eigen bestanden) offline beschikbaar maken na de
// eerste keer laden, zodat een volgend bezoek ook zonder bereik/wifi werkt.
// Er wordt hier bewust NIETS aan externe servers gevraagd of naartoe gestuurd —
// dit cachet enkel de bestanden van de app zelf, lokaal op het toestel.
const CACHE_NAME = "rentscape-pb-v3";
const APP_SHELL = ["./", "./index.html", "./manifest.json", "./icon.png"];

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME)
      .then((cache) => cache.addAll(APP_SHELL))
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

// Cache-first: probeer eerst de lokale kopie (werkt offline), val terug op het
// netwerk als iets nog niet gecachet is, en cachet dat resultaat dan meteen ook.
self.addEventListener("fetch", (event) => {
  if (event.request.method !== "GET") return;
  event.respondWith(
    caches.match(event.request).then((cached) => {
      if (cached) return cached;
      return fetch(event.request)
        .then((resp) => {
          const copy = resp.clone();
          caches.open(CACHE_NAME).then((cache) => cache.put(event.request, copy));
          return resp;
        })
        .catch(() => cached);
    })
  );
});
