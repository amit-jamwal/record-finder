"use strict";

const CACHE_NAME = "local-excel-search-v2";
const ASSETS = [
  "./",
  "./index.html",
  "./css/style.css",
  "./js/vendor/xlsx.full.min.js",
  "./js/security.js",
  "./js/excel.js",
  "./js/search.js",
  "./js/app.js",
  "./manifest.json",
  "./icons/icon.svg"
];

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME)
      .then((cache) => cache.addAll(ASSETS))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((key) => key !== CACHE_NAME).map((key) => caches.delete(key))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener("fetch", (event) => {
  if (event.request.method !== "GET") {
    event.respondWith(new Response("Network disabled", { status: 405, statusText: "Method Not Allowed" }));
    return;
  }

  const requestUrl = new URL(event.request.url);
  if (requestUrl.origin !== self.location.origin) {
    event.respondWith(new Response("Network disabled", { status: 403, statusText: "Forbidden" }));
    return;
  }

  event.respondWith(
    caches.match(event.request).then((cached) => {
      if (cached) {
        return cached;
      }

      return new Response("Offline asset not cached", {
        status: 504,
        statusText: "Gateway Timeout",
        headers: { "Content-Type": "text/plain;charset=utf-8" }
      });
    })
  );
});
