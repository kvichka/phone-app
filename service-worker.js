/**
 * Ento field app — service worker
 *
 * Cache-first for everything the app is made of, so it opens with no signal.
 * Anything that talks to the Google Sheet is network-only and never cached:
 * the app's own offline queue is what makes sync work, not this worker.
 *
 * BUMP CACHE_NAME ON EVERY PUSH. Skipping it leaves phones on stale files.
 */

const CACHE_NAME = "ento-shell-v92";

// Without these the app cannot open at all, so a miss here is worth failing on.
const CORE = [
  "./",
  "./index.html",
  "./support.js",
  "./manifest.json",
  "./locations-core.json",
  "./locations-villages.json",
  "./communes.json",
  "./icon-180.png",
  "./icon-512.png",
  "./dashboard.html",
  "./chai-logo-white.svg",
  // React itself. support.js fetches React and ReactDOM from unpkg.com at every
  // boot and nothing here cached them, so the app could not render without a live
  // connection to a CDN -- which is why the field tablets showed raw {{ }} text.
  // index.html now points window.__resources at these two local copies instead.
  "./vendor/react-18.3.1.production.min.js",
  "./vendor/react-dom-18.3.1.production.min.js",
];

// Styling and vendor code: wanted, but the app still runs without them, so each is
// fetched on its own and a miss is allowed.
//
// The design system used to sit in CORE, inside one cache.addAll() with everything
// else. addAll is all-or-nothing, and GitHub Pages serves this site through Jekyll,
// which strips every path beginning with an underscore — so all six _ds files 404'd,
// addAll rejected, and the install failed. A failed install means NO cached shell:
// the app then only ever worked with a live connection, which for a field phone means
// it did not work. One missing stylesheet must never cost the app its offline copy.
// (deploy/.nojekyll now stops Jekyll stripping them; this split is so that the next
// missing file is a cosmetic problem rather than an outage.)
const OPTIONAL = [
  "./_ds/chai-design-system-eb475a38-cb32-41b6-a2ce-822ca75afe8d/styles.css",
  "./_ds/chai-design-system-eb475a38-cb32-41b6-a2ce-822ca75afe8d/_ds_bundle.js",
  "./_ds/chai-design-system-eb475a38-cb32-41b6-a2ce-822ca75afe8d/tokens/colors.css",
  "./_ds/chai-design-system-eb475a38-cb32-41b6-a2ce-822ca75afe8d/tokens/fonts.css",
  "./_ds/chai-design-system-eb475a38-cb32-41b6-a2ce-822ca75afe8d/tokens/spacing.css",
  "./_ds/chai-design-system-eb475a38-cb32-41b6-a2ce-822ca75afe8d/tokens/typography.css",
  "https://cdn.jsdelivr.net/npm/chart.js@4.5.1",
  "https://unpkg.com/leaflet@1.9.4/dist/leaflet.css",
  "https://unpkg.com/leaflet@1.9.4/dist/leaflet.js",
  "https://fonts.googleapis.com/css2?family=Kantumruy+Pro:wght@400;500;700&display=swap",
];

self.addEventListener("install", (event) => {
  event.waitUntil((async () => {
    const cache = await caches.open(CACHE_NAME);
    await cache.addAll(CORE);
    await Promise.all(OPTIONAL.map((url) => {
      // Same-origin files are fetched normally so a 404 is seen as a 404; the
      // cross-origin ones need no-cors and come back opaque either way.
      const req = /^https?:/.test(url) ? new Request(url, { mode: "no-cors" }) : url;
      return cache.add(req).catch(() => null);
    }));
    self.skipWaiting();
  })());
});

self.addEventListener("activate", (event) => {
  event.waitUntil((async () => {
    const keys = await caches.keys();
    await Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k)));
    await self.clients.claim();
  })());
});

self.addEventListener("fetch", (event) => {
  const req = event.request;
  if (req.method !== "GET") return;

  const url = new URL(req.url);

  // The backend: always live, never cached, never intercepted on failure.
  //
  // This rule named only script.google.com, from when the backend was a Google Apps
  // Script. The backend moved to a Supabase function and the rule was not moved with
  // it, so every call to it fell through to the cache-first branch below — including
  // "?action=records", the whole dataset. Each pull was answered out of the cache and
  // only then refreshed in the background, so a device was always handed the PREVIOUS
  // pull's data. Syncing by hand hid this: you pressed again, and the second press
  // showed what the first had fetched. Syncing automatically cannot hide it, because
  // the point of it is that a device sees what the other devices have just sent.
  //
  // It was also writing the entire records payload into the cache on every pull —
  // storage pressure on a phone, for data the app already keeps in localStorage.
  const API_HOSTS = ["supabase.co", "script.google.com", "script.googleusercontent.com"];
  if (API_HOSTS.some((h) => url.hostname === h || url.hostname.endsWith("." + h))) {
    return;
  }

  // Map tiles: try the network, fall back to whatever was seen before.
  if (url.hostname.endsWith("tile.openstreetmap.org")) {
    event.respondWith(
      fetch(req).then((res) => {
        const copy = res.clone();
        caches.open(CACHE_NAME).then((c) => c.put(req, copy)).catch(() => {});
        return res;
      }).catch(() => caches.match(req))
    );
    return;
  }

  event.respondWith((async () => {
    const hit = await caches.match(req, { ignoreSearch: false });
    if (hit) {
      // Refresh in the background so the next open is current.
      fetch(req).then((res) => {
        if (res && (res.ok || res.type === "opaque")) {
          caches.open(CACHE_NAME).then((c) => c.put(req, res.clone())).catch(() => {});
        }
      }).catch(() => {});
      return hit;
    }
    try {
      const res = await fetch(req);
      if (res && (res.ok || res.type === "opaque")) {
        const copy = res.clone();
        caches.open(CACHE_NAME).then((c) => c.put(req, copy)).catch(() => {});
      }
      return res;
    } catch (err) {
      if (req.mode === "navigate") {
        const shell = await caches.match("./index.html");
        if (shell) return shell;
      }
      throw err;
    }
  })());
});
