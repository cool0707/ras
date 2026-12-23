// Makes the playground cross-origin isolated on hosts that cannot send the headers themselves
// (GitHub Pages): the responses get COOP / COEP, so that the page has SharedArrayBuffer, with
// which a running program waits for the answer of a dialog (msgBox / inputBox) shown by the page.
// The playground loads only files of its own origin.
//
// RAS on web (app/) runs the macros of workbooks from others: its page and its worker get a
// Content-Security-Policy too. The worker, where the macros run, reaches nothing outside the
// page (no network, no other scripts; workers only of its own script); the page's frames are of
// the same origin.
//
// What is loaded is kept (the cache `ras-offline`), and given when the network cannot: the pages
// open offline once they were opened (RAS on web installed as an app). The network comes first,
// so a new build is used as soon as it is published; the files of an earlier build (`?v=<id>`)
// are dropped when those of a new one are kept.
const APP = new URL("app/", self.registration.scope).pathname;
const CACHE = "ras-offline";
const APP_PAGE = [
    "default-src 'self'",
    "script-src 'self' 'unsafe-inline' 'wasm-unsafe-eval'",
    "style-src 'self' 'unsafe-inline'",
    "img-src 'self' data: blob:",
    "font-src 'self' data:",
    "connect-src 'self'",
    "worker-src 'self'",
    "frame-src 'self'",
    "object-src 'none'",
    "base-uri 'self'",
    "form-action 'none'",
].join("; ");
// (The run time evaluates the program's modules as Node would load them: 'unsafe-eval'. The
// worker starts workers of its own script: another Excel the program starts.)
const APP_WORKER = ["default-src 'none'", "script-src 'self' 'unsafe-eval' 'wasm-unsafe-eval'", "connect-src 'none'", "worker-src 'self'"].join("; ");
self.addEventListener("install", () => self.skipWaiting());
self.addEventListener("activate", (event) => event.waitUntil(self.clients.claim()));

/** Keeps a response of the site for offline use, in place of the same file of another build. */
async function keep(request, response) {
    const cache = await caches.open(CACHE);
    const url = new URL(request.url);
    for (const old of await cache.keys()) {
        const o = new URL(old.url);
        if (o.pathname === url.pathname && o.search !== url.search) await cache.delete(old);
    }
    await cache.put(request, response);
}

/** The network's response, else the one kept (offline; a page whatever its parameters, `?launch=file`, `?book=`). */
async function load(event) {
    const request = event.request;
    try {
        const response = await fetch(request);
        if (request.method === "GET" && response.ok && response.type === "basic" && !request.headers.has("range")) event.waitUntil(keep(request, response.clone()).catch(() => {}));
        return response;
    } catch (e) {
        const kept = request.method === "GET" ? await caches.match(request, { ignoreSearch: request.mode === "navigate" }) : undefined;
        if (!kept) throw e;
        return kept;
    }
}

self.addEventListener("fetch", (event) => {
    const request = event.request;
    if (request.cache === "only-if-cached" && request.mode !== "same-origin") return;
    if (new URL(request.url).origin !== self.location.origin) return;
    event.respondWith(
        load(event).then((response) => {
            if (response.status === 0) return response;
            const headers = new Headers(response.headers);
            headers.set("Cross-Origin-Embedder-Policy", "require-corp");
            headers.set("Cross-Origin-Opener-Policy", "same-origin");
            headers.set("Cross-Origin-Resource-Policy", "same-origin");
            const path = new URL(request.url).pathname;
            if (path.startsWith(APP)) headers.set("Content-Security-Policy", request.destination === "worker" || path.endsWith(".js") ? APP_WORKER : APP_PAGE);
            return new Response(response.body, { status: response.status, statusText: response.statusText, headers });
        }),
    );
});
