// Makes the playground cross-origin isolated on hosts that cannot send the headers themselves
// (GitHub Pages): the responses get COOP / COEP, so that the page has SharedArrayBuffer, with
// which a running program waits for the answer of a dialog (msgBox / inputBox) shown by the page.
// The playground loads only files of its own origin.
//
// RAS on web (app/) runs the macros of workbooks from others: its page and its worker get a
// Content-Security-Policy too. The worker, where the macros run, reaches nothing outside the
// page (no network, no other scripts); the page's frames are of the same origin.
const APP = new URL("app/", self.registration.scope).pathname;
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
// (The run time evaluates the program's modules as Node would load them: 'unsafe-eval'.)
const APP_WORKER = ["default-src 'none'", "script-src 'self' 'unsafe-eval' 'wasm-unsafe-eval'", "connect-src 'none'", "worker-src 'none'"].join("; ");
self.addEventListener("install", () => self.skipWaiting());
self.addEventListener("activate", (event) => event.waitUntil(self.clients.claim()));
self.addEventListener("fetch", (event) => {
    const request = event.request;
    if (request.cache === "only-if-cached" && request.mode !== "same-origin") return;
    if (new URL(request.url).origin !== self.location.origin) return;
    event.respondWith(
        fetch(request).then((response) => {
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
