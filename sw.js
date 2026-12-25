/* Service worker cho Việc Làm Hải Phòng 247.
   Giúp trình duyệt cho phép cài ứng dụng và xem lại trang khi mạng yếu. */

const CACHE_NAME = "vlhp247-v2";
const CORE_ASSETS = [
    "/",
    "/index.html",
    "/site.webmanifest",
    "/favicon-247-20261218.svg?v=20261225",
    "/android-chrome-192x192.png?v=20261225",
    "/android-chrome-512x512.png?v=20261225",
    "/apple-touch-icon.png?v=20261225",
];

self.addEventListener("install", (event) => {
    event.waitUntil(
        caches
            .open(CACHE_NAME)
            .then((cache) => Promise.allSettled(CORE_ASSETS.map((url) => cache.add(url))))
            .then(() => self.skipWaiting())
    );
});

self.addEventListener("activate", (event) => {
    event.waitUntil(
        caches
            .keys()
            .then((keys) =>
                Promise.all(keys.filter((key) => key !== CACHE_NAME).map((key) => caches.delete(key)))
            )
            .then(() => self.clients.claim())
    );
});

self.addEventListener("fetch", (event) => {
    const request = event.request;
    if (request.method !== "GET") return;

    const url = new URL(request.url);
    if (url.origin !== self.location.origin) return;
    if (url.pathname === "/sw.js") return;

    // Trang chính: lấy mạng trước để luôn có tin mới, mất mạng thì dùng bản đã lưu.
    if (request.mode === "navigate") {
        event.respondWith(
            fetch(request)
                .then((response) => {
                    const copy = response.clone();
                    caches.open(CACHE_NAME).then((cache) => cache.put("/index.html", copy));
                    return response;
                })
                .catch(() =>
                    caches.match("/index.html").then((cached) => cached || caches.match("/"))
                )
        );
        return;
    }

    // Tệp tĩnh: trả bản đã lưu ngay, đồng thời cập nhật bản mới ở phía sau.
    const network = fetch(request).then((response) => {
        if (response && response.ok) {
            const copy = response.clone();
            caches.open(CACHE_NAME).then((cache) => cache.put(request, copy));
        }
        return response;
    });
    event.waitUntil(network.catch(() => {}));
    event.respondWith(caches.match(request).then((cached) => cached || network));
});
