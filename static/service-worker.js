
const CACHE_NAME = "smart-group-report-v1";

self.addEventListener("install", event => {
    self.skipWaiting();
});

self.addEventListener("activate", event => {
    event.waitUntil(self.clients.claim());
});

self.addEventListener("fetch", event => {
    if (event.request.method !== "GET") return;

    event.respondWith(
        fetch(event.request).catch(() => {
            return new Response(
                "You are offline. Please connect to the internet.",
                {
                    headers: {
                        "Content-Type": "text/plain"
                    }
                }
            );
        })
    );
});
