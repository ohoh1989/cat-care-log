const CACHE_NAME = "cat-care-shell-v1";
const ASSETS_TO_CACHE = [
  "./",
  "./index.html"
];

// 安裝時快取網頁核心檔案
self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => cache.addAll(ASSETS_TO_CACHE))
  );
  self.skipWaiting();
});

// 啟動時清理舊版快取
self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(
        keys.filter((key) => key !== CACHE_NAME).map((key) => caches.delete(key))
      )
    )
  );
  self.clients.claim();
});

// 攔截請求：API 請求走網路，網頁畫面走「網路優先，斷網自動讀快取」
self.addEventListener("fetch", (event) => {
  const url = new URL(event.request.url);

  // Google Apps Script API 請求不快取，交由前端 JS 的離線佇列處理
  if (url.hostname.includes("script.google.com") || url.hostname.includes("googleusercontent.com")) {
    return;
  }

  // 靜態網頁資源：有網路時抓最新版並更新快取，沒網路時直接回傳快取
  if (event.request.method === "GET") {
    event.respondWith(
      fetch(event.request)
        .then((response) => {
          const clone = response.clone();
          caches.open(CACHE_NAME).then((cache) => cache.put(event.request, clone));
          return response;
        })
        .catch(() => caches.match(event.request).then((res) => res || caches.match("./index.html")))
    );
  }
});
