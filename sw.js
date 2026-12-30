// AI Office 서비스 워커. 하는 일은 하나다: 푸시 신호를 받으면 허브에서 알림 내용을 읽어 띄운다.
// 푸시 신호 자체에는 내용이 없다. 내용은 이 기기의 토큰으로 허브에서 읽는다.

const DB = "office";
const STORE = "kv";

function readConfig() {
  return new Promise((resolve) => {
    const open = indexedDB.open(DB, 1);
    open.onupgradeneeded = () => open.result.createObjectStore(STORE);
    open.onerror = () => resolve(null);
    open.onsuccess = () => {
      try {
        const get = open.result.transaction(STORE, "readonly").objectStore(STORE).get("cfg");
        get.onsuccess = () => resolve(get.result || null);
        get.onerror = () => resolve(null);
      } catch {
        resolve(null);
      }
    };
  });
}

// 허브가 답하지 않아도 알림은 늦지 않게 뜬다. 8초를 넘기면 그만 기다린다.
const limit = () => (AbortSignal.timeout ? AbortSignal.timeout(8000) : undefined);

async function onPush() {
  let title = "AI Office";
  let body = "새 알림이 있다";
  let ack = null;
  try {
    const cfg = await readConfig();
    if (cfg && cfg.hub && cfg.device) {
      const headers = { "x-office-device": cfg.device, "content-type": "application/json" };
      const res = await fetch(`${cfg.hub}/admin/push-latest`, { headers, cache: "no-store", signal: limit() });
      if (res.ok) {
        const latest = await res.json();
        title = latest.title || title;
        body = latest.body || body;
        ack = () => fetch(`${cfg.hub}/admin/push-ack`, { method: "POST", headers, body: JSON.stringify({ sent_at: latest.at }), signal: limit() });
      }
    }
  } catch {
    // 허브를 못 읽어도 알림은 띄운다.
  }
  await self.registration.showNotification(title, { body, tag: "office", renotify: true, icon: "icon-192.png", badge: "icon-192.png" });
  // 알림을 띄운 뒤에 "받았다"고 알린다. 알리지 못해도 알림은 이미 떴다.
  if (ack) await ack().catch(() => {});
}

self.addEventListener("install", () => self.skipWaiting());
self.addEventListener("activate", (e) => e.waitUntil(self.clients.claim()));
self.addEventListener("push", (e) => e.waitUntil(onPush()));
self.addEventListener("notificationclick", (e) => {
  e.notification.close();
  e.waitUntil(
    self.clients.matchAll({ type: "window", includeUncontrolled: true }).then((list) => {
      // 이 앱의 창만 앞으로 가져온다(같은 주소의 다른 페이지는 건드리지 않는다).
      for (const c of list) if (c.url.startsWith(self.registration.scope) && "focus" in c) return c.focus();
      return self.clients.openWindow("./");
    }),
  );
});
// 설치형 웹앱 조건을 채우기 위한 최소 처리. 저장(캐시)은 하지 않는다.
self.addEventListener("fetch", () => {});
