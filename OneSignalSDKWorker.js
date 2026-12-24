self.addEventListener('push', e => {
  try {
    const n = e.data.json().custom.a.badge;
    if (n != null && self.navigator.setAppBadge) e.waitUntil(self.navigator.setAppBadge(Number(n)));
  } catch (_) {}
});
importScripts("https://cdn.onesignal.com/sdks/web/v16/OneSignalSDK.sw.js");
