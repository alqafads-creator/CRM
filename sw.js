// قاف — إشعارات التلفون (يشتغل حتى لو البرنامج مسدود). ما يخزن صفحات البرنامج.
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', (e) => e.waitUntil(self.clients.claim()));
async function pull(){
  try {
    const c = await caches.open('qaf-push'); const d = await c.match('dev'), a = await c.match('api');
    if (!d || !a) return {items: []};
    const r = await fetch(await a.text(), {method: 'POST', headers: {'Content-Type': 'text/plain;charset=utf-8'}, body: JSON.stringify({action: 'pushPull', params: {dev: await d.text()}})});
    return await r.json();
  } catch (_) { return {items: []}; }
}
self.addEventListener('push', (e) => e.waitUntil((async () => {
  const j = await pull(); let items = j.items || [];
  if (!items.length) items = j.last ? [j.last] : [{id: 'qaf', text: 'عندك إشعار جديد بالبرنامج', link: ''}]; // نفس tag = ما يتكرر
  await Promise.all(items.map(x => self.registration.showNotification('قاف', {body: x.text, icon: 'app-icon.png', badge: 'favicon.png', tag: String(x.id), data: {link: x.link || ''}, dir: 'rtl', lang: 'ar'})));
})()));
self.addEventListener('notificationclick', (e) => {
  e.notification.close(); const url = new URL('./' + ((e.notification.data && e.notification.data.link) || ''), self.registration.scope).href;
  e.waitUntil((async () => {
    try { const c = await caches.open('qaf-push'); const d = await c.match('dev'), a = await c.match('api'); const id = e.notification.tag;
      if (d && a && /^\d+$/.test(id)) fetch(await a.text(), {method: 'POST', headers: {'Content-Type': 'text/plain;charset=utf-8'}, body: JSON.stringify({action: 'pushSeen', params: {dev: await d.text(), id}})}).catch(() => {}); } catch (_) {}
    const cs = await self.clients.matchAll({type: 'window', includeUncontrolled: true});
    for (const c of cs) { if (c.url.startsWith(self.registration.scope)) { try { await c.focus(); c.navigate && await c.navigate(url); } catch (_) {} return; } }
    await self.clients.openWindow(url);
  })());
});
