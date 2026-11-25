// Receives files/text shared to the installed app from Android's Share menu
// (Web Share Target). Stores them in a cache, then sends the app to #/shared.

const SHARE_CACHE = 'muze-share';

self.addEventListener('fetch', (event) => {
  const url = new URL(event.request.url);
  if (event.request.method !== 'POST' || !url.pathname.endsWith('/share-target')) return;
  event.respondWith((async () => {
    const back = new URL('./#/shared', self.registration.scope).href;
    try {
      const form = await event.request.formData();
      await caches.delete(SHARE_CACHE);
      const cache = await caches.open(SHARE_CACHE);
      const files = form.getAll('files').filter((f) => f && typeof f === 'object' && 'name' in f && (f.size > 0 || f.name));
      let i = 0;
      for (const f of files) {
        await cache.put(`/__shared/file/${i++}`, new Response(f, {
          headers: { 'content-type': f.type || 'application/octet-stream', 'x-file-name': encodeURIComponent(f.name || `shared-${i}`) },
        }));
      }
      const text = [form.get('title'), form.get('text'), form.get('url')].filter((v) => typeof v === 'string' && v.trim()).join('\n\n');
      if (text) await cache.put('/__shared/text', new Response(text, { headers: { 'content-type': 'text/plain;charset=utf-8' } }));
    } catch (err) {
      console.error('Share target failed', err);
    }
    return Response.redirect(back, 303);
  })());
});
