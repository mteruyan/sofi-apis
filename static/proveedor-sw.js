/* Service worker de la app del proveedor (Sanitas Proveedor).
   Recibe los avisos push (nueva solicitud, doctor asignado, "¿sigues con el paciente?", etc.) y abre la app al tocarlos.
   No guarda nada en caché: la app siempre carga la versión más reciente. */
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', (e) => e.waitUntil(self.clients.claim()));

self.addEventListener('push', (event) => {
  let d = {};
  try { d = event.data ? event.data.json() : {}; } catch (e) { d = { titulo: 'Sanitas', cuerpo: event.data ? event.data.text() : '' }; }
  const titulo = d.titulo || 'Sanitas';
  const opciones = {
    body: d.cuerpo || '',
    tag: d.tag || 'mad',
    renotify: true,                       // si llega otro aviso con el mismo tag, vuelve a sonar/vibrar
    requireInteraction: true,
    vibrate: [300, 150, 300, 150, 600],
    icon: '/static/pwa/proveedor-192.png',
    badge: '/static/pwa/proveedor-192.png',
    data: { url: d.url || '/proveedor' },
  };
  event.waitUntil(self.registration.showNotification(titulo, opciones));
});

self.addEventListener('notificationclick', (event) => {
  event.notification.close();
  const destino = (event.notification.data && event.notification.data.url) || '/proveedor';
  event.waitUntil((async () => {
    const abiertas = await self.clients.matchAll({ type: 'window', includeUncontrolled: true });
    for (const c of abiertas) {
      if (c.url.includes('/proveedor') && 'focus' in c) return c.focus();
    }
    if (self.clients.openWindow) return self.clients.openWindow(destino);
  })());
});
