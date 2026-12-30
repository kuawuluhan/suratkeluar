// Selalu ambil versi terbaru dari internet; aplikasi memang butuh koneksi.
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));
self.addEventListener('fetch', () => {});
