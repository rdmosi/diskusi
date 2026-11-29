/* Service worker minimal untuk Ruang Diskusi (V133): hanya supaya situs bisa
   "Add to Home Screen" / install sebagai aplikasi di Android. Tidak meng-cache
   apa pun (tidak ada cache API) — semua fetch diteruskan ke jaringan, jadi
   data chat selalu segar dan tidak ada konten basi. */
self.addEventListener('install', function (e) { self.skipWaiting(); });
self.addEventListener('activate', function (e) { e.waitUntil(self.clients.claim()); });
self.addEventListener('fetch', function (e) { /* teruskan ke jaringan */ });
