// Cache toàn bộ app để mở được khi không có mạng. Sửa file nào thì tăng VERSION.
const VERSION = 'v11';
const CACHE = `site-update-${VERSION}`;
const FILES = ['./', './index.html', './style.css', './app.js', './store.js', './manifest.webmanifest', './icons/icon-192.png', './icons/icon-512.png'];

self.addEventListener('install', (e) => {
	// cache: 'reload' = luôn tải từ máy chủ, không lấy file cũ trong bộ nhớ đệm HTTP của trình duyệt
	e.waitUntil(caches.open(CACHE)
		.then((c) => c.addAll(FILES.map((f) => new Request(f, { cache: 'reload' }))))
		.then(() => self.skipWaiting()));
});

self.addEventListener('activate', (e) => {
	e.waitUntil(caches.keys()
		.then((keys) => Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k))))
		.then(() => self.clients.claim()));
});

self.addEventListener('fetch', (e) => {
	if (e.request.method !== 'GET') return;
	e.respondWith(caches.match(e.request, { ignoreSearch: true }).then((hit) => hit || fetch(e.request)));
});
