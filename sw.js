const CACHE_VERSION = 'v28';
const CACHE_NAME = `timer-app-${CACHE_VERSION}`;
const ASSETS = [
    './',
    './index.html',
    './manifest.json',
    './icon-192.png',
    './icon-512.png'
];

// 安装时预缓存静态资源，立即激活
self.addEventListener('install', e => {
    e.waitUntil(
        caches.open(CACHE_NAME).then(cache => cache.addAll(ASSETS).catch(() => {}))
    );
    self.skipWaiting();
});

// 激活时删除旧版本缓存，立即接管页面
self.addEventListener('activate', e => {
    e.waitUntil(
        caches.keys().then(keys =>
            Promise.all(keys.filter(k => k !== CACHE_NAME).map(k => caches.delete(k)))
        )
    );
    self.clients.claim();
});

// 网络优先策略：HTML/JS/CSS/JSON 先请求网络，失败再回退缓存
// manifest.json 特殊处理：修正 MIME 类型为 application/manifest+json
// 静态资源（图标等）缓存优先
self.addEventListener('fetch', e => {
    const url = new URL(e.request.url);

    // 仅拦截同源 GET 请求
    if (e.request.method !== 'GET' || url.origin !== self.location.origin) return;

    const isHTML = url.pathname.endsWith('/') || url.pathname.endsWith('.html');
    const isManifest = url.pathname.endsWith('manifest.json') || url.pathname.endsWith('.webmanifest');
    const isDynamic = url.pathname.endsWith('.js') || url.pathname.endsWith('.css') || url.pathname.endsWith('.json');

    if (isManifest) {
        // manifest.json: 网络优先 + 修正 MIME 类型
        e.respondWith(
            fetch(e.request).then(response => {
                if (response && response.status === 200) {
                    // 克隆响应体，修正 Content-Type 为正确的 manifest MIME 类型
                    return response.text().then(text => {
                        const corrected = new Response(text, {
                            headers: {
                                'Content-Type': 'application/manifest+json',
                                'Cache-Control': 'no-cache'
                            }
                        });
                        // 同时更新缓存
                        caches.open(CACHE_NAME).then(cache => {
                            cache.put(e.request, corrected.clone());
                        });
                        return corrected;
                    });
                }
                return response;
            }).catch(() => {
                // 离线时从缓存读取，也修正 MIME 类型
                return caches.match(e.request).then(r => {
                    if (r) return r;
                    return new Response('{}', {
                        headers: { 'Content-Type': 'application/manifest+json' }
                    });
                });
            })
        );
    } else if (isHTML || isDynamic) {
        // 网络优先：拿到最新内容后更新缓存
        e.respondWith(
            fetch(e.request).then(response => {
                if (response && response.status === 200) {
                    const clone = response.clone();
                    caches.open(CACHE_NAME).then(cache => cache.put(e.request, clone));
                }
                return response;
            }).catch(() => {
                // 离线时回退到缓存
                return caches.match(e.request).then(r => r || caches.match('./index.html'));
            })
        );
    } else {
        // 缓存优先：图标等不变资源
        e.respondWith(
            caches.match(e.request).then(response => {
                return response || fetch(e.request).then(response => {
                    if (response && response.status === 200) {
                        const clone = response.clone();
                        caches.open(CACHE_NAME).then(cache => cache.put(e.request, clone));
                    }
                    return response;
                });
            })
        );
    }
});
