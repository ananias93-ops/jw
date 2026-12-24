// 앱처럼 설치되게 하는 최소한의 서비스 워커. 화면은 저장하지 않고 매번 사이트에서 새로 받아 옴(수온이 늘 최신).
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));
self.addEventListener('fetch', () => {});
