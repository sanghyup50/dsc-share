// DSC 설비고장 앱 서비스워커: 설치(홈 화면 추가) 조건 충족용. 화면 문서는 항상 최신을 받아옴.
self.addEventListener('install', e => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));
self.addEventListener('fetch', e => {
  if (e.request.mode !== 'navigate') return;
  e.respondWith(fetch(e.request).catch(() => new Response(
    '<meta charset="utf-8"><meta name="viewport" content="width=device-width"><body style="font-family:sans-serif;padding:24px"><h3>인터넷 연결을 확인하세요</h3><p>연결된 뒤 다시 열어 주세요.</p></body>',
    { headers: { 'Content-Type': 'text/html; charset=utf-8' } })));
});
