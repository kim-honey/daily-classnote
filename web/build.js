// Vercel이 배포할 때 실행하는 스크립트.
// 구글 앱(Apps Script) 주소는 저장소에 적지 않고 Vercel 설정의 환경 변수 APP_URL에서 읽는다.
const fs = require('fs');
const path = require('path');

const root = path.join(__dirname, '..');
const out = path.join(root, 'public');
const appUrl = (process.env.APP_URL || '').trim();
const host = process.env.VERCEL_PROJECT_PRODUCTION_URL || 'daily-classnote.vercel.app';
const siteUrl = 'https://' + host.replace(/^https?:\/\//, '').replace(/\/$/, '');

const okUrl = /^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(appUrl);
const body = okUrl
  ? '<iframe src="' + appUrl + '" title="하루 기록장" allow="clipboard-read; clipboard-write"></iframe>'
  : '<div class="msg"><h1>📒 하루 기록장</h1><p>아직 준비 중이에요.</p>' +
    '<p style="font-size:14px;color:#999">(관리자: Vercel 환경 변수 APP_URL을 설정한 뒤 다시 배포하세요)</p></div>';

fs.rmSync(out, { recursive: true, force: true });
fs.mkdirSync(out, { recursive: true });

const tpl = fs.readFileSync(path.join(__dirname, 'index.template.html'), 'utf8');
fs.writeFileSync(path.join(out, 'index.html'),
  tpl.split('__SITE_URL__').join(siteUrl).replace('__BODY__', body));

for (const f of ['favicon.svg', 'favicon-16.png', 'favicon-32.png', 'favicon-192.png',
                 'favicon-512.png', 'apple-touch-icon.png', 'og-image.png']) {
  fs.copyFileSync(path.join(root, 'assets', f), path.join(out, f));
}
console.log('built: app url ' + (okUrl ? 'OK' : 'MISSING') + ', site ' + siteUrl);
