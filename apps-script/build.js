// public/ 의 index.html + style.css + app.js 를 Apps Script용 Index.html 한 파일로 합칩니다.
// 사용: node apps-script/build.js
const fs = require('fs');
const path = require('path');
const pub = path.join(__dirname, '..', 'public');
let html = fs.readFileSync(path.join(pub, 'index.html'), 'utf8');
const css = fs.readFileSync(path.join(pub, 'style.css'), 'utf8');
const js = fs.readFileSync(path.join(pub, 'app.js'), 'utf8');
html = html
  .replace(/\s*<meta name="viewport"[^>]*>/, '') // doGet에서 설정
  .replace(/\s*<link rel="icon"[^>]*>/, '')
  .replace('<link rel="stylesheet" href="/style.css" />', () => `<style>\n${css}</style>`)
  .replace('<script src="/app.js"></script>', () => `<script>\n${js}</script>`);
if (html.includes('href="/style.css"') || html.includes('src="/app.js"')) throw new Error('치환 실패');
fs.writeFileSync(path.join(__dirname, 'Index.html'), html);
console.log('apps-script/Index.html 생성 완료 (' + html.length + ' bytes)');

// 휴대폰에서도 붙여넣기 한 번으로 끝나도록 Code.gs + 화면을 합친 한 파일 버전
const code = fs.readFileSync(path.join(__dirname, 'Code.gs'), 'utf8');
const all = code + '\n// ===== 화면 (자동 생성: npm run build:gas) =====\nvar PAGE_HTML = ' + JSON.stringify(html) + ';\n';
fs.writeFileSync(path.join(__dirname, 'AllInOne.gs'), all);
console.log('apps-script/AllInOne.gs 생성 완료 (' + all.length + ' bytes)');
