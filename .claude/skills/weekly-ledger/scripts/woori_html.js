// 우리은행 보안메일(Yettiesoft attach.html)을 헤드리스 브라우저에서 열어 복호화한 HTML을 저장한다.
// 사용: LEDGER_PW=<비밀번호> node woori_html.js <attach.html> <출력.html>
// 비밀번호는 환경변수로만 받는다. 외부 네트워크 요청은 모두 차단한다.
const { chromium } = require('playwright');
const fs = require('fs');
const path = require('path');

(async () => {
  const [src, dst] = process.argv.slice(2);
  const pw = process.env.LEDGER_PW;
  if (!src || !dst || !pw) {
    console.error('사용: LEDGER_PW=<비밀번호> node woori_html.js <attach.html> <출력.html>');
    process.exit(2);
  }
  const browser = await chromium.launch();
  const page = await browser.newPage();
  await page.route('**/*', (r) => (r.request().url().startsWith('file:') || r.request().url().startsWith('data:') ? r.continue() : r.abort()));
  page.on('dialog', async (d) => { console.error('대화상자: ' + d.message()); await d.dismiss(); });
  await page.goto('file://' + path.resolve(src));
  await page.fill('#password', pw);
  await page.evaluate(() => (typeof doAction === 'function' ? doAction() : document.querySelector('#confirm').click()));
  await page.waitForTimeout(3000);
  // 복호화 결과는 본문 또는 iframe 안에 그려진다.
  let html = '';
  for (const f of page.frames()) {
    try { html += '\n<!-- frame: ' + f.url() + ' -->\n' + (await f.content()); } catch (e) { /* 무시 */ }
  }
  fs.writeFileSync(dst, html);
  const hasTable = /<table/i.test(html) && /거래|입금|출금/.test(html);
  console.log(hasTable ? `복호화 완료: ${dst}` : `표를 찾지 못했습니다(비밀번호 오류 가능): ${dst}`);
  await browser.close();
  process.exit(hasTable ? 0 : 1);
})();
