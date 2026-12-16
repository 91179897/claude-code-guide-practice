// 하나카드 보안메일(html) 복호화. usage: LEDGER_PW=<생년월일6자리> node hana_open.js <in.html> <out.html>
// 비밀번호는 매번 사용자에게 받아 이 명령에만 넘긴다. 파일·설정에 저장 금지.
const {chromium}=require('playwright');const fs=require('fs');const path=require('path');
(async()=>{const b=await chromium.launch();const p=await b.newPage();
p.on('dialog',async d=>{console.error('DIALOG:',d.message());await d.dismiss();});
await p.goto('file://'+path.resolve(process.argv[2]));
await p.fill('#password',process.env.LEDGER_PW);
await p.evaluate(()=>UserFunc());
await p.waitForTimeout(4000);
fs.writeFileSync(process.argv[3],await p.content());
const t=await p.evaluate(()=>document.body.innerText);if(!t.includes("입금하실 금액")){console.error("복호화 실패");process.exit(1);}console.log("ok");
await b.close();})();
