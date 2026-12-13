// Stand-in for the `claude` CLI used by tests/flow-finalize.test.js. It only scripts the order of calls; it says nothing about real agent behaviour.
const fs = require('fs');
const path = require('path');
const a = process.argv.slice(2);
const agent = a[a.indexOf('--agent') + 1];
const root = process.env.FAKE_ROOT;
const out = path.join(root, 'outputs', 'co');
let msg = '';
process.stdin.setEncoding('utf8');
process.stdin.on('data', (d) => { msg += d; });
process.stdin.on('end', () => {
  fs.appendFileSync(path.join(root, 'calls.log'), agent + '\n');
  fs.writeFileSync(path.join(root, 'last-' + agent + '.txt'), msg); // 마지막으로 받은 메시지(테스트가 앱이 붙인 알림을 확인한다)
  const f = (n) => path.join(out, 'FAR_x_FY2025-' + n);
  let text = 'reply';
  if (msg.includes('[수정본 학습]') && agent === 'executor') {
    // "PB=<내용>"이 있으면 업무 기억 파일을 그 내용으로 쓴다(업무 기억 이력 보관 확인용). 산출물(outputs/)은 건드리지 않는다.
    const m = /PB=(\S+)/.exec(msg);
    if (m) {
      fs.mkdirSync(path.join(root, 'playbooks', '업무A'), { recursive: true });
      fs.writeFileSync(path.join(root, 'playbooks', '업무A', 'playbook.md'), '# 업무A\n적용: 가상 업무\n- [R1] ' + m[1] + '\n');
    }
    text = 'learned';
  } else if (agent === 'reviewer') {
    // 'REJECT' in the original request: reject the first review, approve once the user's answer is passed along
    // 'REVISE2' as well: the rejection asks for a v2, which Amy writes before asking the user
    text = msg.includes('REJECT') && !msg.includes('[사용자 확인 답변]') ? (msg.includes('REVISE2') ? 'MAKE-V2 ' : '') + 'needs the user answer first\n[검토결과: 반려]' : 'approved (conditional)\n[검토결과: 승인]';
  } else if (msg.includes('제임스가 다음과 같이')) {
    if (msg.includes('MAKE-V2')) fs.writeFileSync(path.join(out, 'FAR_x_FY2025-v2.xlsx'), 'V2-bytes');
    text = 'asking the user\n[확인필요]';
  } else if (msg.includes('WRITE')) {
    fs.mkdirSync(out, { recursive: true });
    fs.writeFileSync(f('v1.xlsx'), 'V1-bytes');
    // 'ASKFIRST': Amy writes the draft and then asks the user before any review
    text = msg.includes('ASKFIRST') ? 'draft written, one question\n[확인필요]' : 'draft written';
  } else if (msg.includes('최종본을 만들어주세요')) {
    text = 'items need your approval\n[확인필요]';
  } else if (msg.includes('확인 질문 답변')) {
    if (msg.includes('SCEN=ASKAGAIN')) text = 'one more question\n[확인필요]';
    if (msg.includes('SCEN=GOOD')) {
      fs.copyFileSync(f('v1.xlsx'), f('final.xlsx'));
      fs.writeFileSync(f('final.record.txt'), 'approved version: FAR_x_FY2025-v1.xlsx / 사용자 승인');
      text = 'final made';
    }
    if (msg.includes('SCEN=BADCOPY')) {
      fs.writeFileSync(f('final.xlsx'), 'DIFFERENT');
      fs.writeFileSync(f('final.record.txt'), 'approved version: FAR_x_FY2025-v1.xlsx / 사용자 승인');
      text = 'final made';
    }
    if (msg.includes('SCEN=NORECORD')) {
      fs.copyFileSync(f('v1.xlsx'), f('final.xlsx'));
      text = 'final made';
    }
    if (msg.includes('SCEN=ADDV2')) {
      fs.writeFileSync(f('v2.xlsx'), 'V2-bytes');
      text = 'v2 written';
    }
    if (msg.includes('SCEN=NEWVER')) {
      fs.writeFileSync(f('v2.xlsx'), 'V2-bytes');
      fs.copyFileSync(f('v2.xlsx'), f('final.xlsx'));
      fs.writeFileSync(f('final.record.txt'), 'approved version: FAR_x_FY2025-v2.xlsx / 사용자 승인');
      text = 'final made';
    }
  }
  const resultLine = JSON.stringify({ type: 'result', subtype: 'success', is_error: false, num_turns: 1, total_cost_usd: 0, usage: {} }) + '\n';
  if (agent === 'reviewer' && msg.includes('SPLIT')) {
    // 'SPLIT' in the request: write the reply in two pieces cut inside a Korean character (3 UTF-8 bytes), so the
    // app receives two chunks and must not turn the cut character into U+FFFD.
    const buf = Buffer.from(JSON.stringify({ type: 'assistant', message: { content: [{ type: 'text', text: '한글 검토 완료\n[검토결과: 승인]' }] } }) + '\n');
    const cut = buf.indexOf(Buffer.from('검토결과')) + 1;
    process.stdout.write(buf.subarray(0, cut), () => setTimeout(() => process.stdout.write(Buffer.concat([buf.subarray(cut), Buffer.from(resultLine)])), 300));
    return;
  }
  console.log(JSON.stringify({ type: 'assistant', message: { content: [{ type: 'text', text }] } }));
  process.stdout.write(resultLine);
});
