// Flow test for the "learn from the user's corrected file" path of app/server.js, with a fake `claude` CLI
// (run: node --test tests/playbook-flow.test.js). Checks routing (a learn request goes to Amy only), the revision upload
// API, the playbook list/delete API and the automatic history of playbook changes. It says nothing about real agent
// behaviour (what Amy actually saves is decided by executor.md and the user's answers). Windows only (fake claude.cmd).
const test = require('node:test');
const assert = require('node:assert');
const fs = require('fs');
const os = require('os');
const path = require('path');
const { spawn } = require('child_process');

const APP = path.join(__dirname, '..', 'app');
const FAKE = path.join(__dirname, 'fixtures', 'fake-claude');
const skip = process.platform !== 'win32' ? 'needs claude.cmd (Windows)' : false;

async function withServer(fn) {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'pbflow-'));
  fs.mkdirSync(path.join(root, 'app'));
  for (const f of ['server.js', 'finalize-check.js', 'playbook-history.js']) fs.copyFileSync(path.join(APP, f), path.join(root, 'app', f));
  const port = String(5900 + Math.floor(Math.random() * 90));
  const env = { ...process.env, PORT: port, FAKE_ROOT: root, NODE_PATH: path.join(APP, 'node_modules'), PATH: FAKE + path.delimiter + process.env.PATH };
  const srv = spawn(process.execPath, ['server.js'], { cwd: path.join(root, 'app'), env });
  let log = '';
  srv.stdout.on('data', (d) => { log += d; });
  srv.stderr.on('data', (d) => { log += d; });
  const base = 'http://127.0.0.1:' + port;
  const api = {
    root,
    chat: async (m) => (await fetch(base + '/api/chat', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ message: m }) })).text(),
    json: async (p, body) => {
      const r = await fetch(base + p, body === undefined ? undefined : { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(body) });
      return { status: r.status, body: await r.json() };
    },
    revision: async (target, filename, content) => {
      const fd = new FormData();
      if (target !== null) fd.append('target', target);
      fd.append('file', new Blob([content]), filename);
      const r = await fetch(base + '/api/revision', { method: 'POST', body: fd });
      return { status: r.status, body: await r.json() };
    },
    calls: () => {
      try { return fs.readFileSync(path.join(root, 'calls.log'), 'utf8').trim().split('\n').map((c) => (c === 'executor' ? 'A' : 'J')).join(''); } catch (e) { return ''; }
    },
  };
  try {
    for (let i = 0; i < 75 && !log.includes('준비됐습니다'); i++) await new Promise((r) => setTimeout(r, 200));
    const out = path.join(root, 'outputs', 'co');
    fs.mkdirSync(out, { recursive: true });
    fs.writeFileSync(path.join(out, 'FAR_x_FY2025-v1.xlsx'), 'AMY-V1');
    return await fn(api);
  } finally {
    await new Promise((resolve) => { srv.once('exit', resolve); srv.kill(); setTimeout(resolve, 3000); });
    fs.rmSync(root, { recursive: true, force: true });
  }
}

const REL = 'outputs/co/FAR_x_FY2025-v1.xlsx';

test('revision upload: saved under outputs/_revisions, hidden from the file list, message is a learn request', { skip }, async () => {
  await withServer(async (s) => {
    const r = await s.revision(REL, 'my fix.xlsx', 'USER-FIXED');
    assert.strictEqual(r.status, 200);
    assert.ok(r.body.message.startsWith('[수정본 학습]'));
    assert.ok(r.body.message.includes(REL) && r.body.message.includes(r.body.revision));
    assert.strictEqual(fs.readFileSync(path.join(s.root, r.body.revision), 'utf8'), 'USER-FIXED');
    assert.strictEqual(fs.readFileSync(path.join(s.root, REL), 'utf8'), 'AMY-V1'); // Amy's file is not overwritten
    const files = (await s.json('/api/files')).body.files.map((f) => f.rel);
    assert.deepStrictEqual(files, [REL]); // the revision is not listed as an output
  });
});

test('revision upload is refused for a wrong extension, an unknown target, or a target outside outputs/', { skip }, async () => {
  await withServer(async (s) => {
    assert.strictEqual((await s.revision(REL, 'fix.docx', 'x')).status, 400);
    assert.strictEqual((await s.revision('outputs/co/nope.xlsx', 'fix.xlsx', 'x')).status, 400);
    assert.strictEqual((await s.revision('app/server.js', 'fix.js', 'x')).status, 400);
    assert.strictEqual((await s.revision('outputs/co/../../app/server.js', 'fix.js', 'x')).status, 400);
    assert.strictEqual((await s.revision(null, 'fix.xlsx', 'x')).status, 400);
    assert.strictEqual(fs.existsSync(path.join(s.root, 'outputs', '_revisions')), false);
  });
});

test('a learn request goes to Amy only (no James review), even when it contains review words', { skip }, async () => {
  await withServer(async (s) => {
    await s.chat('[수정본 학습] 검토 점검 리뷰 같은 단어가 있어도 에이미에게만 간다');
    assert.strictEqual(s.calls(), 'A');
  });
});

test('Amy changing a playbook file keeps the previous version in playbooks/_history automatically', { skip }, async () => {
  await withServer(async (s) => {
    await s.chat('[수정본 학습] PB=first');
    const pb = path.join(s.root, 'playbooks', '업무A', 'playbook.md');
    assert.ok(fs.readFileSync(pb, 'utf8').includes('first'));
    assert.strictEqual(fs.existsSync(path.join(s.root, 'playbooks', '_history')), false); // new file: nothing to keep
    await s.chat('[수정본 학습] PB=second');
    assert.ok(fs.readFileSync(pb, 'utf8').includes('second'));
    const hist = path.join(s.root, 'playbooks', '_history');
    const stamps = fs.readdirSync(hist);
    assert.strictEqual(stamps.length, 1);
    assert.ok(fs.readFileSync(path.join(hist, stamps[0], '업무A', 'playbook.md'), 'utf8').includes('first'));
  });
});

test('the app appends the existing playbooks to Amy\'s and James\'s requests (and nothing when there are none)', { skip }, async () => {
  await withServer(async (s) => {
    const last = (a) => fs.readFileSync(path.join(s.root, 'last-' + a + '.txt'), 'utf8');
    await s.chat('일반 요청');
    assert.ok(!last('executor').includes('[업무 기억:')); // no playbooks yet
    await s.chat('[수정본 학습] PB=rule'); // the fake creates playbooks/업무A
    await s.chat('질문 하나'); // no file change -> Amy only
    assert.ok(last('executor').includes('[업무 기억: playbooks/업무A/playbook.md (적용: 가상 업무)'));
    assert.ok(last('executor').startsWith('질문 하나')); // the user's text stays first
    await s.chat('WRITE 일반 요청'); // changes outputs -> Amy, then James (the last Amy call is then the finalize prompt)
    assert.ok(last('reviewer').startsWith('[자동 검토 요청]')); // the tag James relies on stays first
    assert.ok(last('reviewer').includes('[업무 기억: playbooks/업무A/playbook.md'));
    assert.ok(!last('executor').includes('rule')); // only name + apply line, not the rule text
  });
});

test('playbook list shows apply line and confirmed-rule count; delete moves it to _history/_deleted and refuses bad names', { skip }, async () => {
  await withServer(async (s) => {
    await s.chat('[수정본 학습] PB=rule');
    let list = (await s.json('/api/playbooks')).body.playbooks;
    assert.strictEqual(list.length, 1);
    assert.deepStrictEqual([list[0].name, list[0].apply, list[0].rules, list[0].hasPlaybook], ['업무A', '가상 업무', 1, true]);

    for (const bad of ['../outputs', '_history', '.x', 'a/b', '']) {
      assert.strictEqual((await s.json('/api/playbook/delete', { name: bad })).status, 400, 'bad name: ' + bad);
    }
    assert.strictEqual((await s.json('/api/playbook/delete', { name: '없는업무' })).status, 404);

    const del = await s.json('/api/playbook/delete', { name: '업무A' });
    assert.strictEqual(del.status, 200);
    assert.strictEqual(fs.existsSync(path.join(s.root, 'playbooks', '업무A')), false);
    assert.ok(fs.existsSync(path.join(s.root, del.body.kept, 'playbook.md'))); // moved, not destroyed
    list = (await s.json('/api/playbooks')).body.playbooks;
    assert.strictEqual(list.length, 0); // _history is not listed as a task
  });
});
