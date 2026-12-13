// Unit test for app/playbook-history.js (run: node --test tests/playbook-history.test.js)
const test = require('node:test');
const assert = require('node:assert');
const fs = require('fs');
const os = require('os');
const path = require('path');
const { snapshot, archiveChanges, stampNow } = require('../app/playbook-history.js');

function tmp() { return fs.mkdtempSync(path.join(os.tmpdir(), 'pbhist-')); }
function put(dir, rel, text) {
  const f = path.join(dir, rel);
  fs.mkdirSync(path.dirname(f), { recursive: true });
  fs.writeFileSync(f, text);
}
const hist = (dir, stamp, rel) => path.join(dir, '_history', stamp, rel);

test('changed file: the old content is kept under _history/<stamp>/ with the same relative path', () => {
  const d = tmp();
  put(d, 'A/playbook.md', 'old');
  const before = snapshot(d);
  put(d, 'A/playbook.md', 'new');
  assert.strictEqual(archiveChanges(before, d, 'S1'), 1);
  assert.strictEqual(fs.readFileSync(hist(d, 'S1', path.join('A', 'playbook.md')), 'utf8'), 'old');
  assert.strictEqual(fs.readFileSync(path.join(d, 'A', 'playbook.md'), 'utf8'), 'new'); // the live file is untouched
  fs.rmSync(d, { recursive: true, force: true });
});

test('deleted file: the old content is kept', () => {
  const d = tmp();
  put(d, 'A/scripts/make.js', 'code');
  const before = snapshot(d);
  fs.rmSync(path.join(d, 'A'), { recursive: true });
  assert.strictEqual(archiveChanges(before, d, 'S2'), 1);
  assert.strictEqual(fs.readFileSync(hist(d, 'S2', path.join('A', 'scripts', 'make.js')), 'utf8'), 'code');
  fs.rmSync(d, { recursive: true, force: true });
});

test('unchanged and newly created files leave no history', () => {
  const d = tmp();
  put(d, 'A/playbook.md', 'same');
  const before = snapshot(d);
  put(d, 'B/playbook.md', 'brand new');
  assert.strictEqual(archiveChanges(before, d, 'S3'), 0);
  assert.strictEqual(fs.existsSync(path.join(d, '_history')), false);
  fs.rmSync(d, { recursive: true, force: true });
});

test('golden/, _history/ and non-text files are not snapshotted', () => {
  const d = tmp();
  put(d, 'A/golden/ans.xlsx', 'bin');
  put(d, 'A/golden/note.md', 'x');
  put(d, '_history/old/A/playbook.md', 'h');
  put(d, 'A/data.xlsx', 'bin');
  put(d, 'A/playbook.md', 'p');
  assert.deepStrictEqual([...snapshot(d).keys()], [path.join('A', 'playbook.md')]);
  fs.rmSync(d, { recursive: true, force: true });
});

test('missing playbooks dir: empty snapshot, nothing to archive', () => {
  const d = path.join(os.tmpdir(), 'pbhist-missing-' + Date.now());
  const before = snapshot(d);
  assert.strictEqual(before.size, 0);
  assert.strictEqual(archiveChanges(before, d, 'S4'), 0);
});

test('stampNow looks like YYYYMMDD-HHMMSS', () => {
  assert.match(stampNow(new Date(2026, 11, 13, 9, 5, 7)), /^20261213-090507$/);
});
