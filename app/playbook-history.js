// 업무 기억(playbooks/) 변경 이력 보관.
// 에이미가 한 턴 동안 playbooks/ 의 텍스트 파일(규칙·체크리스트·스크립트)을 바꾸거나 지우면, 바뀌기 전 내용을
// playbooks/_history/<시각>/<원래 상대경로> 로 남긴다. 에이미가 직접 백업하는 것이 아니라 서버가 턴 전후로 비교해서
// 하므로, 에이미가 백업을 빠뜨려도 이전 버전이 남는다. 새로 만든 파일은 이전 내용이 없어 남길 것이 없다.
// golden/(사용자가 확정한 수정본 사본)과 _history/ 자체는 대상이 아니다.
const fs = require('fs');
const path = require('path');

const TEXT_EXT = /\.(md|txt|json|csv|js|ps1|py|bat|sql)$/i;
const MAX_BYTES = 2 * 1024 * 1024;
const SKIP_DIRS = new Set(['_history', 'golden']);

// 턴 시작 전: 상대경로 -> 내용(Buffer)
function snapshot(dir, base = dir, map = new Map()) {
  let entries;
  try { entries = fs.readdirSync(dir, { withFileTypes: true }); } catch (e) { return map; }
  for (const e of entries) {
    const full = path.join(dir, e.name);
    if (e.isDirectory()) {
      if (SKIP_DIRS.has(e.name)) continue;
      snapshot(full, base, map);
    } else if (e.isFile() && TEXT_EXT.test(e.name)) {
      try {
        if (fs.statSync(full).size <= MAX_BYTES) map.set(path.relative(base, full), fs.readFileSync(full));
      } catch (err) { /* 읽지 못한 파일은 이력 대상에서 뺀다 */ }
    }
  }
  return map;
}

// 턴 종료 후: 바뀌었거나 사라진 파일의 이전 내용을 _history/<stamp>/ 에 쓴다. 보관한 파일 수를 돌려준다.
function archiveChanges(before, dir, stamp) {
  let saved = 0;
  for (const [rel, oldBuf] of before) {
    let same = false;
    try { same = oldBuf.equals(fs.readFileSync(path.join(dir, rel))); } catch (e) { same = false; } // 읽을 수 없으면(삭제) 바뀐 것
    if (same) continue;
    try {
      const dest = path.join(dir, '_history', stamp, rel);
      fs.mkdirSync(path.dirname(dest), { recursive: true });
      fs.writeFileSync(dest, oldBuf);
      saved += 1;
    } catch (e) { /* 이력 기록 실패가 작업을 막지 않는다 */ }
  }
  return saved;
}

function stampNow(d = new Date()) {
  const p = (n) => String(n).padStart(2, '0');
  return `${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}-${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}`;
}

module.exports = { snapshot, archiveChanges, stampNow };
