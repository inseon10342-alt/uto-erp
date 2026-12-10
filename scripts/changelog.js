// releases.json → CHANGELOG.md (같은 내용을 두 곳에서 따로 고치지 않도록 CHANGELOG 는 이 스크립트로만 만듦)
// 사용: node scripts/changelog.js
const fs = require('fs'), path = require('path');
const root = path.join(__dirname, '..'), R = JSON.parse(fs.readFileSync(path.join(root, 'releases.json'), 'utf8')).releases;
const out = ['# 변경 이력 (CHANGELOG)', '', '> 이 파일은 `releases.json` 에서 자동으로 만듭니다 (`node scripts/changelog.js`). 직접 고치지 마세요.', '>',
  '> 버전 규칙: 기능 추가 → 둘째 자리(v1.1.0), 오류 수정 → 셋째 자리(v1.1.1). 배포한 커밋에는 같은 이름의 Git 태그를 붙입니다.', ''];
R.forEach((r) => {
  out.push(`## ${r.version} — ${r.date}`, '', `- 화면 빌드 \`${r.build}\` · 서버 \`${r.server}\`${r.commit ? ` · 커밋 \`${r.commit}\`` : ''}`, '', '### 변경 사항');
  r.changes.forEach((c) => out.push(`- ${c}`));
  out.push('', '### 검증 결과'); (r.checks || []).forEach((c) => out.push(`- ${c}`));
  out.push('', '### 미검증'); (r.unverified && r.unverified.length ? r.unverified : ['없음']).forEach((c) => out.push(`- ${c}`));
  if (r.db) out.push('', '### DB 구조 변경', `- ${r.db}`);
  out.push('');
});
fs.writeFileSync(path.join(root, 'CHANGELOG.md'), out.join('\n'));
console.log('CHANGELOG.md', R.length, 'versions');
