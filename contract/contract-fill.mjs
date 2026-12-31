// 정기안전점검 용역계약서(.hwp) 자동작성 모듈
// - 브라우저/Node 공용. 의존성: npm i cfb pako
// - 사용: const { bytes, filename, data } = fillContract(templateBytes, input)
import * as CFBNS from 'cfb';
import * as PAKONS from 'pako';
const CFB = CFBNS.default ?? CFBNS;
const pako = PAKONS.default ?? PAKONS;

/* ───────── 1. 값 규칙 ───────── */
export const won = n => Math.round(n).toLocaleString('en-US');

/** 7421000 → "칠백사십이만일천" (1도 "일천"처럼 적는 계약서 표기) */
export function koreanAmount(n) {
  if (!Number.isSafeInteger(n) || n <= 0) throw new Error('계약금액은 1 이상의 정수여야 합니다.');
  const D = ['', '일', '이', '삼', '사', '오', '육', '칠', '팔', '구'], S = ['', '십', '백', '천'], B = ['', '만', '억', '조'];
  let out = '';
  for (let b = 0; n > 0; b++, n = Math.floor(n / 10000)) {
    let g = n % 10000, t = '';
    for (let i = 0; g > 0; i++, g = Math.floor(g / 10)) if (g % 10) t = D[g % 10] + S[i] + t;
    if (t) out = t + B[b] + out;
  }
  return out;
}

/**
 * 회당단가 배분. 같은 공종의 회차 단가는 항상 같고, 합계는 계약금액과 정확히 일치한다.
 * 1) 전체 횟수로 나눠 10원 단위 이상으로 떨어지면 모두 같은 단가
 * 2) 아니면 500 → 100 → 50 → 10 → 1원 단위로, 뒤쪽 공종부터 한 단위씩 올려 맞춤
 */
export function allocateUnitPrices(total, counts) {
  const N = counts.reduce((a, b) => a + b, 0);
  if (!N) throw new Error('점검 횟수가 없습니다.');
  if (total % N === 0 && (total / N) % 10 === 0) return counts.map(() => total / N);
  for (const u of [500, 100, 50, 10, 1]) {
    const base = Math.floor(total / N / u) * u, rem = total - base * N;
    if (rem % u) continue;
    const pick = subset(counts, rem / u);
    if (pick) return counts.map((_, i) => base + (pick.has(i) ? u : 0));
  }
  return null; // 자동 배분 불가 → 단가를 직접 입력
}
function subset(counts, target) { // 뒤쪽 공종 우선 부분합
  const go = (i, t) => t === 0 ? new Set() : i < 0 || t < 0 ? null
    : (r => r ? r.add(i) : go(i - 1, t))(go(i - 1, t - counts[i]));
  return go(counts.length - 1, target);
}

const josa = name => { // 은/는
  const h = name.replace(/㈜|\(주\)|주식회사|[^가-힣]/g, ''), c = h.charCodeAt(h.length - 1) - 0xac00;
  return c >= 0 && c % 28 ? '은' : '는';
};
const ymd = s => {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s ?? '');
  if (!m) throw new Error('날짜는 YYYY-MM-DD 형식이어야 합니다: ' + s);
  return m.slice(1);
};
const bizOk = s => { // 사업자등록번호 검증
  const d = s.replace(/\D/g, ''); if (d.length !== 10) return false;
  const k = [1, 3, 7, 1, 3, 7, 1, 3, 5].reduce((a, w, i) => a + w * d[i], 0) + Math.floor(d[8] * 5 / 10);
  return (10 - k % 10) % 10 === +d[9];
};

/** 입력값 → 자리표시자 값. 화면 미리보기에도 그대로 사용 */
export function buildData(x) {
  const errors = [], need = (v, n) => { if (v === undefined || v === null || String(v).trim() === '') errors.push(n + ' 누락'); };
  need(x.공사명, '공사명'); need(x.공사위치, '공사위치'); need(x.연면적, '연면적'); need(x.계약일, '계약일');
  for (const k of ['상호', '대표자', '사업자번호', '주소', '전화']) need(x.갑?.[k], '갑 ' + k);
  for (const k of ['상호', '대표자', '사업자번호', '주소', '전화', '계좌']) need(x.을?.[k], '을(거래명세서 공급자 정보) ' + k); // 을(유토) 정보는 웹의 거래명세서 공급자 정보에서 받음
  if (!Number.isSafeInteger(x.계약금액) || x.계약금액 <= 0) errors.push('계약금액(VAT 별도)은 원 단위 정수');
  if (!x.점검항목?.length) errors.push('점검항목 누락');
  x.점검항목?.forEach((it, i) => { if (!(Number.isInteger(it.횟수) && it.횟수 > 0)) errors.push(`점검항목 ${i + 1} 횟수 오류`); need(it.본문명, `점검항목 ${i + 1} 본문명`); need(it.표명, `점검항목 ${i + 1} 표명`); });
  if (x.갑?.사업자번호 && !bizOk(x.갑.사업자번호)) errors.push('갑 사업자번호 검증 실패(오타 확인)');
  if (x.을?.사업자번호 && !bizOk(x.을.사업자번호)) errors.push('을 사업자번호 검증 실패(거래명세서 공급자 정보 확인)');
  if (errors.length) throw new Error(errors.join('\n'));

  const items = x.점검항목, N = items.reduce((a, b) => a + b.횟수, 0);
  const manual = items.every(i => i.단가 != null);
  const unit = manual ? items.map(i => i.단가) : allocateUnitPrices(x.계약금액, items.map(i => i.횟수));
  if (!unit) throw new Error('단가 자동 배분이 안 되는 금액입니다. 공종별 단가를 직접 입력하세요.');
  const sum = unit.reduce((a, u, i) => a + u * items[i].횟수, 0);
  if (sum !== x.계약금액) throw new Error(`단가 합계 ${won(sum)}원이 계약금액 ${won(x.계약금액)}원과 다릅니다.`);

  const [cy, cm, cd] = ymd(x.계약일), [sy, sm, sd] = ymd(x.용역시작일 ?? x.계약일);
  const 공사명 = x.공사명.trim().replace(/^(서울(특별)?시\s*)?[가-힣]+구\s+(?=[가-힣0-9]+(동|가|로|길)\s)/, '').replace(/\s*정기안전점검\s*용역$/, '');
  const co = (n) => n.trim().replace(/^(주식회사|\(주\))\s*/, '㈜').replace(/\s*(주식회사|\(주\))$/, '㈜');
  const 상호 = co(x.갑.상호), 을주소 = x.을.주소.trim(), 을주소_나눔 = /^(.*?[구군]\s+)(\S.*)$/.exec(을주소); // 서명란 주소는 두 줄 (구 이름까지 / 나머지)
  return {
    공사명, 공사위치: x.공사위치.trim(), 연면적: String(x.연면적),
    규모: [x.지하층 && `지하${x.지하층}층`, x.지상층 && `지상${x.지상층}층`].filter(Boolean).join(', '),
    계약금액: won(x.계약금액), 계약금액_한글: koreanAmount(x.계약금액), 총횟수: String(N),
    표지_연월: `${cy}.${cm}.`, 용역시작일_점: `${sy}. ${sm}. ${sd}.`, 용역시작일_한글: `${sy}년 ${sm}월 ${sd}일`,
    계약일_서명란: `${cy}년   ${cm}월   ${cd}일`,
    갑_상호: 상호, 갑_은는: josa(상호), 갑_대표자: [...x.갑.대표자.replace(/\s/g, '')].join('  '),
    갑_사업자번호: x.갑.사업자번호.replace(/\D/g, '').replace(/^(...)(..)(.....)$/, '$1-$2-$3'),
    갑_주소: x.갑.주소.trim(), 갑_전화: x.갑.전화.trim(),
    을_상호: co(x.을.상호), 을_대표자: [...x.을.대표자.replace(/\s/g, '')].join('  '),
    을_사업자번호: x.을.사업자번호.replace(/\D/g, '').replace(/^(...)(..)(.....)$/, '$1-$2-$3'),
    을_주소: 을주소, 을_주소1: 을주소_나눔 ? 을주소_나눔[1] : 을주소, 을_주소2: 을주소_나눔 ? 을주소_나눔[2] : '', 을_전화: x.을.전화.trim(), 을_계좌: x.을.계좌.trim(),
    items: items.map((it, i) => ({ 번호: String(i + 1), 공종_본문명: it.본문명.trim().replace(/\s*건설공사$/, ''), 공종_표명: it.표명, 횟수: String(it.횟수), 단가: won(unit[i]), 금액: won(unit[i] * it.횟수), 점검시기: it.점검시기 ?? '' })),
    filename: `유토건축_${공사명}_정기안전점검 용역 계약서초안_${cy}${cm}${cd}.hwp`.replace(/[\\/:*?"<>|]/g, '-'),
  };
}

/* ───────── 2. HWP 5.0 레코드 처리 ───────── */
const T = { PH: 66, TEXT: 67, CS: 68, LS: 69, CTRL: 71, LIST: 72, TABLE: 77 };
const PAGE_H = 63500, BREAK_PAGE = 4; // 본문 높이 65762에서 약 한 줄 여유를 둠
const dv = d => new DataView(d.buffer, d.byteOffset, d.byteLength);
const clone = n => ({ tag: n.tag, level: n.level, data: n.data.slice(), kids: n.kids.map(clone) });

function parse(buf) { // 레코드 → 트리
  const root = { level: -1, kids: [] }, st = [root], v = dv(buf); let p = 0;
  while (p < buf.length) {
    const h = v.getUint32(p, true); p += 4; let s = h >>> 20; if (s === 4095) { s = v.getUint32(p, true); p += 4; }
    const n = { tag: h & 1023, level: h >>> 10 & 1023, data: buf.slice(p, p + s), kids: [] }; p += s;
    while (st[st.length - 1].level >= n.level) st.pop();
    st[st.length - 1].kids.push(n); st.push(n);
  }
  return root;
}
function serialize(root) {
  const out = []; let len = 0;
  const w = n => {
    const s = n.data.length, big = s >= 4095, h = new Uint8Array(big ? 8 : 4), v = dv(h);
    v.setUint32(0, (n.tag | n.level << 10 | (big ? 4095 : s) << 20) >>> 0, true); if (big) v.setUint32(4, s, true);
    out.push(h, n.data); len += h.length + s; n.kids.forEach(w);
  };
  root.kids.forEach(w);
  const r = new Uint8Array(len); let p = 0; for (const a of out) { r.set(a, p); p += a.length; } return r;
}
const kid = (n, tag) => n.kids.find(k => k.tag === tag);
const getText = p => { const t = kid(p, T.TEXT); return t ? new TextDecoder('utf-16le').decode(t.data) : ''; };
const lsCount = p => kid(p, T.LS).data.length / 36;
const lsGet = (p, i, f) => dv(kid(p, T.LS).data).getInt32(i * 36 + f, true);
const contentH = p => { let h = 0; for (let i = 0; i < lsCount(p); i++) h += lsGet(p, i, 8) + (i < lsCount(p) - 1 ? lsGet(p, i, 20) : 0); return h; };
function setY(p, y) { const v = dv(kid(p, T.LS).data); for (let i = 0; i < lsCount(p); i++) { v.setInt32(i * 36 + 4, y, true); y += v.getInt32(i * 36 + 8, true) + v.getInt32(i * 36 + 20, true); } }

function readCharShapes(docInfo) { // 글자모양: 장평·자간·크기
  return parse(docInfo).kids.flatMap(function f(n) { return [n, ...n.kids.flatMap(f)]; }).filter(n => n.tag === 21)
    .map(n => ({ ratio: n.data[14] / 100, spacing: dv(n.data).getInt8(21) / 100, size: dv(n.data).getInt32(42, true) }));
}

/** {{토큰}} 치환 + 글자모양 위치 보정 + 줄나눔 재계산 */
function fillPara(p, map, shapes) {
  const old = getText(p); if (!old.includes('{{')) return false;
  const csN = kid(p, T.CS), cv = dv(csN.data), cs = [];
  for (let i = 0; i < csN.data.length; i += 8) cs.push([cv.getUint32(i, true), cv.getUint32(i + 4, true)]);
  let txt = '', last = 0; const moved = cs.map(c => c[0]);
  for (const m of old.matchAll(/\{\{(.+?)\}\}/g)) {
    if (!(m[1] in map)) throw new Error('값이 없는 자리표시자: ' + m[0]);
    txt += old.slice(last, m.index) + map[m[1]]; last = m.index + m[0].length;
    const d = map[m[1]].length - m[0].length;
    cs.forEach((c, i) => { if (c[0] >= last) moved[i] += d; });
  }
  txt += old.slice(last);
  cs.forEach((c, i) => { cv.setUint32(i * 8, moved[i], true); c[0] = moved[i]; });
  const u = new Uint8Array(txt.length * 2), uv = dv(u); for (let i = 0; i < txt.length; i++) uv.setUint16(i * 2, txt.charCodeAt(i), true);
  kid(p, T.TEXT).data = u;
  const pv = dv(p.data); pv.setUint32(0, ((pv.getUint32(0, true) & 0x80000000) | txt.length) >>> 0, true);
  // 줄나눔: 전각 1em, 반각 0.5em, 띄어쓰기 단위로 줄바꿈
  const ls = kid(p, T.LS), width = lsGet(p, 0, 28), y0 = lsGet(p, 0, 4), body = txt.slice(0, -1);
  const wOf = i => { let s = shapes[cs[0][1]]; for (const c of cs) if (c[0] <= i) s = shapes[c[1]]; return s.size * ((body.charCodeAt(i) < 128 ? .5 : 1) * s.ratio + s.spacing); };
  const wrap = byChar => {
    const st = [0]; let w = 0, sp = -1;
    for (let i = 0; i < body.length; i++) {
      const c = wOf(i), cur = st[st.length - 1];
      if (w + c > width && body[i] !== ' ') {
        let at = !byChar && sp > cur ? sp : i;
        while (byChar && at > cur + 1 && (/[)\]』”,.]/.test(body[at]) || /[(\[『“]/.test(body[at - 1]))) at--; // 줄 첫머리 금칙
        st.push(at); w = 0; for (let k = at; k < i; k++) w += wOf(k); sp = -1;
      }
      w += c; if (body[i] === ' ' && body.slice(st[st.length - 1], i).trim()) sp = i + 1;
    }
    return st;
  };
  // 기본은 어절 단위, 글자 단위로 나눌 때 줄 수가 줄면 글자 단위
  let starts = wrap(false); const alt = wrap(true); if (alt.length < starts.length) starts = alt;
  const seg = ls.data.slice(0, 36), nd = new Uint8Array(36 * starts.length);
  starts.forEach((s, i) => { nd.set(seg, i * 36); dv(nd).setUint32(i * 36, s, true); });
  ls.data = nd; pv.setUint16(16, starts.length, true); setY(p, y0);
  return true;
}

function splitTimings(s) { // 점검시기가 길면 쉼표 기준으로 여러 줄
  if (!s) return []; const em = t => [...t].reduce((a, c) => a + (c.charCodeAt(0) < 128 ? .5 : 1), 0), out = [];
  for (const t of s.split(/,\s*/)) { const l = out.length - 1; if (l >= 0 && em(out[l] + ', ' + t) <= 34) out[l] += ', ' + t; else out.push(t); }
  return out.map((t, i) => i < out.length - 1 ? t + ',' : t);
}

/* 표 */
function cellsOf(ctrl) { const cells = []; for (const k of ctrl.kids) { if (k.tag === T.LIST) cells.push({ list: k, paras: [] }); else if (k.tag === T.PH) cells[cells.length - 1].paras.push(k); } return cells; }
const rowOf = c => dv(c.list.data).getUint16(10, true), hOf = c => dv(c.list.data).getUint32(20, true);
function growTable(para, ctrl, d) { // 표 높이 변화를 개체와 줄에 반영
  if (!d) return;
  const v = dv(ctrl.data); v.setUint32(20, v.getUint32(20, true) + d, true);
  const l = dv(kid(para, T.LS).data);
  l.setInt32(8, l.getInt32(8, true) + d, true); l.setInt32(12, l.getInt32(12, true) + d, true); l.setInt32(16, l.getInt32(16, true) + Math.round(d * .85), true);
}
function addItemRows(para, ctrl, n) { // {{공종_표명}} 행을 공종 수만큼 복제
  const cells = cellsOf(ctrl), tRow = rowOf(cells.find(c => c.paras.some(p => getText(p).includes('{{공종_표명}}'))));
  const first = ctrl.kids.indexOf(cells.find(c => rowOf(c) === tRow).list), after = cells.find(c => rowOf(c) > tRow), end = ctrl.kids.indexOf(after.list);
  const tpl = ctrl.kids.slice(first, end), h = hOf(cells.find(c => rowOf(c) === tRow)), perRow = tpl.filter(k => k.tag === T.LIST).length;
  cells.filter(c => rowOf(c) > tRow).forEach(c => dv(c.list.data).setUint16(10, rowOf(c) + n - 1, true));
  const rows = [];
  for (let r = 0; r < n; r++) for (const k of tpl.map(clone)) { if (k.tag === T.LIST) dv(k.data).setUint16(10, tRow + r, true); rows.push(k); }
  ctrl.kids.splice(first, tpl.length, ...rows);
  const t = kid(ctrl, T.TABLE), R = dv(t.data).getUint16(4, true), at = 18 + tRow * 2;
  const nd = new Uint8Array(t.data.length + (n - 1) * 2); nd.set(t.data.slice(0, at));
  for (let r = 0; r < n; r++) dv(nd).setUint16(at + r * 2, perRow, true);
  nd.set(t.data.slice(at + 2), at + n * 2); dv(nd).setUint16(4, R + n - 1, true); t.data = nd;
  growTable(para, ctrl, h * (n - 1));
  return tRow;
}
function fillTable(para, ctrl, data, shapes) {
  let tRow = null;
  if (cellsOf(ctrl).some(c => c.paras.some(p => getText(p).includes('{{공종_표명}}')))) tRow = addItemRows(para, ctrl, data.items.length);
  const cells = cellsOf(ctrl), need = {};
  for (const c of cells) {
    const r = rowOf(c), it = tRow !== null && r >= tRow && r < tRow + data.items.length ? { ...data, ...data.items[r - tRow] } : data;
    let changed = false; for (const p of c.paras) changed = fillPara(p, it, shapes) || changed;
    let y = 0; for (const p of c.paras) { setY(p, y); y += contentH(p) + lsGet(p, lsCount(p) - 1, 20); }
    const lastP = c.paras[c.paras.length - 1], h = y - lsGet(lastP, lsCount(lastP) - 1, 20) + 566;
    if (changed && c.paras.some(p => lsCount(p) > 1) && dv(c.list.data).getUint16(14, true) === 1 && h > hOf(c)) need[r] = Math.max(need[r] ?? 0, h);
  }
  for (const [r, h] of Object.entries(need)) {
    const rc = cells.filter(c => rowOf(c) === +r), cur = Math.max(...rc.map(hOf));
    if (h > cur) { rc.forEach(c => dv(c.list.data).setUint32(20, h, true)); growTable(para, ctrl, h - cur); }
  }
}

/* 쪽 배치: 넘치는 조항은 조 제목부터 다음 쪽으로 */
function layout(paras, gaps) {
  const isTop = i => i === 0 || (paras[i].data[11] & BREAK_PAGE), blank = p => !p.kids.some(k => k.tag === T.TEXT);
  for (let guard = 0; guard < 60; guard++) {
    let y = 0, start = 0, redo = false;
    for (let i = 0; i < paras.length; i++) {
      if (isTop(i)) { y = 0; start = i; }
      setY(paras[i], y);
      if (y + contentH(paras[i]) > PAGE_H) {
        if (blank(paras[i])) { paras.splice(i, 1); gaps.splice(i, 1); redo = true; break; }
        let h = i; while (h > start && !/^제\d+조/.test(getText(paras[h]))) h--;
        if (h === start) h = i;
        if (h > start) { paras[h].data[11] |= BREAK_PAGE; redo = true; break; }
      }
      y += contentH(paras[i]) + gaps[i];
    }
    if (!redo) return;
  }
}

/* ───────── 3. 계약서 생성 ───────── */
export function fillContract(templateBytes, input) {
  const data = buildData(input), cfb = CFB.read(templateBytes, { type: templateBytes instanceof Uint8Array ? 'buffer' : 'array' });
  const get = n => Uint8Array.from(CFB.find(cfb, n).content), put = (n, b) => { const e = CFB.find(cfb, n); e.content = b; e.size = b.length; };
  const shapes = readCharShapes(pako.inflateRaw(get('/DocInfo'))), root = parse(pako.inflateRaw(get('/BodyText/Section0')));

  // 문단 뒤 간격을 템플릿에서 기억
  let paras = root.kids.filter(k => k.tag === T.PH);
  let gaps = paras.map((p, i) => { const n = paras[i + 1]; if (!n || (n.data[11] & BREAK_PAGE)) return lsGet(p, lsCount(p) - 1, 20); return lsGet(n, 0, 4) - lsGet(p, 0, 4) - contentH(p); });

  // 제3조 점검항목 2줄(항목명, 점검시기) 복제
  const a = paras.findIndex(p => getText(p).includes('{{공종_본문명}}')), np = [], ng = [];
  const push = (k, vals, contd) => {
    const c = clone(paras[k]);
    if (contd) { const t = dv(kid(c, T.TEXT).data), q = getText(c).indexOf('-'); t.setUint16(q * 2, 32, true); } // 이어지는 줄은 '-' 생략
    fillPara(c, { ...data, ...vals }, shapes); np.push(c); ng.push(gaps[k]);
  };
  for (const it of data.items) {
    push(a, it);
    splitTimings(it.점검시기).forEach((t, i) => push(a + 1, { ...it, 점검시기: t }, i > 0));
  }
  paras.splice(a, 2, ...np); gaps.splice(a, 2, ...ng);

  for (const p of paras) {
    fillPara(p, data, shapes);
    for (const c of p.kids) if (c.tag === T.CTRL && kid(c, T.TABLE)) fillTable(p, c, data, shapes);
  }
  layout(paras, gaps); root.kids = paras;

  const body = serialize(root);
  put('/BodyText/Section0', pako.deflateRaw(body, { level: 9 }));
  const prv = `용역계약서\r\n용역명 : ${data.공사명} 정기안전점검 용역\r\n`, pb = new Uint8Array(prv.length * 2);
  for (let i = 0; i < prv.length; i++) dv(pb).setUint16(i * 2, prv.charCodeAt(i), true);
  put('/PrvText', pb);
  // cfb 라이브러리가 저장할 때 끼워 넣는 표식 스트림(Sh33tJ5)을 막아 원본 구조를 유지
  const find = CFB.find; let out;
  CFB.find = (c, n) => /Sh33tJ5$/.test(n) ? {} : find(c, n);
  try { out = CFB.write(cfb, { type: 'array' }); } finally { CFB.find = find; }
  return { bytes: Uint8Array.from(out), filename: data.filename, data };
}
