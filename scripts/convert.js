/**
 * 엑셀 → JSON 변환 스크립트
 *
 * 사용법:
 *   npm run convert
 *
 * 입력:  data/orders.xlsx
 * 출력:  data/sales.json
 */

const XLSX = require('xlsx');
const fs   = require('fs');
const path = require('path');

const INPUT  = path.join(__dirname, '../data/orders.xlsx');
const OUTPUT = path.join(__dirname, '../data/sales.json');

// ── 컬럼명 ────────────────────────────────────
const COL = {
  date:     '주문일',
  office:   '주문회원',
  item:     '상품명',
  option:   '옵션명',
  category: '카테고리',
  amount:   '결제금액',
  qty:      '수량',
  benefit:  '급여구분',
  dist:     '유통구분',
};

// ── Excel 시리얼 날짜 변환 ────────────────────
function excelSerialToDate(serial) {
  // Excel 시리얼: 1900년 1월 1일 = 1 (윤년 버그 보정 포함)
  const utc = (serial - 25569) * 86400 * 1000;
  return new Date(utc);
}

// ── 날짜 파싱 → { year, month } ──────────────
function parseDate(val) {
  if (val == null || val === '') return null;

  // 숫자 → Excel 시리얼
  if (typeof val === 'number') {
    if (val < 1000) return null; // 너무 작은 값 제외
    const d = excelSerialToDate(val);
    if (isNaN(d)) return null;
    return { year: d.getUTCFullYear(), month: d.getUTCMonth() + 1 };
  }

  // 문자열 파싱
  const s = String(val).trim();

  // YYYY-MM-DD 또는 YYYY.MM.DD 또는 YYYY/MM/DD
  const m1 = s.match(/^(\d{4})[-./](\d{1,2})[-./](\d{1,2})/);
  if (m1) {
    const year = +m1[1], month = +m1[2];
    if (year >= 2000 && year <= 2100 && month >= 1 && month <= 12)
      return { year, month };
  }

  // YYYYMMDD
  const m2 = s.match(/^(\d{4})(\d{2})(\d{2})/);
  if (m2) {
    const year = +m2[1], month = +m2[2];
    if (year >= 2000 && year <= 2100 && month >= 1 && month <= 12)
      return { year, month };
  }

  return null;
}

// ── 금액 파싱 ─────────────────────────────────
function parseMoney(val) {
  if (val == null || val === '') return 0;
  if (typeof val === 'number') return val;
  const n = Number(String(val).replace(/[,\s₩원]/g, ''));
  return isNaN(n) ? 0 : n;
}

function str(val) {
  return (val == null ? '' : String(val)).trim();
}

// ── 실행 ─────────────────────────────────────
if (!fs.existsSync(INPUT)) {
  console.error('[오류] 파일 없음:', INPUT);
  console.error('→ data/orders.xlsx 를 넣고 다시 실행하세요.');
  process.exit(1);
}

console.log('파일 읽는 중 (대용량은 시간이 걸릴 수 있습니다)...');
const wb = XLSX.readFile(INPUT, {
  cellDates: false,   // 날짜를 시리얼 숫자로 받아 직접 파싱 (대용량에서 안정적)
  cellNF:    false,   // 숫자 포맷 비활성화
  cellHTML:  false,   // HTML 비활성화
  sheetRows: 0,       // 전체 행 읽기
});

// 시트 목록 출력
console.log('[시트 목록]', wb.SheetNames.join(', '));

const sheetName = wb.SheetNames.includes('data') ? 'data' : wb.SheetNames[0];
console.log('[사용 시트]', sheetName);
const ws   = wb.Sheets[sheetName];
const rows = XLSX.utils.sheet_to_json(ws, { defval: '', raw: true });
console.log(`총 ${rows.length.toLocaleString()}행 처리 시작...`);

// 실제 컬럼명 출력
if (rows.length > 0) {
  console.log('[컬럼 확인]', Object.keys(rows[0]).join(' | '));
} else {
  console.error('[오류] 첫 번째 시트에 데이터가 없습니다.');
  process.exit(1);
}

const result  = [];
let skipped   = 0;
let dateErrs  = 0;
const LOG_INTERVAL = 50000;

for (let i = 0; i < rows.length; i++) {
  if (i > 0 && i % LOG_INTERVAL === 0) {
    console.log(`  ${i.toLocaleString()}행 처리 중... (저장: ${result.length.toLocaleString()}건)`);
  }

  const r = rows[i];
  const dateInfo = parseDate(r[COL.date]);

  if (!dateInfo) {
    // 첫 5개 날짜 오류만 출력 (디버깅용)
    if (dateErrs < 5) {
      console.warn(`  [날짜 파싱 실패] 행 ${i+2}: "${r[COL.date]}" (타입: ${typeof r[COL.date]})`);
    }
    dateErrs++;
    skipped++;
    continue;
  }

  result.push({
    year:     dateInfo.year,
    month:    dateInfo.month,
    office:   str(r[COL.office])   || '(미지정)',
    item:     str(r[COL.item])     || '(미분류)',
    option:   str(r[COL.option]),
    category: str(r[COL.category]) || '(미분류)',
    amount:   parseMoney(r[COL.amount]),
    qty:      Number(r[COL.qty]) || 1,
    benefit:  str(r[COL.benefit]),
    dist:     str(r[COL.dist]),
  });
}

if (result.length === 0) {
  console.error('\n[실패] 저장된 데이터가 없습니다.');
  console.error(`날짜 파싱 실패: ${dateErrs}건`);
  console.error('→ 위의 [날짜 파싱 실패] 메시지에서 실제 값과 타입을 확인하세요.');
  process.exit(1);
}

const output = { generated: new Date().toISOString(), count: result.length, rows: result };
fs.writeFileSync(OUTPUT, JSON.stringify(output));

const sizeKB = (fs.statSync(OUTPUT).size / 1024).toFixed(0);
console.log(`\n완료: ${result.length.toLocaleString()}건 저장 → ${OUTPUT} (${(sizeKB/1024).toFixed(1)} MB)`);
if (skipped > 0) console.log(`제외: ${skipped}행 (날짜 없음/파싱 실패)`);
