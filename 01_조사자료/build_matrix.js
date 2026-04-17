// 업종(KSIC) × 체크리스트 대분류 조인 매트릭스 생성 스크립트
// 실행: cd "01_조사자료" && node build_matrix.js
// 산출:
//   - 20260417_업종_대분류_조인매트릭스.xlsx (Sheet1~4)
//   - 20260417_업종_대분류_조인매트릭스.md (Node에서 직접 쓰지 않음 - 매트릭스 가독용으로 MD는 별도 작성)
//
// 데이터 설계 원칙:
// - 각 업종의 "주요 위험요인 / 대표 사고유형 / KOSHA 주요 자료"를 10 대분류로 매핑.
// - 관련도: '●' 핵심, '◐' 중요, '○' 보조, '—' 비적용
// - 페르소나: 1=P1 반장, 2=P2 공무팀장, 3=P3 HSE, 4=P4 공장장, 5=P5 IT, 6=P6 외부점검
// - 대분류별 디폴트 주페르소나(업종 특화로 조정):
//     작업장 환경: 1,3   기계·설비: 2   전기 안전: 2   화학물질: 3   화재·폭발: 3
//     밀폐공간: 3       보호구: 1     비상대응: 3   근로자 건강: 3   관리체계: 3,4

const ExcelJS = require('exceljs');
const fs = require('fs');

const CATEGORIES = [
  '작업장 환경', '기계·설비', '전기 안전', '화학물질', '화재·폭발',
  '밀폐공간', '보호구', '비상대응', '근로자 건강', '관리체계'
];

// 각 업종 행: {code, name, cells: [관련도, 관련도, ... × 10], personas: [문자열 × 10]}
// 관련도 코드: 'C'=● 핵심, 'I'=◐ 중요, 'M'=○ 보조, 'N'=—
// persona: '1' '3' '1,3' 등 문자열
const SYMBOL = { C: '●', I: '◐', M: '○', N: '—' };
const FILL = {
  C: 'FFFFC7CE', // 연한 빨강
  I: 'FFFFF2CC', // 연한 노랑
  M: 'FFEAEAEA', // 연한 회색
  N: null
};

const industries = [
  // code, name,
  //                     작환  기계  전기  화학  화재  밀폐  보호  비상  건강  관리
  { code: 'C10', name: '식료품 제조업',
    cells:    ['I','C','I','I','I','C','C','I','C','I'],
    personas: ['1,3','2','2','3','3','3','1','3','3','3,4'] },
  { code: 'C11', name: '음료 제조업',
    cells:    ['I','C','I','I','I','C','C','I','I','I'],
    personas: ['1,3','2','2','3','3','3','1','3','3','3,4'] },
  { code: 'C12', name: '담배 제조업',
    cells:    ['C','I','I','I','I','M','I','I','C','I'],
    personas: ['1,3','2','2','3','3','3','1','3','3','3,4'] },
  { code: 'C13', name: '섬유제품 제조업(의복제외)',
    cells:    ['C','C','I','C','I','M','C','I','C','I'],
    personas: ['1,3','2','2','3','3','3','1','3','3','3,4'] },
  { code: 'C14', name: '의복·의복 액세서리·모피제품 제조업',
    cells:    ['I','C','I','I','I','M','C','I','C','I'],
    personas: ['1,3','2','2','3','3','3','1','3','3','3,4'] },
  { code: 'C15', name: '가죽·가방·신발 제조업',
    cells:    ['C','I','I','C','C','M','C','I','C','I'],
    personas: ['1,3','2','2','3','3','3','1','3','3','3,4'] },
  { code: 'C16', name: '목재·나무제품 제조업(가구제외)',
    cells:    ['C','C','I','I','C','M','C','I','I','I'],
    personas: ['1,3','2','2','3','3','3','1','3','3','3,4'] },
  { code: 'C17', name: '펄프·종이·종이제품 제조업',
    cells:    ['C','C','I','C','I','C','C','I','I','I'],
    personas: ['1,3','2','2','3','3','3','1','3','3','3,4'] },
  { code: 'C18', name: '인쇄 및 기록매체 복제업',
    cells:    ['I','C','I','C','C','M','C','I','I','I'],
    personas: ['1,3','2','2','3','3','3','1','3','3','3,4'] },
  { code: 'C19', name: '코크스·연탄·석유정제품 제조업',
    cells:    ['I','I','C','C','C','C','C','C','I','C'],
    personas: ['1,3','2','2','3','3','3','1','3','3','3,4'] },
  { code: 'C20', name: '화학물질·화학제품 제조업(의약품제외)',
    cells:    ['I','I','C','C','C','C','C','C','C','C'],
    personas: ['1,3','2','2','3','3','3','1','3','3','3,4'] },
  { code: 'C21', name: '의료용 물질·의약품 제조업',
    cells:    ['C','I','I','C','I','C','C','I','C','C'],
    personas: ['1,3','2','2','3','3','3','1','3','3','3,4'] },
  { code: 'C22', name: '고무·플라스틱제품 제조업',
    cells:    ['C','C','I','I','C','M','C','I','I','I'],
    personas: ['1,3','2','2','3','3','3','1','3','3','3,4'] },
  { code: 'C23', name: '비금속 광물제품 제조업',
    cells:    ['C','C','I','I','C','I','C','I','C','I'],
    personas: ['1,3','2','2','3','3','3','1','3','3','3,4'] },
  { code: 'C24', name: '1차 금속 제조업',
    cells:    ['C','C','I','I','C','I','C','C','C','C'],
    personas: ['1,3','2','2','3','3','3','1','3','3','3,4'] },
  { code: 'C25', name: '금속가공제품 제조업(기계·가구제외)',
    cells:    ['C','C','I','C','C','I','C','I','C','C'],
    personas: ['1,3','2','2','3','3','3','1','3','3','3,4'] },
  { code: 'C26', name: '전자부품·컴퓨터·영상·음향·통신장비 제조업',
    cells:    ['C','I','C','C','C','C','C','C','C','C'],
    personas: ['1,3','2','2','3','3','3','1','3','3','3,4'] },
  { code: 'C27', name: '의료·정밀·광학기기·시계 제조업',
    cells:    ['I','I','I','C','I','M','C','I','C','I'],
    personas: ['1,3','2','2','3','3','3','1','3','3','3,4'] },
  { code: 'C28', name: '전기장비 제조업',
    cells:    ['I','C','C','C','C','M','C','C','C','C'],
    personas: ['1,3','2','2','3','3','3','1','3','3','3,4'] },
  { code: 'C29', name: '기타 기계·장비 제조업',
    cells:    ['C','C','I','I','I','I','C','I','I','I'],
    personas: ['1,3','2','2','3','3','3','1','3','3','3,4'] },
  { code: 'C30', name: '자동차·트레일러 제조업',
    cells:    ['C','C','C','C','C','I','C','C','C','C'],
    personas: ['1,3','2','2','3','3','3','1','3','3','3,4'] },
  { code: 'C31', name: '기타 운송장비 제조업',
    cells:    ['C','C','I','C','C','C','C','C','I','C'],
    personas: ['1,3','2','2','3','3','3','1','3','3','3,4'] },
  { code: 'C32', name: '가구 제조업',
    cells:    ['C','C','I','C','C','M','C','I','I','I'],
    personas: ['1,3','2','2','3','3','3','1','3','3','3,4'] },
  { code: 'C33', name: '기타 제품 제조업',
    cells:    ['I','I','I','I','I','M','I','I','I','I'],
    personas: ['1,3','2','2','3','3','3','1','3','3','3,4'] },
  { code: 'C34', name: '산업용 기계·장비 수리업',
    cells:    ['I','C','C','I','I','C','C','C','I','C'],
    personas: ['1,3','2','2','3','3','3','1','3','3','3,4'] },
];

// 업종별 Top3 대분류(● 위주, 많으면 ● 중 "대표" 선택) 산출
function top3ForIndustry(ind) {
  const ranked = ind.cells.map((c, i) => ({ cat: CATEGORIES[i], rel: c, idx: i }));
  // 우선순위: ● > ◐ > ○ > —
  const order = { C: 0, I: 1, M: 2, N: 3 };
  ranked.sort((a, b) => order[a.rel] - order[b.rel]);
  return ranked.slice(0, 3);
}

// 대분류별 Top5 업종(●가 포함된 업종) 및 지배 페르소나
function top5ForCategory(catIdx) {
  const list = industries
    .map(ind => ({ code: ind.code, name: ind.name, rel: ind.cells[catIdx], persona: ind.personas[catIdx] }))
    .filter(r => r.rel === 'C' || r.rel === 'I')
    .sort((a, b) => {
      const ord = { C: 0, I: 1 };
      return ord[a.rel] - ord[b.rel];
    })
    .slice(0, 5);
  return list;
}

(async () => {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'S-check';
  wb.created = new Date();

  const border = {
    top: { style: 'thin', color: { argb: 'FFAAAAAA' } },
    left: { style: 'thin', color: { argb: 'FFAAAAAA' } },
    bottom: { style: 'thin', color: { argb: 'FFAAAAAA' } },
    right: { style: 'thin', color: { argb: 'FFAAAAAA' } },
  };
  const headerFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E78' } };
  const headerFont = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11, name: '맑은 고딕' };
  const cellFont = { size: 10, name: '맑은 고딕' };

  // ===== Sheet1: 매트릭스 =====
  const ws1 = wb.addWorksheet('매트릭스', { views: [{ state: 'frozen', xSplit: 2, ySplit: 1 }] });
  const headerRow = ['KSIC', '업종명', ...CATEGORIES];
  ws1.addRow(headerRow);
  // 열 폭
  ws1.getColumn(1).width = 7;
  ws1.getColumn(2).width = 32;
  for (let i = 3; i <= 12; i++) ws1.getColumn(i).width = 11;

  industries.forEach(ind => {
    const row = [ind.code, ind.name];
    for (let i = 0; i < 10; i++) {
      const rel = ind.cells[i];
      const sym = SYMBOL[rel];
      row.push(rel === 'N' ? '—' : `${sym}/${ind.personas[i]}`);
    }
    ws1.addRow(row);
  });

  // 스타일
  const hdr = ws1.getRow(1);
  hdr.height = 30;
  hdr.eachCell(c => {
    c.fill = headerFill;
    c.font = headerFont;
    c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    c.border = border;
  });
  for (let r = 2; r <= ws1.rowCount; r++) {
    const row = ws1.getRow(r);
    row.height = 24;
    const ind = industries[r - 2];
    row.eachCell({ includeEmpty: true }, (c, colNumber) => {
      c.font = cellFont;
      c.border = border;
      c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
      if (colNumber === 2) c.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
      if (colNumber >= 3 && colNumber <= 12) {
        const rel = ind.cells[colNumber - 3];
        const fg = FILL[rel];
        if (fg) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fg } };
      }
    });
  }

  // ===== Sheet2: 범례 =====
  const ws2 = wb.addWorksheet('범례', { views: [{ state: 'frozen', ySplit: 1 }] });
  ws2.columns = [
    { header: '구분', key: 'k', width: 14 },
    { header: '코드', key: 'c', width: 10 },
    { header: '의미', key: 'm', width: 60 },
  ];
  const legendRows = [
    ['관련도', '●', '핵심(Critical) — 해당 업종의 주요 위험요인이 이 대분류에 집중됨. 필수 점검.'],
    ['관련도', '◐', '중요(Important) — 일반 위험 수준. 공통 점검 범위.'],
    ['관련도', '○', '보조(Minor) — 비중이 낮음. 추가 점검 옵션.'],
    ['관련도', '—', '비적용(N/A) — 해당 업종에서 실질적 의미 없음.'],
    ['페르소나', '1', 'P1 현장 반장 — 점검 수행자'],
    ['페르소나', '2', 'P2 공무팀장 — 설비·보전 관리자'],
    ['페르소나', '3', 'P3 HSE 담당 — 안전보건관리자'],
    ['페르소나', '4', 'P4 공장장 — 의사결정자(경영책임자)'],
    ['페르소나', '5', 'P5 경영지원·IT 담당'],
    ['페르소나', '6', 'P6 외부 점검자(용역·협력업체)'],
    ['셀 표기', '●/3', '예: 핵심 등급이며 P3가 주 수행자'],
    ['셀 표기', '◐/1,3', '예: 중요 등급이며 P1·P3 공동 수행'],
    ['배경색', '연한 빨강', '●(핵심) 셀'],
    ['배경색', '연한 노랑', '◐(중요) 셀'],
    ['배경색', '연한 회색', '○(보조) 셀'],
  ];
  legendRows.forEach(r => ws2.addRow({ k: r[0], c: r[1], m: r[2] }));
  const h2 = ws2.getRow(1);
  h2.eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center' }; c.border = border; });
  for (let r = 2; r <= ws2.rowCount; r++) {
    ws2.getRow(r).eachCell(c => { c.font = cellFont; c.border = border; c.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true }; });
  }

  // ===== Sheet3: 업종별 요약 =====
  const ws3 = wb.addWorksheet('업종별 요약', { views: [{ state: 'frozen', ySplit: 1 }] });
  ws3.columns = [
    { header: 'KSIC', key: 'code', width: 7 },
    { header: '업종명', key: 'name', width: 32 },
    { header: 'Top1', key: 't1', width: 16 },
    { header: 'Top2', key: 't2', width: 16 },
    { header: 'Top3', key: 't3', width: 16 },
    { header: '주페르소나 조합', key: 'persona', width: 22 },
    { header: '요약', key: 'summary', width: 60 },
  ];
  const industrySummaries = {
    C10: '냉동·암모니아·컨베이어 협착이 축. 밀폐공간(탱크·냉동고)과 위생·근골격계 비중 높음.',
    C11: 'CO2·N2 퍼징 질식이 최우선. 발효조·세병기 중심 밀폐/기계.',
    C12: '담배분진·니코틴 흡입 등 보건유해가 축. 기계 협착은 중간 수준.',
    C13: '염색 화학약품·고온 스팀·방적기 말림이 3대 축.',
    C14: '봉제·반복동작 근골격계, 다리미 화상, 재봉기 찔림.',
    C15: '유기용제 중독·접착제 화재·프레스 협착의 3각 위험.',
    C16: '목분진 폭발이 결정적 — 화재·폭발 및 기계가 동시에 핵심.',
    C17: '롤러 협착·증기 화상·염소 가스·대형 설비 추락. 밀폐공간 함께.',
    C18: '유기용제 화재·중독이 축. 인쇄기 협착 상존.',
    C19: '정유 — 폭발·중독·밀폐·방폭·PSM 모두 핵심.',
    C20: '화학 — 전 대분류 동시 핵심. 중처법·PSM 최우선.',
    C21: '제약·바이오 — 클린룸 질소 질식·유기용제·클린룸·관리체계가 축.',
    C22: '사출기 협착·용융수지 화상·유증기 화재.',
    C23: '고온로 화상·결정형 유리규산 분진(규폐증)·중량물 낙하.',
    C24: '제철·제강 — 용융금속·CO 중독·크레인·고온이 전 영역 핵심.',
    C25: '프레스 협착·용접 화재·도금 유해가스 — 종합 위험 고밀도.',
    C26: '반도체 — 특수가스·HF·클린룸·정전기·방사선. 화학과 전기가 동시 핵심.',
    C27: '의료·정밀 — 레이저·유기용제·근골격계. 비교적 완만.',
    C28: '배터리 열폭주·납·카드뮴·감전·권선기. 화재·전기 축.',
    C29: '공작기계 말림·크레인·지게차 충돌이 축.',
    C30: '자동차 — 로봇·프레스·스팟용접·도장. 전 대분류 고밀도.',
    C31: '조선·철도 — 추락·밀폐공간(탱크)·용접 화재·페인트.',
    C32: '가구 — 목분진 폭발·도장 VOCs·목재가공기.',
    C33: '소규모 다품종 — 모든 대분류가 중간 수준. 비정형 위험.',
    C34: '수리업 — LOTO 미흡 감전·밀폐공간 정비·고소작업이 축.',
  };
  industries.forEach(ind => {
    const t3 = top3ForIndustry(ind);
    const personaSet = new Set();
    ind.personas.forEach(p => p.split(',').forEach(x => personaSet.add(x.trim())));
    ws3.addRow({
      code: ind.code, name: ind.name,
      t1: `${SYMBOL[t3[0].rel]} ${t3[0].cat}`,
      t2: `${SYMBOL[t3[1].rel]} ${t3[1].cat}`,
      t3: `${SYMBOL[t3[2].rel]} ${t3[2].cat}`,
      persona: [...personaSet].sort().join(','),
      summary: industrySummaries[ind.code] || ''
    });
  });
  const h3 = ws3.getRow(1);
  h3.height = 28;
  h3.eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true }; c.border = border; });
  for (let r = 2; r <= ws3.rowCount; r++) {
    ws3.getRow(r).eachCell(c => { c.font = cellFont; c.border = border; c.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true }; });
  }

  // ===== Sheet4: 대분류별 요약 =====
  const ws4 = wb.addWorksheet('대분류별 요약', { views: [{ state: 'frozen', ySplit: 1 }] });
  ws4.columns = [
    { header: '대분류', key: 'cat', width: 14 },
    { header: 'Top5 업종(● 우선)', key: 'top5', width: 80 },
    { header: '지배 페르소나', key: 'persona', width: 18 },
    { header: '비고', key: 'note', width: 50 },
  ];
  const catNotes = [
    '정리정돈·조명·환기·소음·분진 등 기본 위생. 모든 업종 공통, 분진 강 업종 ●.',
    '방호장치·LOTO·컨베이어·프레스·크레인 — 기계 집약 업종 ●.',
    '접지·ELCB·방폭·정전기 — 방폭지역 보유·배터리·반도체 업종 ●.',
    'MSDS·보관·국소배기·특수건강진단 — 화학 취급 업종 ●.',
    '소화·방화구획·용접 화기·분진폭발·가연성가스 — 인화성·분진·배터리 ●.',
    '탱크·발효조·클린룸 질소·선체 블록 등 밀폐공간 보유 업종 한정 ●.',
    '안전모·장갑·안전화·마스크·안전화 — 전 제조업 상시 ●.',
    '비상계획·비상연락·AED·대피훈련 — 대형·고위험 업종 ●.',
    '일반·특수건강진단·근골격계·직무스트레스·모성보호 — 반복·유해물질 노출 업종 ●.',
    '조직·위험성평가·산안위·교육·도급·기록 — 대기업·고위험 업종 ●. 중처법 축.',
  ];
  const catPersonaDominant = [
    '1,3', '2', '2', '3', '3', '3', '1', '3', '3', '3,4'
  ];
  CATEGORIES.forEach((cat, i) => {
    const top5 = top5ForCategory(i);
    const top5Str = top5.map(r => `${SYMBOL[r.rel]} ${r.code} ${r.name}`).join(' / ');
    ws4.addRow({
      cat,
      top5: top5Str,
      persona: catPersonaDominant[i],
      note: catNotes[i]
    });
  });
  const h4 = ws4.getRow(1);
  h4.height = 28;
  h4.eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true }; c.border = border; });
  for (let r = 2; r <= ws4.rowCount; r++) {
    ws4.getRow(r).eachCell(c => { c.font = cellFont; c.border = border; c.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true }; });
  }

  const outXlsx = 'c:/Users/inx00/OneDrive/! AI-output/S-check dev/01_조사자료/20260417_업종_대분류_조인매트릭스.xlsx';
  await wb.xlsx.writeFile(outXlsx);
  console.log('OK XLSX:', outXlsx);

  // ===== 분포 통계 =====
  const stat = { C: 0, I: 0, M: 0, N: 0 };
  const perIndRed = [];
  industries.forEach(ind => {
    const cc = ind.cells.filter(x => x === 'C').length;
    perIndRed.push({ code: ind.code, name: ind.name, red: cc });
    ind.cells.forEach(x => stat[x]++);
  });
  perIndRed.sort((a, b) => b.red - a.red);
  console.log('셀 분포:', stat);
  console.log('● Top6 업종:', perIndRed.slice(0, 6));
  // 대분류별 ● 분포
  const perCatRed = CATEGORIES.map((c, i) => ({
    cat: c,
    red: industries.filter(ind => ind.cells[i] === 'C').length,
    imp: industries.filter(ind => ind.cells[i] === 'I').length,
  }));
  perCatRed.sort((a, b) => b.red - a.red);
  console.log('대분류 ● 분포 상위:', perCatRed);
})();
