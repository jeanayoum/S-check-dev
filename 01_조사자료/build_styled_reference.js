// reference.docx 템플릿 빌더 + 전체 .md → .docx 일괄 변환
// - 여백: 좁게 (0.5 inch / 720 twips 전방위)
// - 폰트: Pretendard (ascii/eastAsia/hAnsi/cs 전부)
// - 단락 뒤 간격: 0 (docDefaults + BodyText 계열)

const fs = require('fs');
const path = require('path');
const { execSync } = require('child_process');
const JSZip = require('jszip');

const ROOT = 'c:/Users/inx00/OneDrive/! AI-output/S-check dev';
const REF_DEFAULT = path.join(ROOT, '01_조사자료', '_reference_default.docx');
const REF_STYLED  = path.join(ROOT, '01_조사자료', '_reference_styled.docx');

const TARGETS = [
  ['01_조사자료', '20260417_KOSHA자료_체크리스트_적용가능성_평가.md'],
  ['01_조사자료', '20260417_경쟁제품_딥다이브.md'],
  ['01_조사자료', '20260417_산업현장_시설관리앱_시장조사.md'],
  ['01_조사자료', '20260417_업종_대분류_조인매트릭스.md'],
  ['02_기획문서', '20260417_C안_하이브리드_설계_및_서비스플로우.md'],
  ['02_기획문서', '20260417_MVP_팀구성_예산계획.md'],
  ['02_기획문서', '20260417_페르소나_가설.md'],
  ['02_기획문서', '20260417_페르소나_검증_인터뷰_가이드.md'],
  ['03_요구사항', '20260417_KOSHA_커버리지_매트릭스.md'],
];

async function buildStyledReference() {
  const zip = await JSZip.loadAsync(fs.readFileSync(REF_DEFAULT));

  // --- 1) styles.xml ---
  let styles = await zip.file('word/styles.xml').async('string');

  // (a) docDefaults rFonts → Pretendard
  styles = styles.replace(
    /<w:rFonts\s+w:asciiTheme="minorHAnsi"[^/]*\/>/,
    '<w:rFonts w:ascii="Pretendard" w:hAnsi="Pretendard" w:eastAsia="Pretendard" w:cs="Pretendard"/>'
  );

  // (b) docDefaults pPrDefault spacing after 200 → 0
  styles = styles.replace(
    /<w:pPrDefault>\s*<w:pPr>\s*<w:spacing w:after="200"\s*\/>\s*<\/w:pPr>\s*<\/w:pPrDefault>/,
    '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault>'
  );

  // (c) BodyText, FirstParagraph, Compact 등 본문 스타일의 spacing before/after 제거
  //    패턴: <w:spacing w:before="NNN" w:after="NNN"/> → 삭제
  styles = styles.replace(
    /<w:spacing w:before="\d+"\s+w:after="\d+"\s*\/>/g,
    '<w:spacing w:before="0" w:after="0"/>'
  );

  zip.file('word/styles.xml', styles);

  // --- 2) document.xml: sectPr에 pgSz + pgMar 추가 ---
  let doc = await zip.file('word/document.xml').async('string');

  // 기존 sectPr에 pgMar가 없으면 추가. pgSz도 명시 (A4)
  doc = doc.replace(
    /<w:sectPr>([\s\S]*?)<\/w:sectPr>/,
    (match, inner) => {
      let newInner = inner;
      if (!/<w:pgSz/.test(newInner)) {
        newInner = '<w:pgSz w:w="11906" w:h="16838"/>' + newInner;
      }
      if (!/<w:pgMar/.test(newInner)) {
        newInner += '<w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="720" w:footer="720" w:gutter="0"/>';
      }
      return '<w:sectPr>' + newInner + '</w:sectPr>';
    }
  );

  zip.file('word/document.xml', doc);

  // 저장
  const buf = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  fs.writeFileSync(REF_STYLED, buf);
  console.log('[OK] reference template:', REF_STYLED);
}

function convertAll() {
  for (const [folder, name] of TARGETS) {
    const mdPath = path.join(ROOT, folder, name);
    const outPath = mdPath.replace(/\.md$/, '.docx');
    if (!fs.existsSync(mdPath)) {
      console.log('[SKIP·없음]', mdPath);
      continue;
    }
    const cmd = `pandoc "${mdPath}" -o "${outPath}" --from=gfm --to=docx --reference-doc="${REF_STYLED}"`;
    try {
      execSync(cmd, { stdio: 'inherit' });
      console.log('[OK]', folder + '/' + name.replace(/\.md$/, '.docx'));
    } catch (e) {
      console.error('[FAIL]', name, e.message);
    }
  }
}

(async () => {
  await buildStyledReference();
  convertAll();
})();
