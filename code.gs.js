/**
 * 민주쌤의 반편성 도구 (Google Apps Script)
 * - 현재 반 개수 및 진급 반 개수 동적 설정
 * - 담임교사 수합 엑셀(.xlsx) 파일 업로드 시 [메인 시트] 및 [🔗 분리 조건 설정] 자동 취합
 * - 전년도 동학급 중복 최소화, 성적/특이사항 균등 분산, 분리/쌍둥이 조건 및 동명이인 자동 격리
 */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('민주쌤의 반편성 도구')
    .addItem('1️⃣ [수합 전] 명단 수합용 기본 디자인 세팅 (현재반/진급반 설정)', 'setupInitialEnvironment')
    .addItem('📥 [수합 중] 반편성 엑셀 파일(.xlsx) 업로드 및 자동 취합', 'openExcelUploadModal')
    .addSeparator()
    .addItem('2️⃣ [수합 후] 최종 반편성 마법사 가동 (수동 조율 실시간 연동)', 'runFinalClassDistributor')
    .addToUi();
}

/**
 * [엑셀 업로드 모달 열기]
 * - 드라이브 API(Advanced Drive Service) 없이도 브라우저 내 SheetJS로 엑셀을 파싱하여 메인 시트에 즉시 반영
 */
function openExcelUploadModal() {
  const htmlContent = `
<!DOCTYPE html>
<html lang="ko">
<head>
  <meta charset="UTF-8">
  <script src="https://cdn.sheetjs.com/xlsx-0.20.2/package/dist/xlsx.full.min.js"></script>
  <style>
    body { font-family: 'Nanum Gothic', 'Malgun Gothic', sans-serif; padding: 18px; color: #1f2937; margin: 0; background: #f8fafc; }
    .card { background: #ffffff; border: 1px solid #e2e8f0; border-radius: 12px; padding: 20px; box-shadow: 0 2px 8px rgba(0,0,0,0.04); }
    h3 { margin: 0 0 8px 0; color: #1F4E79; font-size: 17px; }
    p.desc { margin: 0 0 16px 0; font-size: 12.5px; color: #64748b; line-height: 1.5; }
    .drop-zone {
      border: 2px dashed #93c5fd; border-radius: 10px; padding: 28px 16px;
      text-align: center; background: #eff6ff; cursor: pointer; transition: 0.2s;
    }
    .drop-zone:hover, .drop-zone.dragover { background: #dbeafe; border-color: #2563eb; }
    .drop-zone strong { display: block; font-size: 14px; color: #1e40af; margin-bottom: 6px; }
    .drop-zone span { font-size: 12px; color: #475569; }
    .options { margin-top: 14px; font-size: 12.5px; display: flex; flex-direction: column; gap: 8px; background: #f1f5f9; padding: 12px; border-radius: 8px; }
    .options label { display: flex; align-items: center; gap: 6px; cursor: pointer; }
    #fileList { margin-top: 12px; font-size: 12px; color: #334155; max-height: 85px; overflow-y: auto; }
    .btn-wrap { margin-top: 16px; display: flex; justify-content: flex-end; gap: 8px; }
    button { padding: 9px 16px; border-radius: 8px; border: none; font-weight: bold; font-size: 13px; cursor: pointer; }
    .btn-cancel { background: #e2e8f0; color: #475569; }
    .btn-submit { background: #1F4E79; color: #ffffff; }
    .btn-submit:disabled { background: #94a3b8; cursor: not-allowed; }
    #status { margin-top: 12px; font-size: 12.5px; font-weight: bold; color: #1F4E79; }
  </style>
</head>
<body>
  <div class="card">
    <h3>📥 반편성 기초자료 엑셀(.xlsx) 업로드</h3>
    <p class="desc">선생님들께 수합한 엑셀 양식 파일을 선택하세요. <b>여러 반 파일을 한꺼번에 선택</b>하면 [메인 시트]와 [🔗 분리 조건 설정] 시트에 자동으로 이어 붙여집니다.</p>

    <div class="drop-zone" id="dropZone" onclick="document.getElementById('fileInput').click()">
      <strong>📂 클릭하거나 엑셀 파일(.xlsx, .xls)을 여기로 끌어오세요</strong>
      <span>다중 파일 선택 가능 (예: 1반.xlsx, 2반.xlsx ...)</span>
      <input type="file" id="fileInput" accept=".xlsx,.xls" multiple style="display:none" />
    </div>

    <div id="fileList"></div>

    <div class="options">
      <label><input type="radio" name="mode" value="append" checked /> 기존 메인 명단 아래에 이어서 추가하기 (반별 파일 순차 취합용)</label>
      <label><input type="radio" name="mode" value="overwrite" /> 기존 메인 명단을 지우고 새로 덮어쓰기</label>
      <label><input type="checkbox" id="skipSample" checked /> 양식의 예시 행(김민준, 이서연, 홍길동) 자동 제외</label>
    </div>

    <div id="status"></div>

    <div class="btn-wrap">
      <button class="btn-cancel" onclick="google.script.host.close()">닫기</button>
      <button class="btn-submit" id="uploadBtn" onclick="processFiles()" disabled>메인 명단에 반영하기</button>
    </div>
  </div>

  <script>
    let selectedFiles = [];
    const dropZone = document.getElementById('dropZone');
    const fileInput = document.getElementById('fileInput');
    const fileListDiv = document.getElementById('fileList');
    const uploadBtn = document.getElementById('uploadBtn');
    const statusDiv = document.getElementById('status');

    dropZone.addEventListener('dragover', (e) => { e.preventDefault(); dropZone.classList.add('dragover'); });
    dropZone.addEventListener('dragleave', () => dropZone.classList.remove('dragover'));
    dropZone.addEventListener('drop', (e) => {
      e.preventDefault();
      dropZone.classList.remove('dragover');
      handleFiles(e.dataTransfer.files);
    });

    fileInput.addEventListener('change', (e) => handleFiles(e.target.files));

    function handleFiles(files) {
      selectedFiles = Array.from(files);
      if (selectedFiles.length > 0) {
        fileListDiv.innerHTML = '✅ 선택된 파일 (' + selectedFiles.length + '개): ' + selectedFiles.map(f => f.name).join(', ');
        uploadBtn.disabled = false;
      } else {
        fileListDiv.innerHTML = '';
        uploadBtn.disabled = true;
      }
    }

    async function processFiles() {
      if (selectedFiles.length === 0) return;
      uploadBtn.disabled = true;
      statusDiv.textContent = '⏳ 엑셀 파일을 분석하여 명단을 취합하는 중입니다...';

      const allStudents = [];
      const allRules = [];
      const skipSample = document.getElementById('skipSample').checked;

      for (const file of selectedFiles) {
        const data = await file.arrayBuffer();
        const workbook = XLSX.read(data, { type: 'array' });

        // 1. 학생 명단 시트 탐색 ('반편성_기초명단' 또는 첫 번째 시트)
        const mainSheetName = workbook.SheetNames.includes('반편성_기초명단') ? '반편성_기초명단' : workbook.SheetNames[0];
        const rows = XLSX.utils.sheet_to_json(workbook.Sheets[mainSheetName], { header: 1, defval: '' });

        // 헤더 행('현재 반', '이름' 포함 행) 자동 탐색
        let headerIdx = rows.findIndex(r => r.some(c => String(c).trim() === '이름') && r.some(c => String(c).trim().includes('반')));
        if (headerIdx === -1) headerIdx = 0;

        for (let i = headerIdx + 1; i < rows.length; i++) {
          const r = rows[i];
          const curClass = String(r[0] || '').trim().replace(/반$/, '');
          const num = r[1] === '' ? '' : Number(r[1]) || String(r[1]).trim();
          const name = String(r[2] || '').trim();
          const gender = String(r[3] || '').trim();
          const rank = r[4] === '' ? '' : Number(r[4]) || String(r[4]).trim();
          const info = String(r[5] || '').trim();

          if (!name) continue;
          if (skipSample && ((curClass === '1' && num === 1 && name === '김민준') || (curClass === '1' && num === 2 && name === '이서연'))) {
            continue;
          }
          allStudents.push([curClass, num, name, gender, rank, info]);
        }

        // 2. 분리조건 시트 탐색 ('분리조건_입력' 또는 '🔗 분리 조건 설정')
        const ruleSheetName = workbook.SheetNames.find(n => n.includes('분리조건') || n.includes('분리 조건'));
        if (ruleSheetName) {
          const rRows = XLSX.utils.sheet_to_json(workbook.Sheets[ruleSheetName], { header: 1, defval: '' });
          let rHeaderIdx = rRows.findIndex(r => r.some(c => String(c).includes('기준 학생')));
          if (rHeaderIdx === -1) rHeaderIdx = 0;

          for (let i = rHeaderIdx + 1; i < rRows.length; i++) {
            const rr = rRows[i];
            const s1 = String(rr[0] || '').trim();
            const factor = String(rr[1] || '').trim();
            const s2 = String(rr[2] || '').trim();
            const memo = String(rr[3] || '').trim();

            if (!s1 && !s2) continue;
            if (skipSample && s1 === '홍길동(1)' && s2 === '김철수(2)') continue;
            allRules.push([s1, factor, s2, memo]);
          }
        }
      }

      const mode = document.querySelector('input[name="mode"]:checked').value;
      google.script.run
        .withSuccessHandler((res) => {
          statusDiv.style.color = '#15803d';
          statusDiv.textContent = res;
          setTimeout(() => google.script.host.close(), 1400);
        })
        .withFailureHandler((err) => {
          statusDiv.style.color = '#b91c1c';
          statusDiv.textContent = '❌ 오류 발생: ' + err.message;
          uploadBtn.disabled = false;
        })
        .importUploadedExcelData({ students: allStudents, rules: allRules, mode: mode });
    }
  </script>
</body>
</html>
  `;

  const htmlOutput = HtmlService.createHtmlOutput(htmlContent)
    .setWidth(520)
    .setHeight(430);
  SpreadsheetApp.getUi().showModalDialog(htmlOutput, '민주쌤의 반편성 도구 - 엑셀 취합');
}

/**
 * 업로드된 엑셀 데이터를 [메인 시트]와 [🔗 분리 조건 설정] 시트에 자동 반영
 */
function importUploadedExcelData(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let ms = ss.getSheetByName('메인 시트');
  let cs = ss.getSheetByName('🔗 분리 조건 설정');

  // 메인 시트가 없으면 기본 서식 먼저 자동 세팅
  if (!ms) {
    ms = ss.insertSheet('메인 시트', 0);
    const hdMain = ['현재 반', '번호', '이름', '성별', '학급내순위', '특이사항', '배정 결과'];
    ms.getRange(1, 1, 1, 7).setValues([hdMain])
      .setBackground('#E6EEF8').setFontColor('#1F4E79').setFontWeight('bold')
      .setFontSize(11).setFontFamily('Nanum Gothic').setHorizontalAlignment('center').setVerticalAlignment('middle');
    ms.setRowHeight(1, 35);
    ms.setFrozenRows(1);
  }

  if (!cs) {
    cs = ss.insertSheet('🔗 분리 조건 설정', 1);
    const hdConfig = ['기준 학생 이름(현재반)', '분리 요인(택1)', '대상 학생 이름(현재반)', '행정 사유 (결과 시트 미반영)'];
    cs.getRange(1, 1, 1, 4).setValues([hdConfig])
      .setBackground('#FFF2CC').setFontColor('#7F6000').setFontWeight('bold')
      .setFontSize(11).setFontFamily('Nanum Gothic').setHorizontalAlignment('center').setVerticalAlignment('middle');
    cs.setRowHeight(1, 35);
    cs.setFrozenRows(1);
  }

  const students = payload.students || [];
  const rules = payload.rules || [];
  const mode = payload.mode || 'append';

  if (mode === 'overwrite') {
    if (ms.getLastRow() >= 2) {
      ms.getRange(2, 1, ms.getLastRow() - 1, 7).clearContent();
    }
    if (cs.getLastRow() >= 2) {
      cs.getRange(2, 1, cs.getLastRow() - 1, 4).clearContent();
    }
  }

  // 학생 명단 반영
  if (students.length > 0) {
    const startRow = mode === 'overwrite' ? 2 : Math.max(2, ms.getLastRow() + 1);
    ms.getRange(startRow, 1, students.length, 6).setValues(students);
    ms.getRange(startRow, 1, students.length, 7)
      .setFontFamily('Nanum Gothic')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setBorder(true, true, true, true, true, true, '#D3D3D3', SpreadsheetApp.BorderStyle.SOLID);

    for (let i = 0; i < students.length; i++) {
      const r = startRow + i;
      ms.setRowHeight(r, 25);
      if (r % 2 === 0) ms.getRange(r, 1, 1, 7).setBackground('#F9FAFB');
      const gCell = ms.getRange(r, 4);
      gCell.setFontColor(gCell.getValue() === '남' ? '#2F5597' : '#C00000').setFontWeight('bold');
    }
  }

  // 분리 조건 반영
  if (rules.length > 0) {
    const ruleStartRow = mode === 'overwrite' ? 2 : Math.max(2, cs.getLastRow() + 1);
    cs.getRange(ruleStartRow, 1, rules.length, 4).setValues(rules);
    cs.getRange(ruleStartRow, 1, rules.length, 4)
      .setFontFamily('Nanum Gothic')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
  }

  ms.activate();
  return `✅ 완료! 학생 ${students.length}명, 분리조건 ${rules.length}건이 자동 반영되었습니다.`;
}

/**
 * [1단계] 명단 수합용 기본 서식 세팅 (현재 반 개수 & 진급 반 개수 설정 포함)
 */
function setupInitialEnvironment() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const curRes = ui.prompt(
    '🏫 [1/2] 현재 반 개수 설정',
    '현재 학년의 총 학급 수를 숫자로 입력해주세요.\n(예: 13)',
    ui.ButtonSet.OK_CANCEL
  );
  if (curRes.getSelectedButton() !== ui.Button.OK) {
    ui.alert('🛑 초기 세팅이 취소되었습니다.');
    return;
  }
  const currentClassCount = parseInt(curRes.getResponseText().trim(), 10);
  if (isNaN(currentClassCount) || currentClassCount <= 0) {
    ui.alert('❌ [입력 오류] 현재 반 개수는 1 이상의 정수로 입력해주세요.');
    return;
  }

  const nextRes = ui.prompt(
    '🎓 [2/2] 진급 반 개수 설정',
    '새 학기에 편성할 진급 반(목표 학급) 수를 숫자로 입력해주세요.\n(예: 13)',
    ui.ButtonSet.OK_CANCEL
  );
  if (nextRes.getSelectedButton() !== ui.Button.OK) {
    ui.alert('🛑 초기 세팅이 취소되었습니다.');
    return;
  }
  const nextClassCount = parseInt(nextRes.getResponseText().trim(), 10);
  if (isNaN(nextClassCount) || nextClassCount <= 0) {
    ui.alert('❌ [입력 오류] 진급 반 개수는 1 이상의 정수로 입력해주세요.');
    return;
  }

  const props = PropertiesService.getDocumentProperties();
  props.setProperty('CURRENT_CLASS_COUNT', String(currentClassCount));
  props.setProperty('NEXT_CLASS_COUNT', String(nextClassCount));

  // 1. 메인 시트 초기화 (7열 구조)
  let ms = ss.getSheetByName('메인 시트');
  if (!ms) { ms = ss.insertSheet('메인 시트', 0); }
  ms.getRange(1, 1, 500, 7).clearDataValidations();

  const hdMain = ['현재 반', '번호', '이름', '성별', '학급내순위', '특이사항', '배정 결과'];
  ms.getRange(1, 1, 1, 7).setValues([hdMain]);
  ms.getRange(1, 1, 1, 7)
    .setBackground('#E6EEF8')
    .setFontColor('#1F4E79')
    .setFontWeight('bold')
    .setFontSize(11)
    .setFontFamily('Nanum Gothic')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  ms.setRowHeight(1, 35);
  ms.setFrozenRows(1);
  ms.setColumnWidth(1, 100);
  ms.setColumnWidth(2, 80);
  ms.setColumnWidth(3, 120);
  ms.setColumnWidth(4, 80);
  ms.setColumnWidth(5, 110);
  ms.setColumnWidth(6, 250);
  ms.setColumnWidth(7, 130);

  const currentClassList = Array.from({ length: currentClassCount }, (_, i) => String(i + 1));
  ms.getRange(2, 1, 499, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(currentClassList, true).build()
  );
  ms.getRange(2, 4, 499, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['남', '여'], true).build()
  );
  const items = ['학습부진', '생활지도', '학부모예민', '주의산만', '개별화교육대상'];
  ms.getRange(2, 6, 499, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(items, true).build()
  );

  // 2. [🔗 분리 조건 설정] 독립 시트 생성 및 초기화
  const configSheetName = '🔗 분리 조건 설정';
  let cs = ss.getSheetByName(configSheetName);
  if (!cs) { cs = ss.insertSheet(configSheetName, 1); }
  cs.clear();
  cs.clearFormats();

  const hdConfig = ['기준 학생 이름(현재반)', '분리 요인(택1)', '대상 학생 이름(현재반)', '행정 사유 (결과 시트 미반영)'];
  cs.getRange(1, 1, 1, 4).setValues([hdConfig]);
  cs.getRange(1, 1, 1, 4)
    .setBackground('#FFF2CC')
    .setFontColor('#7F6000')
    .setFontWeight('bold')
    .setFontSize(11)
    .setFontFamily('Nanum Gothic')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  cs.setRowHeight(1, 35);
  cs.setFrozenRows(1);
  cs.setColumnWidth(1, 200);
  cs.setColumnWidth(2, 150);
  cs.setColumnWidth(3, 200);
  cs.setColumnWidth(4, 350);

  const configItems = ['학폭', '일반분리', '쌍둥이-같은반', '쌍둥이-다른반'];
  cs.getRange(2, 2, 499, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(configItems, true).build()
  );
  cs.getRange(2, 1, 499, 4)
    .setFontFamily('Nanum Gothic')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');

  createInstructionSheet(ss, currentClassCount, nextClassCount);
  ms.activate();
  ui.alert(
    `🎉 [민주쌤의 반편성 도구 - 1단계 준비 완료]\n\n` +
    `• 설정된 현재 반 개수: ${currentClassCount}개 반\n` +
    `• 설정된 진급 반 개수: ${nextClassCount}개 반\n\n` +
    `상단 메뉴 [📥 반편성 엑셀 파일(.xlsx) 업로드 및 자동 취합]을 눌러 수합된 엑셀 파일을 한 번에 불러올 수 있습니다.`
  );
}

/**
 * [2단계] 최종 반편성 마법사 가동 (분산도 정밀 통제 버전)
 */
function runFinalClassDistributor() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ms = ss.getSheetByName('메인 시트');
  const cs = ss.getSheetByName('🔗 분리 조건 설정');

  if (!ms) { ui.alert('❌ [오류] 메인 시트를 찾을 수 없습니다.'); return; }

  const lr = ms.getLastRow();
  if (lr < 2) { ui.alert('❌ [배정 불가] 학생 데이터가 없습니다.'); return; }

  const props = PropertiesService.getDocumentProperties();
  const rawClassValues = ms.getRange(2, 1, lr - 1, 1).getValues().map(r => String(r[0]).trim().replace(/반$/, ''));
  const detectedMaxCurClass = Math.max(
    1,
    ...rawClassValues.map(v => parseInt(v, 10)).filter(n => !isNaN(n))
  );

  const savedCurCount = parseInt(props.getProperty('CURRENT_CLASS_COUNT') || '', 10) || detectedMaxCurClass;
  const savedNextCount = parseInt(props.getProperty('NEXT_CLASS_COUNT') || '', 10) || savedCurCount;

  const curResponse = ui.prompt(
    '🏫 [1/2] 현재 반 개수 확인',
    `현재 학년의 총 학급 수를 숫자로 입력해주세요.\n(기존 설정값: ${savedCurCount}개 반)`,
    ui.ButtonSet.OK_CANCEL
  );
  if (curResponse.getSelectedButton() !== ui.Button.OK) {
    ui.alert('🛑 반편성이 취소되었습니다.');
    return;
  }
  const curInput = curResponse.getResponseText().trim();
  const CURRENT_CLASSES = curInput === '' ? savedCurCount : parseInt(curInput, 10);
  if (isNaN(CURRENT_CLASSES) || CURRENT_CLASSES <= 0) {
    ui.alert('❌ [입력 오류] 올바른 현재 반 개수를 입력해주세요. (1 이상의 정수만 가능)');
    return;
  }

  const nextResponse = ui.prompt(
    '🎓 [2/2] 진급 반 개수 설정',
    `올해 편성할 진급 반(새 학기 학급) 수를 숫자로 입력해주세요.\n(기존 설정값: ${savedNextCount}개 반)`,
    ui.ButtonSet.OK_CANCEL
  );
  if (nextResponse.getSelectedButton() !== ui.Button.OK) {
    ui.alert('🛑 반편성이 취소되었습니다.');
    return;
  }
  const nextInput = nextResponse.getResponseText().trim();
  const TOTAL_CLASSES = nextInput === '' ? savedNextCount : parseInt(nextInput, 10);
  if (isNaN(TOTAL_CLASSES) || TOTAL_CLASSES <= 0) {
    ui.alert('❌ [입력 오류] 올바른 진급 반 개수를 입력해주세요. (1 이상의 정수만 가능)');
    return;
  }

  props.setProperty('CURRENT_CLASS_COUNT', String(CURRENT_CLASSES));
  props.setProperty('NEXT_CLASS_COUNT', String(TOTAL_CLASSES));

  const baseCLS = ['가','나','다','라','마','바','사','아','자','차','카','타','파','하','거','너','더','러','머','버','서'];
  let CLS = [];
  for (let i = 0; i < TOTAL_CLASSES; i++) {
    if (i < baseCLS.length) { CLS.push(baseCLS[i]); } else { CLS.push((i + 1) + '반'); }
  }

  const hdMain = ['현재 반', '번호', '이름', '성별', '학급내순위', '특이사항', '배정 결과'];

  const originalClassRange = ms.getRange(2, 1, lr - 1, 1);
  const cleanedClassValues = originalClassRange.getValues().map(row => [String(row[0]).trim().replace(/반$/, '')]);
  originalClassRange.setValues(cleanedClassValues);

  const mainData = ms.getRange(2, 1, lr - 1, 6).getValues();

  const invalidRows = [];
  mainData.forEach((r, idx) => {
    const cNum = parseInt(String(r[0]).trim(), 10);
    if (isNaN(cNum) || cNum < 1 || cNum > CURRENT_CLASSES) {
      invalidRows.push(`${idx + 2}행 (${r[2] || '이름없음'}: ${r[0]}반)`);
    }
  });
  if (invalidRows.length > 0) {
    ui.alert(
      `⚠️ [현재 반 범위 초과 오류]\n\n설정된 현재 반 개수(1~${CURRENT_CLASSES}반)를 벗어난 데이터가 있습니다:\n` +
      invalidRows.slice(0, 10).join('\n') +
      (invalidRows.length > 10 ? `\n...외 ${invalidRows.length - 10}건` : '')
    );
    return;
  }

  let nameCounts = {};
  mainData.forEach(r => {
    let n = String(r[2]).trim();
    if (n) nameCounts[n] = (nameCounts[n] || 0) + 1;
  });

  let separateMap = {};
  if (cs && cs.getLastRow() >= 2) {
    const configData = cs.getRange(2, 1, cs.getLastRow() - 1, 3).getValues();
    configData.forEach(row => {
      let studentKey = String(row[0]).trim();
      let type = String(row[1]).trim();
      let targetKey = String(row[2]).trim();

      if (studentKey && type && targetKey) {
        if (!separateMap[studentKey]) separateMap[studentKey] = [];
        separateMap[studentKey].push({ type: type, target: targetKey });

        if (type === '학폭' || type === '일반분리' || type === '쌍둥이-다른반') {
          if (!separateMap[targetKey]) separateMap[targetKey] = [];
          if (!separateMap[targetKey].some(e => e.target === studentKey)) {
            separateMap[targetKey].push({ type: type, target: studentKey });
          }
        }
      }
    });
  }

  let students = mainData.map((r, i) => {
    const curClass = String(r[0]).trim();
    const curClassNum = parseInt(curClass, 10) || 0;
    const name = String(r[2]).trim();
    const gender = String(r[3]).trim();
    const rank = Number(r[4]) || 999;
    const info = String(r[5] || '');
    const uniqueKey = `${name}(${curClass})`;
    const isSpecialStudent = info.includes('개별화교육대상');

    let myRules = separateMap[uniqueKey] || [];
    let avTargets = myRules.filter(r => r.type === '학폭').map(r => r.target);
    let sepTargets = myRules.filter(r => r.type === '일반분리').map(r => r.target);

    let twinKey = null, twinType = null;
    let twinRule = myRules.find(r => r.type.startsWith('쌍둥이-'));
    if (twinRule) {
      twinKey = twinRule.target;
      twinType = twinRule.type === '쌍둥이-같은반' ? '같은반' : '다른반';
    }

    let negativeCount = info.split(',')
      .map(k => k.trim())
      .filter(Boolean)
      .filter(k => k !== '개별화교육대상').length;

    return {
      rowIndex: i + 2,
      name: name,
      curClass: curClass,
      curClassNum: curClassNum,
      uniqueKey: uniqueKey,
      gender: gender,
      rank: rank,
      negativeCount: negativeCount,
      isSpecialStudent: isSpecialStudent,
      avTargets: avTargets,
      sepTargets: sepTargets,
      twinKey: twinKey,
      twinType: twinType,
      isDuplicateName: nameCounts[name] > 1
    };
  });

  function sortCriterion(x, y) {
    if (x.negativeCount !== y.negativeCount) return y.negativeCount - x.negativeCount;
    if (x.isSpecialStudent !== y.isSpecialStudent) return (y.isSpecialStudent ? 1 : 0) - (x.isSpecialStudent ? 1 : 0);

    let scoreX = (x.rank * 100) + ((x.curClassNum * 7) % TOTAL_CLASSES);
    let scoreY = (y.rank * 100) + ((y.curClassNum * 7) % TOTAL_CLASSES);
    return scoreX - scoreY;
  }

  let boys = students.filter(s => s.gender === '남').sort(sortCriterion);
  let girls = students.filter(s => s.gender === '여').sort(sortCriterion);

  let classes = Array.from({ length: TOTAL_CLASSES }, (_, i) => ({
    classNum: i + 1,
    className: CLS[i],
    studentNames: [],
    studentUniqueKeys: [],
    currentClassCounts: {},
    weightedWeight: 0
  }));

  let assignments = {}, globalAssignedClassNum = {};

  function assignStudents(studentList) {
    for (let i = 0; i < studentList.length; i++) {
      let student = studentList[i];
      if (assignments[student.rowIndex]) continue;

      let bestIndex = -1;
      let minSameClassCount = 999;
      let minActualCount = 999;
      let minClassScore = 999;

      for (let t = 0; t < TOTAL_CLASSES; t++) {
        let targetClass = classes[t];
        let hasConflict = false;

        if (student.isDuplicateName && targetClass.studentNames.includes(student.name)) hasConflict = true;
        student.avTargets.forEach(tgt => {
          if (targetClass.studentUniqueKeys.includes(tgt) || targetClass.studentNames.includes(tgt.split('(')[0])) hasConflict = true;
        });
        student.sepTargets.forEach(tgt => {
          if (targetClass.studentUniqueKeys.includes(tgt) || targetClass.studentNames.includes(tgt.split('(')[0])) hasConflict = true;
        });
        if (student.twinKey && student.twinType === '다른반') {
          if (targetClass.studentUniqueKeys.includes(student.twinKey) || targetClass.studentNames.includes(student.twinKey.split('(')[0])) hasConflict = true;
        }

        if (hasConflict) continue;

        let sameClassCount = targetClass.currentClassCounts[student.curClass] || 0;
        let actualCount = targetClass.studentNames.length;

        if (sameClassCount < minSameClassCount) {
          minSameClassCount = sameClassCount;
          minActualCount = actualCount;
          minClassScore = targetClass.weightedWeight;
          bestIndex = t;
        } else if (sameClassCount === minSameClassCount) {
          if (actualCount < minActualCount) {
            minActualCount = actualCount;
            minClassScore = targetClass.weightedWeight;
            bestIndex = t;
          } else if (actualCount === minActualCount) {
            if (targetClass.weightedWeight < minClassScore) {
              minClassScore = targetClass.weightedWeight;
              bestIndex = t;
            }
          }
        }
      }

      if (bestIndex === -1) {
        let sortedBackup = classes.slice().sort((a, b) => a.studentNames.length - b.studentNames.length);
        bestIndex = sortedBackup[0].classNum - 1;
      }

      let finalClass = classes[bestIndex];
      finalClass.studentNames.push(student.name);
      finalClass.studentUniqueKeys.push(student.uniqueKey);
      finalClass.weightedWeight += (student.isSpecialStudent ? 1 : 0) + student.negativeCount;
      finalClass.currentClassCounts[student.curClass] = (finalClass.currentClassCounts[student.curClass] || 0) + 1;

      assignments[student.rowIndex] = finalClass.className;
      globalAssignedClassNum[student.uniqueKey] = finalClass.classNum;

      if (student.twinKey && student.twinType === '같은반' && !globalAssignedClassNum[student.twinKey]) {
        let twin = students.find(x => x.uniqueKey === student.twinKey);
        if (twin) {
          finalClass.studentNames.push(twin.name);
          finalClass.studentUniqueKeys.push(twin.uniqueKey);
          finalClass.weightedWeight += (twin.isSpecialStudent ? 1 : 0) + twin.negativeCount;
          finalClass.currentClassCounts[twin.curClass] = (finalClass.currentClassCounts[twin.curClass] || 0) + 1;
          assignments[twin.rowIndex] = finalClass.className;
          globalAssignedClassNum[twin.uniqueKey] = finalClass.classNum;
        }
      }
    }
  }

  assignStudents(boys);
  assignStudents(girls);

  let resultValues = [];
  for (let r = 2; r <= lr; r++) { resultValues.push([assignments[r] || '미배정']); }
  ms.getRange(2, 7, resultValues.length, 1).setValues(resultValues);
  ms.getRange(1, 7).setValue('배정 결과');
  ms.getRange(1, 1, lr, 7)
    .setFontFamily('Nanum Gothic')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setBorder(true, true, true, true, true, true, '#D3D3D3', SpreadsheetApp.BorderStyle.SOLID);
  ms.getRange(2, 7, lr - 1, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(CLS, true).build()
  );

  for (let row = 2; row <= lr; row++) {
    ms.setRowHeight(row, 25);
    if (row % 2 === 0) ms.getRange(row, 1, 1, 7).setBackground('#F9FAFB');
    let tS = ms.getRange(row, 4);
    tS.setFontColor(tS.getValue() === '남' ? '#2F5597' : '#C00000').setFontWeight('bold');
  }

  const validClassSet = new Set(CLS);
  ss.getSheets().forEach(s => {
    const sName = s.getName();
    if ((baseCLS.includes(sName) || /^\d+반$/.test(sName)) && !validClassSet.has(sName)) {
      ss.deleteSheet(s);
    }
  });

  CLS.forEach((className) => {
    let tSheetName = className;
    let tS = ss.getSheetByName(tSheetName) || ss.insertSheet(tSheetName);
    tS.clear();
    tS.clearFormats();

    tS.getRange('A1:E1').merge()
      .setValue(`📊 [${className}] 학급 구성 통계 (실시간 조율 중)`)
      .setFontWeight('bold')
      .setFontSize(11)
      .setBackground('#EDF1F5')
      .setFontColor('#1F4E79')
      .setHorizontalAlignment('center');
    tS.getRange(2, 1, 1, 5)
      .setValues([['총 학생 수', '남학생 수', '여학생 수', '개별화(특수)', '지도 요인 건수']])
      .setFontWeight('bold')
      .setBackground('#F2F4F7')
      .setHorizontalAlignment('center');

    tS.getRange('A3').setFormula(`=COUNTA(C6:C100)`);
    tS.getRange('B3').setFormula(`=COUNTIF(D6:D100, "남")`);
    tS.getRange('C3').setFormula(`=COUNTIF(D6:D100, "여")`);
    tS.getRange('D3').setFormula(`=COUNTIF(F6:F100, "*개별화교육대상*")`);
    tS.getRange('E3').setFormula(`=IF(COUNTA(C6:C100)=0, 0, SUMPRODUCT(IF(F6:F100="", 0, LEN(SUBSTITUTE(F6:F100, "개별화교육대상", ""))-LEN(SUBSTITUTE(SUBSTITUTE(F6:F100, "개별화교육대상", ""), ",", ""))+1)))`);
    tS.getRange('A3:E3').setHorizontalAlignment('center').setFontWeight('bold');
    tS.getRange(1, 1, 3, 5).setBorder(true, true, true, true, true, true, '#B0C4DE', SpreadsheetApp.BorderStyle.SOLID);

    tS.getRange('F1:G1').merge()
      .setValue('💡 조율 완료 후 아래 실행')
      .setFontSize(9)
      .setFontColor('#5A6A85')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('bottom');
    tS.getRange('F2:G3').merge()
      .setValue('🔄 자모순 최종 고정\n및 번호부여 가동')
      .setBackground('#2F5597')
      .setFontColor('#FFFFFF')
      .setFontWeight('bold')
      .setFontSize(10)
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');

    tS.getRange(5, 1, 1, 7).setValues([hdMain]);
    tS.getRange('A6').setFormula(`=IFERROR(FILTER('메인 시트'!A2:G${lr}, '메인 시트'!G2:G${lr}="${className}"), "")`);

    tS.getRange(1, 1, 100, 7).setFontFamily('Nanum Gothic');
    tS.getRange(5, 1, 95, 7).setHorizontalAlignment('center').setVerticalAlignment('middle');
    tS.getRange(5, 1, 1, 7)
      .setBackground('#E6EEF8')
      .setFontColor('#1F4E79')
      .setFontWeight('bold')
      .setFontSize(11)
      .setBorder(true, true, true, true, true, true, '#D3D3D3', SpreadsheetApp.BorderStyle.SOLID);

    tS.setRowHeight(1, 28);
    tS.setRowHeight(2, 25);
    tS.setRowHeight(3, 25);
    tS.setRowHeight(4, 15);
    tS.setRowHeight(5, 35);
    for (let r = 6; r <= 100; r++) { tS.setRowHeight(r, 25); }
    tS.setFrozenRows(5);

    tS.setColumnWidth(1, 100);
    tS.setColumnWidth(2, 80);
    tS.setColumnWidth(3, 120);
    tS.setColumnWidth(4, 80);
    tS.setColumnWidth(5, 110);
    tS.setColumnWidth(6, 250);
    tS.setColumnWidth(7, 130);
  });

  createDashboardSheet(ss, CLS, lr, TOTAL_CLASSES, CURRENT_CLASSES);
  createSpecialSummarySheet(ss, lr);
  ms.activate();
  ui.alert(
    `🎉 [민주쌤의 반편성 도구 - 학급 배정 완료]\n\n` +
    `• 현재 반(${CURRENT_CLASSES}개 반) ➔ 진급 반(${TOTAL_CLASSES}개 반) 편성 완료\n` +
    `• 전년도 동학급 학생 분산도 제어 알고리즘이 완벽히 적용되었습니다.`
  );
}

/**
 * 종합 현황판 생성 (현재반 출신 분포 교차표 포함)
 */
function createDashboardSheet(ss, CLS, lr, TOTAL_CLASSES, CURRENT_CLASSES) {
  const name = '📊 반별 인원 현황판';
  let ds = ss.getSheetByName(name) || ss.insertSheet(name, 1);
  ds.clear();
  ds.clearFormats();

  const totalCols = 7 + CURRENT_CLASSES;
  const baseHeaders = ['학급명', '총 학생 수', '남학생 수', '여학생 수', '개별화(특수)', '지도 요인 건수', '학급 관리 점수(순수 요인합)'];
  const curClassHeaders = Array.from({ length: CURRENT_CLASSES }, (_, i) => `기존 ${i + 1}반`);
  const fullHeaders = baseHeaders.concat(curClassHeaders);

  const emptyPads = Array(totalCols - 1).fill('');
  let rows = [
    [`민주쌤의 반편성 도구 - 학급 편성 종합 현황판 (현재 ${CURRENT_CLASSES}개 반 ➔ 진급 ${TOTAL_CLASSES}개 반)`, ...emptyPads],
    ['※ [메인 시트]의 배정결과를 바꾸면 본 현황판의 인원, 성비, 관리점수, 기존반 출신 분포가 실시간으로 재연산됩니다.', ...emptyPads],
    fullHeaders
  ];

  CLS.forEach((className, idx) => {
    let rIdx = idx + 4;
    let baseFormulas = [
      className + '반',
      `=COUNTIF('메인 시트'!G$2:G$${lr}, "${className}")`,
      `=COUNTIFS('메인 시트'!G$2:G$${lr}, "${className}", '메인 시트'!D$2:D$${lr}, "남")`,
      `=COUNTIFS('메인 시트'!G$2:G$${lr}, "${className}", '메인 시트'!D$2:D$${lr}, "여")`,
      `=COUNTIFS('메인 시트'!G$2:G$${lr}, "${className}", '메인 시트'!F$2:F$${lr}, "*개별화교육대상*")`,
      `=SUMPRODUCT(('메인 시트'!G$2:G$${lr}="${className}")*IF('메인 시트'!F$2:F$${lr}="", 0, LEN(SUBSTITUTE('메인 시트'!F$2:F$${lr},"개별화교육대상",""))-LEN(SUBSTITUTE(SUBSTITUTE('메인 시트'!F$2:F$${lr},"개별화교육대상",""),",",""))+IF(SUBSTITUTE('메인 시트'!F$2:F$${lr},"개별화교육대상","")="",0,1)))`,
      `=F${rIdx}+E${rIdx}`
    ];
    let curDistFormulas = Array.from({ length: CURRENT_CLASSES }, (_, cIdx) => {
      const cNum = cIdx + 1;
      return `=COUNTIFS('메인 시트'!G$2:G$${lr}, "${className}", '메인 시트'!A$2:A$${lr}, "${cNum}")`;
    });
    rows.push(baseFormulas.concat(curDistFormulas));
  });

  let lastDataRow = TOTAL_CLASSES + 3;
  let totalRow = ['계 (Total)'];
  for (let c = 2; c <= totalCols; c++) {
    const colLetter = columnToLetter(c);
    totalRow.push(`=SUM(${colLetter}4:${colLetter}${lastDataRow})`);
  }
  rows.push(totalRow);

  ds.getRange(1, 1, rows.length, totalCols).setFormulas(
    rows.map(row => row.map(val => String(val).startsWith('=') ? val : ''))
  );
  rows.forEach((row, rIdx) => {
    row.forEach((val, cIdx) => {
      if (!String(val).startsWith('=')) {
        ds.getRange(rIdx + 1, cIdx + 1).setValue(val);
      }
    });
  });

  ds.getRange(1, 1, 1, totalCols).merge()
    .setBackground('#2F5597').setFontColor('#FFFFFF').setFontSize(15).setFontWeight('bold').setHorizontalAlignment('center');
  ds.getRange(2, 1, 1, totalCols).merge()
    .setBackground('#F2F4F7').setFontColor('#5A6A85').setFontSize(10).setHorizontalAlignment('center');
  ds.getRange(3, 1, 1, totalCols)
    .setBackground('#EDF1F5').setFontColor('#1F4E79').setFontWeight('bold').setFontSize(11).setHorizontalAlignment('center');
  if (CURRENT_CLASSES > 0) {
    ds.getRange(3, 8, 1, CURRENT_CLASSES).setBackground('#E2EFDA').setFontColor('#375623');
  }

  let lastRowIndex = rows.length;
  ds.getRange(lastRowIndex, 1, 1, totalCols).setBackground('#E6EEF8').setFontWeight('bold').setFontColor('#1F4E79');
  ds.getRange(1, 1, lastRowIndex, totalCols).setFontFamily('Nanum Gothic').setVerticalAlignment('middle').setHorizontalAlignment('center');
  ds.getRange(4, 1, lastRowIndex - 3, totalCols).setBorder(true, true, true, true, true, true, '#D3D3D3', SpreadsheetApp.BorderStyle.SOLID);

  ds.setRowHeight(1, 45);
  ds.setRowHeight(2, 30);
  ds.setRowHeight(3, 35);
  for (let i = 4; i <= lastRowIndex; i++) ds.setRowHeight(i, 28);

  ds.setColumnWidth(1, 110);
  ds.setColumnWidth(2, 100);
  ds.setColumnWidth(3, 100);
  ds.setColumnWidth(4, 100);
  ds.setColumnWidth(5, 115);
  ds.setColumnWidth(6, 115);
  ds.setColumnWidth(7, 175);
  for (let c = 8; c <= totalCols; c++) {
    ds.setColumnWidth(c, 75);
  }
}

function columnToLetter(column) {
  let temp, letter = '';
  while (column > 0) {
    temp = (column - 1) % 26;
    letter = String.fromCharCode(temp + 65) + letter;
    column = (column - temp - 1) / 26;
  }
  return letter;
}

/**
 * [⚠️ 특이사항 모아보기] 대시보드
 */
function createSpecialSummarySheet(ss, lr) {
  const sheetName = '⚠️ 특이사항 모아보기';
  let ssSheet = ss.getSheetByName(sheetName) || ss.insertSheet(sheetName, 2);
  ssSheet.clear();
  ssSheet.clearFormats();

  ssSheet.getRange('A1:F1').merge()
    .setValue('⚠️ 민주쌤의 반편성 도구 - 전교 특이사항 기재 학생 실시간 모아보기 명부')
    .setFontWeight('bold').setFontSize(13).setBackground('#FCE4D6').setFontColor('#C65911')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  ssSheet.getRange('A2:F2').merge()
    .setValue('※ 메인 시트에서 수동으로 [배정 결과]를 수정하면 본 명부의 배정반도 실시간으로 즉시 연동되어 바뀝니다.')
    .setFontSize(9.5).setFontColor('#7F7F7F').setHorizontalAlignment('center');

  const hd = ['배정 학급', '현재 반', '기존 번호', '학생 이름', '성별', '기재된 특이사항 요인 내용'];
  ssSheet.getRange(3, 1, 1, 6).setValues([hd]).setBackground('#F1F3F4').setFontWeight('bold').setHorizontalAlignment('center');

  ssSheet.getRange('A4').setFormula(`=IFERROR(QUERY('메인 시트'!A2:G${lr}, "SELECT G, A, B, C, D, F WHERE F IS NOT NULL AND F != '' ORDER BY G ASC, C ASC", 0), "특이사항 기재 학생 없음")`);

  ssSheet.getRange(1, 1, 200, 6).setFontFamily('Nanum Gothic').setVerticalAlignment('middle');
  ssSheet.getRange(4, 1, 196, 5).setHorizontalAlignment('center');
  ssSheet.getRange(4, 6, 196, 1).setHorizontalAlignment('left');

  ssSheet.getRange(3, 1, 1, 6).setBorder(true, true, true, true, true, true, '#D3D3D3', SpreadsheetApp.BorderStyle.SOLID);
  ssSheet.setFrozenRows(3);

  ssSheet.setRowHeight(1, 40);
  ssSheet.setRowHeight(2, 25);
  ssSheet.setRowHeight(3, 30);
  for (let r = 4; r <= 150; r++) ssSheet.setRowHeight(r, 25);

  ssSheet.setColumnWidth(1, 110);
  ssSheet.setColumnWidth(2, 90);
  ssSheet.setColumnWidth(3, 90);
  ssSheet.setColumnWidth(4, 120);
  ssSheet.setColumnWidth(5, 80);
  ssSheet.setColumnWidth(6, 450);
}

/**
 * [📢 사용안내] 시트 생성 및 표 디자인 시각화
 */
function createInstructionSheet(ss, currentClassCount, nextClassCount) {
  const sheetName = '📢 사용안내';
  let isSheet = ss.getSheetByName(sheetName) || ss.insertSheet(sheetName, 0);
  isSheet.clear();
  isSheet.clearFormats();

  const curLabel = currentClassCount ? `${currentClassCount}개 반` : '설정값';
  const nextLabel = nextClassCount ? `${nextClassCount}개 반` : '설정값';

  const rows = [
    [`민주쌤의 반편성 도구 마스터 가이드 (현재 ${curLabel} ➔ 진급 ${nextLabel})`, '', '', '', ''],
    ['※ 본 프로그램은 엑셀 일괄 취합, 동학급 분산 제어, 실시간 사후 조율 메커니즘이 적용된 교사 행정 자동화 도구입니다.', '', '', '', ''],
    ['', '', '', '', ''],
    ['🛡️ 핵심 기능 및 배정 알고리즘 매커니즘', '', '', '', ''],
    ['구분', '기능 명칭', '세부 작동 원리 및 교육적 맥락', '', ''],
    ['성적/인성\n밸런싱', '동학급 분산 및\n교차 순환 배정', '현재 반 개수와 진급 반 개수를 반영하여, 동일 현재 반 출신 학생이 진급 반에 편중되지 않도록 1순위로 분산하며 성적·특이사항 가중치를 균등화합니다.', '', ''],
    ['', '지도 요인 평준화', '학습부진, 생활지도, 학부모예민, 주의산만 등 특이사항에 기재된 요인 건수를 콤마(`,`) 기준으로 자동 카운트하여 학급별로 관리 점수가 균등하게 분산되도록 배치합니다.', '', ''],
    ['', '특수학생 우선 분산', '개별화교육대상 학생을 최우선 순위로 배치하고, 해당 학급에는 가중치(인원+1)를 부여하여 학급 간 실질적인 생활지도 부담을 평준화합니다.', '', ''],
    ['강력한\n분리 조건\n(🔗시트연동)', '학교폭력 및 원거리 격리', '학폭 및 분리 요인으로 지정된 학생들은 같은 반 배정을 원천 차단하여 정서적 격리 효과를 보장합니다.', '', ''],
    ['', '교우관계 일반 분리', '교우관계나 성향상 찢어놓아야 하는 학생들을 독립 시트의 데이터 기반으로 안전하게 격리합니다.', '', ''],
    ['', '쌍둥이 조건 배정', '쌍둥이-같은반 조건은 한 명이 배치되면 나머지 형제를 같은 반으로 즉시 강제 소환하며, 쌍둥이-다른반 조건은 철저하게 분리 배정합니다.', '', ''],
    ['', '상호 교차 분리 보장', '데이터 수합 누락을 방지하기 위해 한쪽 학생 기준으로만 분리를 입력해도 상대방 데이터까지 역방향으로 추적하여 양쪽 모두에게 분리 명령을 내립니다.', '', ''],
    ['자동 감지', '동명이인 자동 격리', '특이사항이나 분리 시트에 적지 않더라도, 이름이 같은 학생이 존재하면 시스템이 자동으로 감지하여 서로 다른 반으로 100% 찢어 놓습니다.', '', ''],
    ['', '', '', '', ''],
    ['📌 단계별 올바른 사용 방법 (반편성 작업 순서)', '', '', '', ''],
    ['단계', '작업 프로세스', '주요 작업 내용 및 기재 핵심 규칙', '', ''],
    ['1단계', '환경 세팅 및\n엑셀 양식 수합', '① 상단 [민주쌤의 반편성 도구] ➔ [1️⃣ 명단 수합용 기본 디자인 세팅]에서 현재 반 개수와 진급 반 개수를 설정합니다.\n② 배포된 엑셀 양식(민주쌤의_반편성_기초자료_수합양식.xlsx)으로 반별 명단과 분리조건을 수합합니다.', '', ''],
    ['2단계', '수합 엑셀 파일\n자동 업로드 취합', '① 상단 [민주쌤의 반편성 도구] ➔ [📥 반편성 엑셀 파일(.xlsx) 업로드 및 자동 취합]을 클릭합니다.\n② 수합된 반별 엑셀 파일을 한꺼번에 끌어다 놓으면 [메인 시트]와 [🔗 분리 조건 설정] 시트에 자동 입력됩니다.', '', ''],
    ['3단계', '최종 마법사 가동\n(자동 배정)', '① [메인 시트]로 돌아와 상단 메뉴 [민주쌤의 반편성 도구] ➔ [2️⃣ 최종 반편성 마법사 가동]을 누릅니다.\n② 팝업창에서 현재 반 개수와 진급 반 개수를 확인하고 확인을 누르면 개별 반 시트와 현황판이 자동 생성됩니다.', '', ''],
    ['4단계', '실시간 수동 조율\n(학년 협의회)', '① 자동 배정 결과를 보며 학년 협의를 진행합니다.\n② 조정을 원할 경우, 오직 [메인 시트]의 G열 [배정 결과] 드롭다운(가, 나, 다...)을 수동으로 변경하면 모든 시트에 실시간 연동됩니다.', '', ''],
    ['5단계', '자모순 최종 고정\n및 번호부여 (마감)', '① 반 조율이 끝나면 각 학급별 시트(가, 나, 다...) 우측 상단의 파란색 버튼 [🔄 자모순 최종 고정 및 번호부여 가동] 셀을 더블클릭 후 아무 값이나 입력하고 엔터를 칩니다.\n② 명단이 [가나다 순서]로 고정 정렬되고 새 학기 번호(1번부터~)가 순서대로 부여되며 마감됩니다.', '', '']
  ];

  isSheet.getRange(1, 1, rows.length, 5).setValues(rows.map(row => row.slice(0, 5)));

  isSheet.getRange('A1:E1').merge();
  isSheet.getRange('A2:E2').merge();
  isSheet.getRange('A4:E4').merge();
  isSheet.getRange('A5:B5').merge();
  isSheet.getRange('C5:E5').merge();
  isSheet.getRange('A6:A8').merge();
  isSheet.getRange('C6:E6').merge();
  isSheet.getRange('C7:E7').merge();
  isSheet.getRange('C8:E8').merge();
  isSheet.getRange('A9:A12').merge();
  isSheet.getRange('C9:E9').merge();
  isSheet.getRange('C10:E10').merge();
  isSheet.getRange('C11:E11').merge();
  isSheet.getRange('C12:E12').merge();
  isSheet.getRange('C13:E13').merge();

  isSheet.getRange('A15:E15').merge();
  isSheet.getRange('C16:E16').merge();
  isSheet.getRange('C17:E17').merge();
  isSheet.getRange('C18:E18').merge();
  isSheet.getRange('C19:E19').merge();
  isSheet.getRange('C20:E20').merge();
  isSheet.getRange('C21:E21').merge();

  isSheet.getRange(1, 1, rows.length, 5).setFontFamily('Nanum Gothic').setVerticalAlignment('middle').setWrap(true);

  isSheet.getRange('A1:E1').setBackground('#1F4E79').setFontColor('#FFFFFF').setFontSize(15).setFontWeight('bold').setHorizontalAlignment('center');
  isSheet.getRange('A2:E2').setBackground('#F2F4F7').setFontColor('#5A6A85').setFontSize(10).setHorizontalAlignment('center');
  isSheet.getRange('A4:E4').setBackground('#D9E1F2').setFontColor('#1F4E79').setFontWeight('bold').setFontSize(12).setHorizontalAlignment('left');
  isSheet.getRange('A15:E15').setBackground('#E2EFDA').setFontColor('#375623').setFontWeight('bold').setFontSize(12).setHorizontalAlignment('left');

  isSheet.getRange('A5:E5').setBackground('#F2F4F7').setFontColor('#000000').setFontWeight('bold').setFontSize(11).setHorizontalAlignment('center');
  isSheet.getRange('A16:E16').setBackground('#F2F4F7').setFontColor('#000000').setFontWeight('bold').setFontSize(11).setHorizontalAlignment('center');

  isSheet.getRange('A6:B13').setHorizontalAlignment('center').setBackground('#F9FAFB');
  isSheet.getRange('A17:B21').setHorizontalAlignment('center').setBackground('#F9FAFB');
  isSheet.getRange('A6:A12').setFontWeight('bold').setFontColor('#2F5597');
  isSheet.getRange('A17:A21').setFontWeight('bold').setFontColor('#375623');
  isSheet.getRange('B6:B13').setFontWeight('bold');
  isSheet.getRange('B17:B21').setFontWeight('bold');

  isSheet.getRange('C6:E13').setHorizontalAlignment('left');
  isSheet.getRange('C17:E21').setHorizontalAlignment('left');

  isSheet.getRange('A5:E13').setBorder(true, true, true, true, true, true, '#D3D3D3', SpreadsheetApp.BorderStyle.SOLID);
  isSheet.getRange('A16:E21').setBorder(true, true, true, true, true, true, '#D3D3D3', SpreadsheetApp.BorderStyle.SOLID);

  isSheet.setColumnWidth(1, 130);
  isSheet.setColumnWidth(2, 160);
  isSheet.setColumnWidth(3, 240);
  isSheet.setColumnWidth(4, 240);
  isSheet.setColumnWidth(5, 240);
  isSheet.setRowHeight(1, 45);
  isSheet.setRowHeight(2, 30);
  isSheet.setRowHeight(3, 15);
  isSheet.setRowHeight(4, 35);
  isSheet.setRowHeight(5, 30);
  for (let r = 6; r <= 13; r++) { isSheet.setRowHeight(r, 55); }
  isSheet.setRowHeight(14, 15);
  isSheet.setRowHeight(15, 35);
  isSheet.setRowHeight(16, 30);
  for (let r = 17; r <= 21; r++) { isSheet.setRowHeight(r, 75); }
}

function onEdit(e) {
  const r = e.range;
  const sheet = r.getSheet();
  const sheetName = sheet.getName();

  if (sheetName === '메인 시트' && r.getColumn() === 6 && r.getRow() >= 2 && e.oldValue && e.value && e.oldValue.indexOf(e.value) === -1) {
    r.setValue(e.oldValue + ', ' + e.value);
    return;
  }

  if ((sheetName.length === 1 || /^\d+반$/.test(sheetName)) && r.getRow() >= 2 && r.getRow() <= 3 && r.getColumn() >= 6 && r.getColumn() <= 7) {
    const ui = SpreadsheetApp.getUi();
    const response = ui.alert(
      '🔄 [명부 자모순 정렬 및 최종 마감]',
      `이 작업은 메인 시트와의 수식 연동을 끊고, 현재 [${sheetName}] 학급의 명단을 완전히 [가나다 순서]로 고정 정렬한 뒤 새 학년 번호를 부여합니다.\n\n정말 마감하시겠습니까?`,
      ui.ButtonSet.YES_NO
    );

    if (response === ui.Button.YES) {
      let lr = sheet.getLastRow();
      if (lr < 6 || sheet.getRange('C6').getValue() === '') {
        ui.alert('❌ 마감 실패: 본 학급에 배정된 학생 데이터가 존재하지 않습니다.');
        sheet.getRange('F2:G3').merge().setValue('🔄 자모순 최종 고정\n및 번호부여 가동').setBackground('#2F5597').setFontColor('#FFFFFF');
        return;
      }

      let dataRange = sheet.getRange(6, 1, lr - 5, 7);
      let values = dataRange.getValues();
      dataRange.setValues(values);

      dataRange.sort({ column: 3, ascending: true });

      let reNumberedValues = sheet.getRange(6, 1, lr - 5, 7).getValues();
      for (let i = 0; i < reNumberedValues.length; i++) {
        reNumberedValues[i][1] = i + 1;
      }
      sheet.getRange(6, 1, reNumberedValues.length, 7).setValues(reNumberedValues);

      sheet.getRange('A1:E1').setValue(`📊 [${sheetName}] 학급 구성 명부 (최종 마감 완료)`).setBackground('#D9E1F2');
      sheet.getRange('F2:G3').merge().setValue('✅ 정렬 및\n마감 완료').setBackground('#7F7F7F').setFontColor('#FFFFFF');

      ui.alert(`📊 [${sheetName} 학급] 가나다순 고정 정렬 및 새 학기 임시 번호 부여가 완벽히 마감되었습니다!`);
    } else {
      sheet.getRange('F2:G3').merge().setValue('🔄 자모순 최종 고정\n및 번호부여 가동').setBackground('#2F5597').setFontColor('#FFFFFF');
    }
  }
}
