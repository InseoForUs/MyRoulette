
// ExcelJS 라이브러리 가져오기
import * as ExcelJS from 'exceljs';

// 엑셀에서 참가자 이름을 읽는 함수
async function readExcelNames(file: File): Promise<string[]> {
  const workbook = new ExcelJS.Workbook();

  // 선택한 파일을 읽어서 엑셀 데이터로 변환
  const buffer = await file.arrayBuffer();
  await workbook.xlsx.load(buffer);

  // 첫 번째 시트 선택
  const worksheet = workbook.worksheets[0];

  if (!worksheet) {
    throw new Error('엑셀 시트가 없습니다.');
  }

  // 이름 열 찾기
  let nameColumn = 0;

  worksheet.getRow(1).eachCell((cell, columnNumber) => {
    const header = cell.text.trim().toLowerCase();

    if (
      header === '이름' ||
      header === '성명' ||
      header === '참가자' ||
      header === 'name'
    ) {
      nameColumn = columnNumber;
    }
  });

  if (nameColumn === 0) {
    throw new Error(
      '첫 번째 행에 이름 또는 성명이라는 제목이 필요합니다.'
    );
  }

  // 참가자 이름을 저장할 배열
  const names: string[] = [];

  // 엑셀의 각 행을 순서대로 읽기
  worksheet.eachRow((row, rowNumber) => {

    // 첫 번째 행은 제목이므로 건너뛰기
    if (rowNumber === 1) return;

    // 이름 가져오기
    const name = row.getCell(nameColumn).text.trim();

    // 빈 셀 건너뛰기
    if (!name) return;

    // 원본 룰렛에서 사용하는 특수문자 검사
    if (/[,*\/\r\n]/.test(name)) {
      throw new Error(
        `${rowNumber}행 이름에 사용할 수 없는 문자가 있습니다.`
      );
    }

    // 참가자 배열에 이름 추가
    names.push(name);
  });

  // 참가자가 없는 경우 오류 처리
  if (names.length === 0) {
    throw new Error('불러올 참가자가 없습니다.');
  }

  // 중복 이름 확인
  const uniqueNames = new Set(names);

  if (uniqueNames.size !== names.length) {
    throw new Error(
      '중복된 이름이 있습니다. 동명이인은 이름 뒤에 번호를 붙여주세요.'
    );
  }

  return names;
}

// 엑셀 불러오기 기능 초기화
export function initExcelImport(): void {

  // HTML에서 필요한 화면 요소 찾기
  const fileInput =
    document.querySelector<HTMLInputElement>('#excelFileInput');

  const importButton =
    document.querySelector<HTMLButtonElement>('#btnImportExcel');

  const status =
    document.querySelector<HTMLDivElement>('#excelImportStatus');

  const namesInput =
    document.querySelector<HTMLTextAreaElement>('#in_names');

  const startButton =
    document.querySelector<HTMLButtonElement>('#btnStart');

  // 필요한 요소가 존재하는지 확인
  if (!fileInput || !importButton || !status ||
      !namesInput || !startButton) {
    console.error('엑셀 불러오기 화면 요소를 찾을 수 없습니다.');
    return;
  }

  // 상태 메시지를 표시하는 함수
  function showStatus(
    message: string,
    type: string = ''
  ): void {
    status!.textContent = message;
    status!.className = type;
  }

  // 엑셀 불러오기 버튼 클릭
  importButton.addEventListener('click', () => {
    fileInput.click();
  });

  // 파일이 선택되었을 때 실행
  fileInput.addEventListener('change', async () => {

    const file = fileInput.files?.[0];

    if (!file) return;

    // 파일 확장자 확인
    if (!file.name.toLowerCase().endsWith('.xlsx')) {
      showStatus('XLSX 파일만 사용할 수 있습니다.', 'error');
      fileInput.value = '';
      return;
    }

    // 처리 도중 버튼 비활성화
    importButton.disabled = true;
    startButton.disabled = true;
    showStatus('엑셀 파일을 읽는 중입니다...');

    try {
      // 엑셀에서 참가자 이름 가져오기
      const names = await readExcelNames(file);

      // 기존 참가자 명단에 이름 입력
      namesInput.value = names.join('\n');

      // 기존 룰렛에 참가자가 변경되었음을 전달
      namesInput.dispatchEvent(
        new Event('input', { bubbles: true })
      );

      // 성공 메시지 표시
      showStatus(
        `${file.name}에서 ${names.length}명을 불러왔습니다.`,
        'success'
      );

    } catch (error) {

      // 오류가 발생했을 때 메시지 표시
      const message =
        error instanceof Error
          ? error.message
          : '알 수 없는 오류가 발생했습니다.';

      showStatus(message, 'error');
      console.error('엑셀 불러오기 오류:', error);

    } finally {

      // 처리 종료 후 버튼 다시 활성화
      importButton.disabled = false;
      startButton.disabled = false;

      // 같은 파일을 다시 선택할 수 있도록 초기화
      fileInput.value = '';
    }
  });
}
