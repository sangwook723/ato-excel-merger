// 요소
const fileAInput = document.getElementById("fileA");
const fileBInput = document.getElementById("fileB");
const mergeButton = document.getElementById("mergeButton");
const statusDiv = document.getElementById("status");

// 파일 선택 → 병합 버튼 활성화
function updateButtonState() {
  if (fileAInput.files.length > 0 && fileBInput.files.length > 0) {
    mergeButton.disabled = false;
    statusDiv.textContent = "두 파일이 준비되었습니다.";
  } else {
    mergeButton.disabled = true;
    statusDiv.textContent = "";
  }
}
fileAInput.addEventListener("change", updateButtonState);
fileBInput.addEventListener("change", updateButtonState);

// 누르면 A+B 읽기
mergeButton.addEventListener("click", () => {
  const fileA = fileAInput.files[0];
  const fileB = fileBInput.files[0];

  const readerA = new FileReader();
  const readerB = new FileReader();

  let rowsA = null;
  let rowsB = null;

  // A 읽기
  readerA.onload = (e) => {
    const wbA = XLSX.read(new Uint8Array(e.target.result), { type: "array" });
    rowsA = XLSX.utils.sheet_to_json(wbA.Sheets[wbA.SheetNames[0]], {
      header: 1,
    });
    readerB.readAsArrayBuffer(fileB);
  };
  readerA.readAsArrayBuffer(fileA);

  // B 읽기
  readerB.onload = (e2) => {
    const wbB = XLSX.read(new Uint8Array(e2.target.result), { type: "array" });
    rowsB = XLSX.utils.sheet_to_json(wbB.Sheets[wbB.SheetNames[0]], {
      header: 1,
    });
    createC(rowsA, rowsB);
  };
  readerB.readAsArrayBuffer(fileB);
});

// ============================================================
// C 생성
// ============================================================
function createC(rowsA, rowsB) {
  if (!rowsA || !rowsB) {
    statusDiv.textContent = "파일 읽기 오류 발생";
    return;
  }

  // A: 기획사(F=5), 정산금액(K=10) → 정수 합산
  const totals = {};
  rowsA.forEach((r) => {
    const agency = r[5];
    const val = Math.round(Number(r[10]) || 0);
    if (!agency) return;
    if (!totals[agency]) totals[agency] = 0;
    totals[agency] += val;
  });

  const AGENCY_COL = 0;
  const MONTH_COL = 1;
  const PAID_COL = 6;

  const newRows = [];
  let currentAgency = null;
  let monthValues = [];
  let lastMonthIndex = null;

  for (let i = 0; i < rowsB.length; i++) {
    const row = [...rowsB[i]];
    const agencyText = row[AGENCY_COL] ? String(row[AGENCY_COL]).trim() : "";

    // 헤더
    if (agencyText === "업체명") {
      newRows.push(row);
      currentAgency = null;
      monthValues = [];
      lastMonthIndex = null;
      continue;
    }

    const isTotal = agencyText.endsWith("합계");
    const isAgency = agencyText !== "" && !isTotal;
    const hasMonth = row[MONTH_COL] !== "" && row[MONTH_COL] !== undefined;

    const isMonthRow = hasMonth && !isTotal;

    // 월별 행
    if (isMonthRow) {
      if (isAgency) {
        currentAgency = agencyText;
        monthValues = [];
        lastMonthIndex = null;
      }
      const h = Math.round(Number(row[PAID_COL]) || 0);
      row[PAID_COL] = h;
      monthValues.push(h);

      newRows.push(row);
      lastMonthIndex = newRows.length - 1;
      continue;
    }

    // 합계 행
    if (isTotal) {
      const agencyName = agencyText.replace("합계", "").trim();
      const extra = Math.round(totals[agencyName] || 0);

      // 새 줄 삽입
      if (lastMonthIndex !== null) {
        const inserted = new Array(row.length).fill("");
        inserted[AGENCY_COL] = "";
        inserted[PAID_COL] = extra;
        newRows.splice(lastMonthIndex + 1, 0, inserted);
      }

      // 합계 업데이트
      const sumMonths = monthValues.reduce((a, b) => a + b, 0);
      row[PAID_COL] = Math.round(sumMonths + extra);

      newRows.push(row);

      currentAgency = null;
      monthValues = [];
      lastMonthIndex = null;
      continue;
    }

    newRows.push(row);
  }

  // C 다운로드
  const sheet = XLSX.utils.aoa_to_sheet(newRows);

  // 🔥 C: A열 폭 20
  sheet['!cols'] = [
    { wch: 20 }, { wch: 10 }, { wch: 10 }, { wch: 10 },
    { wch: 10 }, { wch: 10 }, { wch: 10 }
  ];

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, sheet, "정산결과");

  const now = new Date();
  const fn = `정산C_${now.getFullYear()}${String(now.getMonth()+1).padStart(2,"0")}${String(now.getDate()).padStart(2,"0")}.xlsx`;
  XLSX.writeFile(wb, fn);

  statusDiv.textContent = "C 파일이 생성되었습니다.";

  // D 생성을 위한 저장
  window.newRowsForC = newRows;
}

// ============================================================
// 체크박스 단독 선택
// ============================================================
const check1 = document.getElementById("check1");
const check2 = document.getElementById("check2");

check1.addEventListener("change", () => {
  if (check1.checked) check2.checked = false;
});

check2.addEventListener("change", () => {
  if (check2.checked) check1.checked = false;
});

// ============================================================
// 실행 → D 생성
// ============================================================
document.getElementById("runButton").addEventListener("click", () => {
  if (!window.newRowsForC) {
    alert("먼저 C 파일을 생성하세요.");
    return;
  }

  const rows = window.newRowsForC;
  const AGENCY_COL = 0;
  const PAID_COL = 6;

  let resultRows = [];
  let block = [];
  let sum = null;

  resultRows.push(rows[0]); // 헤더

  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    const a = row[AGENCY_COL] ? String(row[AGENCY_COL]).trim() : "";

    const isAgency = a !== "" && !a.endsWith("합계");
    const isTotal = a.endsWith("합계");

    if (isAgency) {
      if (block.length > 0 && sum !== null) addBlock(block, sum);
      block = [row];
      sum = null;
      continue;
    }

    if (!isAgency && !isTotal) {
      block.push(row);
      continue;
    }

    if (isTotal) {
      block.push(row);
      sum = Number(row[PAID_COL]) || 0;
    }
  }

  if (block.length > 0 && sum !== null) addBlock(block, sum);

  function addBlock(block, sum) {
    if (check1.checked && sum < 50000) resultRows.push(...block);
    else if (check2.checked && sum >= 50000) resultRows.push(...block);
  }

  const sheet = XLSX.utils.aoa_to_sheet(resultRows);

  // 🔥 D: A열 폭 20 적용
  sheet['!cols'] = [
    { wch: 20 }, { wch: 10 }, { wch: 10 }, { wch: 10 },
    { wch: 10 }, { wch: 10 }, { wch: 10 }
  ];

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, sheet, "필터결과");

  const now = new Date();
  const fn = `정산D_${now.getFullYear()}${String(now.getMonth()+1).padStart(2,"0")}${String(now.getDate()).padStart(2,"0")}.xlsx`;

  XLSX.writeFile(wb, fn);
});
