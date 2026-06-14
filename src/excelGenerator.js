import ExcelJS from 'exceljs';

// Convert column index (1-based) to Excel letter (e.g. 1 -> A, 27 -> AA)
function colIndexToLetter(colIndex) {
  let temp, letter = '';
  while (colIndex > 0) {
    temp = (colIndex - 1) % 26;
    letter = String.fromCharCode(65 + temp) + letter;
    colIndex = (colIndex - temp - 1) / 26;
  }
  return letter;
}

export async function generateExcel(year, month, holidays = []) {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Trang tính1', {
    views: [{ showGridLines: true }]
  });

  const numDays = new Date(year, month, 0).getDate();

  // Filter active days (non-holiday, keeping weekends)
  const activeDays = [];
  for (let d = 1; d <= numDays; d++) {
    const isHoliday = holidays.includes(d);
    if (!isHoliday) {
      activeDays.push(d);
    }
  }

  const startCol = 4; // Column D
  const endCol = startCol + activeDays.length - 1;
  const presentCol = endCol + 1;
  const absentCol = endCol + 2;
  const noteCol = endCol + 3;

  const startColLetter = colIndexToLetter(startCol);
  const endColLetter = colIndexToLetter(endCol);
  const presentColLetter = colIndexToLetter(presentCol);
  const absentColLetter = colIndexToLetter(absentCol);
  const noteColLetter = colIndexToLetter(noteCol);

  // Set column widths
  sheet.getColumn(1).width = 6;     // A: STT
  sheet.getColumn(2).width = 16;    // B: Lớp
  sheet.getColumn(3).width = 8;     // C: Sỉ số
  
  for (let i = 0; i < activeDays.length; i++) {
    const colIndex = startCol + i;
    const day = activeDays[i];
    const date = new Date(year, month - 1, day);
    const dayOfWeek = date.getDay();
    const isWeekend = dayOfWeek === 0 || dayOfWeek === 6;
    if (isWeekend) {
      sheet.getColumn(colIndex).width = 3.5;
    } else {
      sheet.getColumn(colIndex).width = 6.5;
    }
  }

  sheet.getColumn(presentCol).width = 12; // Hiện diện
  sheet.getColumn(absentCol).width = 10;  // Vắng
  sheet.getColumn(noteCol).width = 12;    // Ghi chú

  // Styles
  const fontName = 'Times New Roman';
  const fontRegular = { name: fontName, size: 13 };
  const fontBold = { name: fontName, size: 13, bold: true };
  const fontItalic = { name: fontName, size: 13, italic: true };
  const fontBoldItalic = { name: fontName, size: 13, bold: true, italic: true };
  const fontTitle = { name: fontName, size: 18, bold: true };

  const thinBorder = {
    top: { style: 'thin' },
    left: { style: 'thin' },
    bottom: { style: 'thin' },
    right: { style: 'thin' }
  };
  
  const centerAlign = { horizontal: 'center', vertical: 'middle', wrapText: true };
  const leftAlign = { horizontal: 'left', vertical: 'middle' };
  const rightAlign = { horizontal: 'right', vertical: 'middle' };

  // Helper to apply borders to a range of cells
  const borderRange = (startRow, endRow, startC, endC) => {
    for (let r = startRow; r <= endRow; r++) {
      for (let c = startC; c <= endC; c++) {
        sheet.getCell(r, c).border = thinBorder;
      }
    }
  };

  // ==========================================
  // TABLE 1: THẠNH YÊN
  // ==========================================

  // Row 2: Title Table 1
  sheet.mergeCells(2, startCol, 2, endCol);
  const t1Title = sheet.getCell(2, startCol);
  t1Title.value = 'SỔ BÁO ĂN  ĐIỂM THẠNH YÊN';
  t1Title.font = fontTitle;
  t1Title.alignment = centerAlign;
  sheet.getRow(2).height = 24;

  // Headers (Row 3, 4, 5) - Merging A, B, C, X, Y, Z
  sheet.mergeCells('A3:A5');
  const hA = sheet.getCell('A3');
  hA.value = 'STT';
  hA.font = fontBold;
  hA.alignment = centerAlign;

  sheet.mergeCells('B3:B5');
  const hB = sheet.getCell('B3');
  hB.value = 'Lớp';
  hB.font = fontBold;
  hB.alignment = centerAlign;

  sheet.mergeCells('C3:C5');
  const hC = sheet.getCell('C3');
  hC.value = 'Sỉ số';
  hC.font = fontBold;
  hC.alignment = centerAlign;

  sheet.mergeCells(3, presentCol, 5, presentCol);
  const hPres = sheet.getCell(3, presentCol);
  hPres.value = 'Hiện diện';
  hPres.font = fontBold;
  hPres.alignment = centerAlign;

  sheet.mergeCells(3, absentCol, 5, absentCol);
  const hAbs = sheet.getCell(3, absentCol);
  hAbs.value = 'Vắng';
  hAbs.font = fontBold;
  hAbs.alignment = centerAlign;

  sheet.mergeCells(3, noteCol, 5, noteCol);
  const hNote = sheet.getCell(3, noteCol);
  hNote.value = 'Ghi chú';
  hNote.font = fontBold;
  hNote.alignment = centerAlign;

  // Day columns headers
  for (let i = 0; i < activeDays.length; i++) {
    const c = startCol + i;
    const day = activeDays[i];
    const date = new Date(year, month - 1, day);
    const dayOfWeek = date.getDay();
    const isWeekend = dayOfWeek === 0 || dayOfWeek === 6;

    const cellRow4 = sheet.getCell(4, c);
    const cellRow5 = sheet.getCell(5, c);

    cellRow4.alignment = centerAlign;
    cellRow5.alignment = centerAlign;

    if (isWeekend) {
      cellRow4.value = null;
      cellRow5.value = null;
    } else {
      cellRow4.value = day;
      cellRow4.font = fontBold;
      cellRow5.value = 'HD';
      cellRow5.font = fontBold;
    }
  }

  // Border headers
  borderRange(3, 5, 1, noteCol);

  // Table 1 Classes
  const t1Classes = [
    { stt: 1, name: 'NHÓM', row: 6 },
    { stt: 2, name: 'MẦM 2', row: 8 },
    { stt: 3, name: 'CHỒI 3', row: 10 },
    { stt: 4, name: 'CHỒI 4', row: 12 },
    { stt: 5, name: 'LÁ 3', row: 14 },
    { stt: 6, name: 'LÁ 4', row: 16 }
  ];

  t1Classes.forEach(({ stt, name, row }) => {
    // STT
    sheet.getCell(row, 1).value = stt;
    sheet.getCell(row, 1).font = fontRegular;
    sheet.getCell(row, 1).alignment = centerAlign;
    sheet.mergeCells(row, 1, row + 1, 1);

    // Lớp
    sheet.getCell(row, 2).value = name;
    sheet.getCell(row, 2).font = fontBold;
    sheet.getCell(row, 2).alignment = leftAlign;

    sheet.getCell(row + 1, 2).value = '    Có P';
    sheet.getCell(row + 1, 2).font = fontRegular;
    sheet.getCell(row + 1, 2).alignment = leftAlign;

    // Sỉ số (empty, teacher fills in)
    sheet.getCell(row, 3).font = fontRegular;
    sheet.getCell(row, 3).alignment = centerAlign;
    sheet.mergeCells(row, 3, row + 1, 3);

    // Day columns for this class - empty
    for (let c = startCol; c <= endCol; c++) {
      sheet.getCell(row, c).alignment = centerAlign;
      sheet.getCell(row, c).font = fontRegular;
      
      sheet.getCell(row + 1, c).alignment = centerAlign;
      sheet.getCell(row + 1, c).font = fontRegular;
    }

    // Formulas in Hiện diện column (presentCol)
    sheet.getCell(row, presentCol).value = { formula: `sum(${startColLetter}${row}:${endColLetter}${row})` };
    sheet.getCell(row, presentCol).font = fontBold;
    sheet.getCell(row, presentCol).alignment = centerAlign;

    sheet.getCell(row + 1, presentCol).value = { formula: `sum(${startColLetter}${row + 1}:${endColLetter}${row + 1})` };
    sheet.getCell(row + 1, presentCol).font = fontRegular;
    sheet.getCell(row + 1, presentCol).alignment = centerAlign;
  });

  borderRange(6, 17, 1, noteCol);

  // Totals Row 18: TSHD (Tổng số hiện diện)
  const r18A = sheet.getCell(18, 1);
  r18A.value = '    TSHD';
  r18A.font = fontBold;
  r18A.alignment = leftAlign;
  sheet.mergeCells(18, 1, 18, 2);

  // Column C: Sỉ số TSHD formula
  sheet.getCell(18, 3).value = { formula: 'sum(C6+C8+C10+C12+C14+C16)+C7+C9+C11+C13+C15+C17' };
  sheet.getCell(18, 3).font = fontBold;
  sheet.getCell(18, 3).alignment = centerAlign;

  // Day columns TSHD formulas
  for (let i = 0; i < activeDays.length; i++) {
    const c = startCol + i;
    const colLetter = colIndexToLetter(c);
    const day = activeDays[i];
    const date = new Date(year, month - 1, day);
    const dayOfWeek = date.getDay();
    const isWeekend = dayOfWeek === 0 || dayOfWeek === 6;

    const cell = sheet.getCell(18, c);
    cell.font = fontBold;
    cell.alignment = centerAlign;
    
    if (isWeekend) {
      cell.value = null;
    } else {
      cell.value = { formula: `sum(${colLetter}6+${colLetter}8+${colLetter}10+${colLetter}12+${colLetter}14+${colLetter}16)` };
    }
  }

  // Column X, Y, Z TSHD formulas
  sheet.getCell(18, presentCol).value = { formula: `sum(${startColLetter}18:${endColLetter}18)` };
  sheet.getCell(18, presentCol).font = fontBold;
  sheet.getCell(18, presentCol).alignment = centerAlign;

  sheet.getCell(18, absentCol).value = { formula: 'sum(Y6+Y8+Y10+Y12+Y14+Y16)' };
  sheet.getCell(18, absentCol).font = fontBold;
  sheet.getCell(18, absentCol).alignment = centerAlign;

  sheet.getCell(18, noteCol).value = { formula: 'sum(Z6+Z8+Z10+Z12+Z14+Z16)' };
  sheet.getCell(18, noteCol).font = fontBold;
  sheet.getCell(18, noteCol).alignment = centerAlign;

  // Totals Row 19: Có P (Tổng số vắng có phép)
  const r19B = sheet.getCell(19, 2);
  r19B.value = '    Có P';
  r19B.font = fontBold;
  r19B.alignment = leftAlign;

  // Column C: Sỉ số Có P formula
  sheet.getCell(19, 3).value = { formula: '(C7+C9+C11+C13+C15+C17)' };
  sheet.getCell(19, 3).font = fontBold;
  sheet.getCell(19, 3).alignment = centerAlign;

  // Day columns Có P formulas
  for (let i = 0; i < activeDays.length; i++) {
    const c = startCol + i;
    const colLetter = colIndexToLetter(c);
    const day = activeDays[i];
    const date = new Date(year, month - 1, day);
    const dayOfWeek = date.getDay();
    const isWeekend = dayOfWeek === 0 || dayOfWeek === 6;

    const cell = sheet.getCell(19, c);
    cell.font = fontBold;
    cell.alignment = centerAlign;
    
    if (isWeekend) {
      cell.value = null;
    } else {
      cell.value = { formula: `(${colLetter}7+${colLetter}9+${colLetter}11+${colLetter}13+${colLetter}15+${colLetter}17)` };
    }
  }

  // Column X, Y, Z Có P formulas
  sheet.getCell(19, presentCol).value = { formula: `sum(${startColLetter}19:${endColLetter}19)` };
  sheet.getCell(19, presentCol).font = fontBold;
  sheet.getCell(19, presentCol).alignment = centerAlign;

  sheet.getCell(19, absentCol).value = { formula: '(Y7+Y9+Y11+Y13+Y15+Y17)' };
  sheet.getCell(19, absentCol).font = fontBold;
  sheet.getCell(19, absentCol).alignment = centerAlign;

  sheet.getCell(19, noteCol).value = { formula: '(Z7+Z9+Z11+Z13+Z15+Z17)' };
  sheet.getCell(19, noteCol).font = fontBold;
  sheet.getCell(19, noteCol).alignment = centerAlign;

  // Totals Row 20: TS Ă (Tổng số ăn)
  const r20B = sheet.getCell(20, 2);
  r20B.value = 'TS Ă';
  r20B.font = fontBold;
  r20B.alignment = leftAlign;

  // Column C: Sỉ số TS Ă formula
  sheet.getCell(20, 3).value = { formula: 'C18' };
  sheet.getCell(20, 3).font = fontBold;
  sheet.getCell(20, 3).alignment = centerAlign;

  // Day columns TS Ă formulas
  for (let i = 0; i < activeDays.length; i++) {
    const c = startCol + i;
    const colLetter = colIndexToLetter(c);
    const day = activeDays[i];
    const date = new Date(year, month - 1, day);
    const dayOfWeek = date.getDay();
    const isWeekend = dayOfWeek === 0 || dayOfWeek === 6;

    const cell = sheet.getCell(20, c);
    cell.font = fontBold;
    cell.alignment = centerAlign;
    
    if (isWeekend) {
      cell.value = null;
    } else {
      cell.value = { formula: `${colLetter}18` };
    }
  }

  // Column X, Y, Z TS Ă formulas
  sheet.getCell(20, presentCol).value = { formula: `sum(${startColLetter}20:${endColLetter}20)` };
  sheet.getCell(20, presentCol).font = fontBold;
  sheet.getCell(20, presentCol).alignment = centerAlign;

  sheet.getCell(20, absentCol).value = { formula: 'Y18' };
  sheet.getCell(20, absentCol).font = fontBold;
  sheet.getCell(20, absentCol).alignment = centerAlign;

  sheet.getCell(20, noteCol).value = { formula: 'Z18' };
  sheet.getCell(20, noteCol).font = fontBold;
  sheet.getCell(20, noteCol).alignment = centerAlign;

  borderRange(18, 20, 1, noteCol);

  // Row 21: Signature label
  sheet.mergeCells('B21:D21');
  const sigLabel = sheet.getCell('B21');
  sigLabel.value = 'Người điểm danh';
  sigLabel.font = fontItalic;
  sigLabel.alignment = leftAlign;

  // Row 24: Signature name (placed in columns toward the right)
  const sigCol = Math.max(startCol, endCol - 3);
  sheet.mergeCells(24, sigCol, 24, endCol);
  const sigName = sheet.getCell(24, sigCol);
  sigName.value = 'Phan Thị Lệ Hoa';
  sigName.font = fontBold;
  sigName.alignment = centerAlign;


  // ==========================================
  // TABLE 2: THẠNH AN
  // ==========================================

  // Row 27: Title Table 2
  sheet.mergeCells(27, startCol, 27, endCol);
  const t2Title = sheet.getCell(27, startCol);
  t2Title.value = 'SỔ BÁO ĂN  ĐIỂM THẠNH AN';
  t2Title.font = fontTitle;
  t2Title.alignment = centerAlign;
  sheet.getRow(27).height = 24;

  // Row 29: Month & School Year Title
  sheet.mergeCells(29, 1, 29, 11);
  const t2Month = sheet.getCell(29, 1);
  t2Month.value = `      Tháng ${month} Năm ${year - 1} -   ${year}`;
  t2Month.font = fontBold;
  t2Month.alignment = leftAlign;

  // Headers (Row 30, 31, 32)
  sheet.mergeCells('A30:A32');
  const hA2 = sheet.getCell('A30');
  hA2.value = 'STT';
  hA2.font = fontBold;
  hA2.alignment = centerAlign;

  sheet.mergeCells('B30:B32');
  const hB2 = sheet.getCell('B30');
  hB2.value = 'Lớp';
  hB2.font = fontBold;
  hB2.alignment = centerAlign;

  sheet.mergeCells('C30:C32');
  const hC2 = sheet.getCell('C30');
  hC2.value = 'Sỉ số';
  hC2.font = fontBold;
  hC2.alignment = centerAlign;

  sheet.mergeCells(30, presentCol, 32, presentCol);
  const hPres2 = sheet.getCell(30, presentCol);
  hPres2.value = 'Hiện diện';
  hPres2.font = fontBold;
  hPres2.alignment = centerAlign;

  sheet.mergeCells(30, absentCol, 32, absentCol);
  const hAbs2 = sheet.getCell(30, absentCol);
  hAbs2.value = 'Vắng';
  hAbs2.font = fontBold;
  hAbs2.alignment = centerAlign;

  sheet.mergeCells(30, noteCol, 32, noteCol);
  const hNote2 = sheet.getCell(30, noteCol);
  hNote2.value = 'Ghi chú';
  hNote2.font = fontBold;
  hNote2.alignment = centerAlign;

  // Day columns headers for Table 2
  for (let i = 0; i < activeDays.length; i++) {
    const c = startCol + i;
    const day = activeDays[i];
    const date = new Date(year, month - 1, day);
    const dayOfWeek = date.getDay();
    const isWeekend = dayOfWeek === 0 || dayOfWeek === 6;

    const cellRow31 = sheet.getCell(31, c);
    const cellRow32 = sheet.getCell(32, c);

    cellRow31.alignment = centerAlign;
    cellRow32.alignment = centerAlign;

    if (isWeekend) {
      cellRow31.value = null;
      cellRow32.value = null;
    } else {
      cellRow31.value = day;
      cellRow31.font = fontBold;
      cellRow32.value = 'HD';
      cellRow32.font = fontBold;
    }
  }

  borderRange(30, 32, 1, noteCol);

  // Table 2 Classes
  const t2Classes = [
    { stt: 1, name: 'MẦM  1', row: 33 },
    { stt: 2, name: 'CHỒI 1', row: 35 },
    { stt: 3, name: 'CHỒI 2', row: 37 },
    { stt: 4, name: 'LÁ 1', row: 39 },
    { stt: 5, name: 'LÁ 2', row: 41 }
  ];

  t2Classes.forEach(({ stt, name, row }) => {
    // STT
    sheet.getCell(row, 1).value = stt;
    sheet.getCell(row, 1).font = fontRegular;
    sheet.getCell(row, 1).alignment = centerAlign;
    sheet.mergeCells(row, 1, row + 1, 1);

    // Lớp
    sheet.getCell(row, 2).value = name;
    sheet.getCell(row, 2).font = fontBold;
    sheet.getCell(row, 2).alignment = leftAlign;

    sheet.getCell(row + 1, 2).value = '    Có P';
    sheet.getCell(row + 1, 2).font = fontRegular;
    sheet.getCell(row + 1, 2).alignment = leftAlign;

    // Sỉ số (empty, teacher fills in)
    sheet.getCell(row, 3).font = fontRegular;
    sheet.getCell(row, 3).alignment = centerAlign;
    sheet.mergeCells(row, 3, row + 1, 3);

    // Day columns for this class - empty
    for (let c = startCol; c <= endCol; c++) {
      sheet.getCell(row, c).alignment = centerAlign;
      sheet.getCell(row, c).font = fontRegular;
      
      sheet.getCell(row + 1, c).alignment = centerAlign;
      sheet.getCell(row + 1, c).font = fontRegular;
    }

    // Formulas in Hiện diện column (presentCol)
    sheet.getCell(row, presentCol).value = { formula: `sum(${startColLetter}${row}:${endColLetter}${row})` };
    sheet.getCell(row, presentCol).font = fontBold;
    sheet.getCell(row, presentCol).alignment = centerAlign;

    sheet.getCell(row + 1, presentCol).value = { formula: `sum(${startColLetter}${row + 1}:${endColLetter}${row + 1})` };
    sheet.getCell(row + 1, presentCol).font = fontRegular;
    sheet.getCell(row + 1, presentCol).alignment = centerAlign;
  });

  borderRange(33, 42, 1, noteCol);

  // Totals Row 44: TS HD (Tổng số hiện diện Thạnh An)
  const r44B = sheet.getCell(44, 2);
  r44B.value = 'TS  HD  ';
  r44B.font = fontBold;
  r44B.alignment = leftAlign;

  // Column C: Sỉ số TS HD
  sheet.getCell(44, 3).value = { formula: 'C33+C35+C39+C41+C37' };
  sheet.getCell(44, 3).font = fontBold;
  sheet.getCell(44, 3).alignment = centerAlign;

  // Day columns TS HD formulas
  for (let i = 0; i < activeDays.length; i++) {
    const c = startCol + i;
    const colLetter = colIndexToLetter(c);
    const day = activeDays[i];
    const date = new Date(year, month - 1, day);
    const dayOfWeek = date.getDay();
    const isWeekend = dayOfWeek === 0 || dayOfWeek === 6;

    const cell = sheet.getCell(44, c);
    cell.font = fontBold;
    cell.alignment = centerAlign;
    
    if (isWeekend) {
      cell.value = null;
    } else {
      cell.value = { formula: `SUM(${colLetter}33+${colLetter}35+${colLetter}37+${colLetter}39+${colLetter}41)` };
    }
  }

  // Column X, Y, Z TS HD formulas
  sheet.getCell(44, presentCol).value = { formula: `sum(${startColLetter}44:${endColLetter}44)` };
  sheet.getCell(44, presentCol).font = fontBold;
  sheet.getCell(44, presentCol).alignment = centerAlign;

  sheet.getCell(44, absentCol).value = { formula: 'SUM(Y33+Y35+Y37+Y39+Y41)' };
  sheet.getCell(44, absentCol).font = fontBold;
  sheet.getCell(44, absentCol).alignment = centerAlign;

  sheet.getCell(44, noteCol).value = { formula: 'SUM(Z33+Z35+Z37+Z39+Z41)' };
  sheet.getCell(44, noteCol).font = fontBold;
  sheet.getCell(44, noteCol).alignment = centerAlign;

  // Totals Row 45: Có P (Tổng số vắng có phép Thạnh An) - FIXED formula mapping!
  const r45B = sheet.getCell(45, 2);
  r45B.value = '    Có P';
  r45B.font = fontBold;
  r45B.alignment = leftAlign;

  // Column C: Sỉ số Có P
  sheet.getCell(45, 3).value = { formula: '(C34+C36+C40+C38+C42)' };
  sheet.getCell(45, 3).font = fontBold;
  sheet.getCell(45, 3).alignment = centerAlign;

  // Day columns Có P formulas
  for (let i = 0; i < activeDays.length; i++) {
    const c = startCol + i;
    const colLetter = colIndexToLetter(c);
    const day = activeDays[i];
    const date = new Date(year, month - 1, day);
    const dayOfWeek = date.getDay();
    const isWeekend = dayOfWeek === 0 || dayOfWeek === 6;

    const cell = sheet.getCell(45, c);
    cell.font = fontBold;
    cell.alignment = centerAlign;
    
    if (isWeekend) {
      cell.value = null;
    } else {
      cell.value = { formula: `(${colLetter}34+${colLetter}36+${colLetter}40+${colLetter}38+${colLetter}42)` };
    }
  }

  // Column X, Y, Z Có P formulas
  sheet.getCell(45, presentCol).value = { formula: `sum(${startColLetter}45:${endColLetter}45)` };
  sheet.getCell(45, presentCol).font = fontBold;
  sheet.getCell(45, presentCol).alignment = centerAlign;

  sheet.getCell(45, absentCol).value = { formula: '(Y34+Y36+Y40+Y38+Y42)' };
  sheet.getCell(45, absentCol).font = fontBold;
  sheet.getCell(45, absentCol).alignment = centerAlign;

  sheet.getCell(45, noteCol).value = { formula: '(Z34+Z36+Z40+Z38+Z42)' };
  sheet.getCell(45, noteCol).font = fontBold;
  sheet.getCell(45, noteCol).alignment = centerAlign;

  // Totals Row 46: TS Ă (Tổng số ăn Thạnh An)
  const r46B = sheet.getCell(46, 2);
  r46B.value = 'TS Ă';
  r46B.font = fontBold;
  r46B.alignment = leftAlign;

  // Column C: Sỉ số TS Ă
  sheet.getCell(46, 3).value = { formula: 'C44' };
  sheet.getCell(46, 3).font = fontBold;
  sheet.getCell(46, 3).alignment = centerAlign;

  // Day columns TS Ă formulas
  for (let i = 0; i < activeDays.length; i++) {
    const c = startCol + i;
    const colLetter = colIndexToLetter(c);
    const day = activeDays[i];
    const date = new Date(year, month - 1, day);
    const dayOfWeek = date.getDay();
    const isWeekend = dayOfWeek === 0 || dayOfWeek === 6;

    const cell = sheet.getCell(46, c);
    cell.font = fontBold;
    cell.alignment = centerAlign;
    
    if (isWeekend) {
      cell.value = null;
    } else {
      cell.value = { formula: `${colLetter}44` };
    }
  }

  // Column X, Y, Z TS Ă formulas
  sheet.getCell(46, presentCol).value = { formula: `sum(${startColLetter}46:${endColLetter}46)` };
  sheet.getCell(46, presentCol).font = fontBold;
  sheet.getCell(46, presentCol).alignment = centerAlign;

  sheet.getCell(46, absentCol).value = { formula: 'Y44' };
  sheet.getCell(46, absentCol).font = fontBold;
  sheet.getCell(46, absentCol).alignment = centerAlign;

  sheet.getCell(46, noteCol).value = { formula: 'Z44' };
  sheet.getCell(46, noteCol).font = fontBold;
  sheet.getCell(46, noteCol).alignment = centerAlign;

  // Totals Row 47: TS VTT (Tổng số vắng toàn trường)
  const r47B = sheet.getCell(47, 2);
  r47B.value = 'TS VTT';
  r47B.font = fontBold;
  r47B.alignment = leftAlign;

  // Column C: Sỉ số TS VTT
  sheet.getCell(47, 3).value = { formula: 'C45+C19' };
  sheet.getCell(47, 3).font = fontBold;
  sheet.getCell(47, 3).alignment = centerAlign;

  // Day columns TS VTT formulas
  for (let i = 0; i < activeDays.length; i++) {
    const c = startCol + i;
    const colLetter = colIndexToLetter(c);
    const day = activeDays[i];
    const date = new Date(year, month - 1, day);
    const dayOfWeek = date.getDay();
    const isWeekend = dayOfWeek === 0 || dayOfWeek === 6;

    const cell = sheet.getCell(47, c);
    cell.font = fontBold;
    cell.alignment = centerAlign;
    
    if (isWeekend) {
      cell.value = null;
    } else {
      cell.value = { formula: `${colLetter}45+${colLetter}19` };
    }
  }

  // Column X, Y, Z TS VTT formulas
  sheet.getCell(47, presentCol).value = { formula: `sum(${startColLetter}47:${endColLetter}47)` };
  sheet.getCell(47, presentCol).font = fontBold;
  sheet.getCell(47, presentCol).alignment = centerAlign;

  sheet.getCell(47, absentCol).value = { formula: 'Y45+Y19' };
  sheet.getCell(47, absentCol).font = fontBold;
  sheet.getCell(47, absentCol).alignment = centerAlign;

  sheet.getCell(47, noteCol).value = { formula: 'Z45+Z19' };
  sheet.getCell(47, noteCol).font = fontBold;
  sheet.getCell(47, noteCol).alignment = centerAlign;

  // Totals Row 48: TS Ă TT (Tổng số ăn toàn trường)
  const r48B = sheet.getCell(48, 2);
  r48B.value = 'TS Ă TT';
  r48B.font = fontBold;
  r48B.alignment = leftAlign;

  // Column C: Sỉ số TS Ă TT
  sheet.getCell(48, 3).value = { formula: 'SUM(C18+C44)' };
  sheet.getCell(48, 3).font = fontBold;
  sheet.getCell(48, 3).alignment = centerAlign;

  // Day columns TS Ă TT formulas
  for (let i = 0; i < activeDays.length; i++) {
    const c = startCol + i;
    const colLetter = colIndexToLetter(c);
    const day = activeDays[i];
    const date = new Date(year, month - 1, day);
    const dayOfWeek = date.getDay();
    const isWeekend = dayOfWeek === 0 || dayOfWeek === 6;

    const cell = sheet.getCell(48, c);
    cell.font = fontBold;
    cell.alignment = centerAlign;
    
    if (isWeekend) {
      cell.value = null;
    } else {
      cell.value = { formula: `SUM(${colLetter}18+${colLetter}44)` };
    }
  }

  // Column X, Y, Z TS Ă TT formulas
  sheet.getCell(48, presentCol).value = { formula: `sum(${startColLetter}48:${endColLetter}48)` };
  sheet.getCell(48, presentCol).font = fontBold;
  sheet.getCell(48, presentCol).alignment = centerAlign;

  sheet.getCell(48, absentCol).value = { formula: 'SUM(Y18+Y44)' };
  sheet.getCell(48, absentCol).font = fontBold;
  sheet.getCell(48, absentCol).alignment = centerAlign;

  sheet.getCell(48, noteCol).value = { formula: 'SUM(Z18+Z44)' };
  sheet.getCell(48, noteCol).font = fontBold;
  sheet.getCell(48, noteCol).alignment = centerAlign;

  borderRange(44, 48, 1, noteCol);

  // Row 49: Signature label Table 2
  sheet.mergeCells('B49:C49');
  const sigLabel2 = sheet.getCell('B49');
  sigLabel2.value = 'Người điểm danh';
  sigLabel2.font = fontItalic;
  sigLabel2.alignment = leftAlign;

  const principalCol = Math.max(startCol + 5, endCol - 5);
  const principalColEnd = principalCol + 4;
  sheet.mergeCells(49, principalCol, 49, principalColEnd);
  const sigLabelPrincipal = sheet.getCell(49, principalCol);
  sigLabelPrincipal.value = 'P.Hiệu trưởng';
  sigLabelPrincipal.font = fontBoldItalic;
  sigLabelPrincipal.alignment = centerAlign;

  // Row 60: Principal signature name
  sheet.mergeCells(60, principalCol, 60, principalColEnd);
  const sigNamePrincipal = sheet.getCell(60, principalCol);
  sigNamePrincipal.value = 'Phan Thị Lệ Hoa';
  sigNamePrincipal.font = fontBold;
  sigNamePrincipal.alignment = centerAlign;

  // Generate Excel buffer
  const buffer = await workbook.xlsx.writeBuffer();
  return buffer;
}
