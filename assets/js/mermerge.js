// ===== 常數與設定 =====
const MONTH_NAMES = [
  "JAN", "FEB", "MAR", "APR", "MAY", "JUN",
  "JUL", "AUG", "SEP", "OCT", "NOV", "DEC",
];

const ALL_TASK_COLUMNS = [
  { header: "Pkg ID", key: "pkgID", width: 25 },
  { header: "Pkg Serial", key: "pkgSerial", width: 10 },
  { header: "Pkg Task Type", key: "pkgTaskType", width: 12 },
  { header: "Task ID", key: "taskID", width: 23 },
  { header: "Proc Rev", key: "procRev", width: 8 },
  { header: "WO", key: "wo", width: 10 },
  { header: "WO Task", key: "woTask", width: 8 },
  { header: "Task Title", key: "taskTitle", width: 68 },
  { header: "Pkg Task Status", key: "pkgTaskStatus", width: 12 },
];

const PART_ACT_COLUMNS = [
  { header: "Package", key: "package", width: 25 },
  { header: "Model", key: "model", width: 10 },
  { header: "Type", key: "type", width: 5 },
  { header: "Work Order", key: "workOrder", width: 10 },
  { header: "WO Task", key: "woTask", width: 8 },
  { header: "Task Title", key: "taskTitle", width: 68 },
  { header: "MQ Trx", key: "mqTrx", width: 20 },
  { header: "Part", key: "part", width: 25 },
  { header: "Description", key: "description", width: 30 },
  { header: "Fill Qty", key: "qty", width: 8 },
  { header: "Unit", key: "unit", width: 8 },
  { header: "Avail Status", key: "availStatus", width: 8 },
];

// ===== DOM 元素 =====
const dropZone = document.getElementById("drop-zone");
const filenameDisplay = document.getElementById("files-display");
const allTaskTable = document.getElementById("all-task-table");
const partActTable = document.getElementById("part-activity-table");

const FILE_CATALOG = [
  { name: "All Tasks", columns: ALL_TASK_COLUMNS, table: allTaskTable },
  { name: "Part Activity", columns: PART_ACT_COLUMNS, table: partActTable },
];

// ===== 事件綁定 =====
window.addEventListener("dragover", (e) => e.preventDefault());
window.addEventListener("drop", (e) => e.preventDefault());

dropZone.addEventListener("dragover", (e) => {
  const hasFile = [...e.dataTransfer.items].some((item) => item.kind === "file");
  if (hasFile) {
    e.preventDefault();
    e.dataTransfer.dropEffect = "copy";
  }
});

dropZone.addEventListener("drop", handleDrop);

// ===== 工具函式 =====
function getHash(str) {
  let hash = 0;
  for (const char of str) {
    hash = (hash << 5) - hash + char.charCodeAt(0);
    hash |= 0;
  }
  return `file-${Math.abs(hash)}`;
}

function formatDateStamp(date = new Date()) {
  const month = MONTH_NAMES[date.getMonth()];
  return `${month}-${date.getDate()}-${date.getFullYear()}`;
}

function classifyFiles(files, keyword) {
  return files.filter((file) => file.name.includes(keyword));
}

function normalizeCellValue(value) {
  if (value === null || value === undefined) return "";
  if (typeof value === "object") {
    // 處理 ExcelJS 富文字或超連結/公式結果物件
    if (Array.isArray(value.richText)) {
      return value.richText.map((part) => part.text ?? "").join("");
    }
    if ("text" in value && typeof value.text === "string") {
      return value.text;
    }
    if ("result" in value && value.result !== undefined) {
      return String(value.result);
    }
  }
  return String(value);
}

// ===== UI 操作 =====
function clearFilenameDisplay() {
  filenameDisplay.replaceChildren();
}

function renderFilenameList(files) {
  const fragment = document.createDocumentFragment();
  for (const file of files) {
    const item = document.createElement("div");
    item.id = getHash(file.name);
    item.textContent = file.name;
    fragment.appendChild(item);
  }
  filenameDisplay.appendChild(fragment);
}

function setFileStatus(fileName, status) {
  const element = document.getElementById(getHash(fileName));
  if (!element) return;
  element.classList.remove("success", "fail");
  element.classList.add(status);
}

function clearTable(table) {
  if (!table) return;
  table.replaceChildren();
}

function renderDataTable(table, columns, rows) {
  if (!table) return;

  const dataRows = rows.filter((row) => Object.keys(row).length > 0);
  table.replaceChildren();

  if (dataRows.length === 0) {
    const emptyMsg = document.createElement("caption");
    emptyMsg.textContent = "目前沒有可顯示的資料";
    table.appendChild(emptyMsg);
    return;
  }

  // 表頭
  const thead = document.createElement("thead");
  const headerRow = document.createElement("tr");
  for (const col of columns) {
    const th = document.createElement("th");
    th.textContent = col.header;
    headerRow.appendChild(th);
  }
  thead.appendChild(headerRow);

  // 表身
  const tbody = document.createElement("tbody");
  const fragment = document.createDocumentFragment();

  for (const row of dataRows) {
    const tr = document.createElement("tr");
    for (const col of columns) {
      const td = document.createElement("td");
      td.textContent = normalizeCellValue(row[col.key]);
      tr.appendChild(td);
    }
    fragment.appendChild(tr);
  }

  tbody.appendChild(fragment);
  table.append(thead, tbody);
}

// ===== 核心流程 =====
async function handleDrop(ev) {
  ev.preventDefault();

  const files = [...ev.dataTransfer.items]
    .map((item) => item.getAsFile())
    .filter((file) => file && file.name.toLowerCase().endsWith(".xlsx"));

  clearFilenameDisplay();
  renderFilenameList(files);

  for (const { name, columns, table } of FILE_CATALOG) {
    clearTable(table);

    const matchedFiles = classifyFiles(files, name);
    if (matchedFiles.length === 0) continue;

    const rows = await mergeWorkbooks(matchedFiles, columns);
    if (rows.length > 0) {
      renderDataTable(table, columns, rows);
      await exportToExcel(name, name, columns, rows);
    }
  }
}

async function readRowsFromFile(file, columns) {
  const buffer = await file.arrayBuffer();
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer);

  const worksheet = workbook.worksheets[0];
  if (!worksheet || worksheet.actualRowCount <= 1) {
    return [];
  }

  const headerValues = worksheet.getRow(1).values;
  const columnIndices = columns.map(({ key, header }) => [
    key,
    headerValues.indexOf(header),
  ]);

  const fileRows = [];
  for (let rowNum = 2; rowNum <= worksheet.actualRowCount; rowNum++) {
    const rowValues = worksheet.getRow(rowNum).values;
    const mappedRow = {};
    for (const [key, index] of columnIndices) {
      mappedRow[key] = index !== -1 ? rowValues[index] : null;
    }
    fileRows.push(mappedRow);
  }
  return fileRows;
}

async function mergeWorkbooks(files, columns) {
  const mergedRows = [];

  for (const file of files) {
    try {
      const fileRows = await readRowsFromFile(file, columns);
      if (fileRows.length > 0) {
        if (mergedRows.length > 0) {
          mergedRows.push({}); // 隔開不同工包（僅用於 Excel 匯出）
        }
        mergedRows.push(...fileRows);
      }
      setFileStatus(file.name, "success");
    } catch (error) {
      console.error(`Failed to process ${file.name}:`, error);
      setFileStatus(file.name, "fail");
    }
  }

  return mergedRows;
}

async function exportToExcel(fileName, sheetName, columns, rows) {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet(sheetName, {
    views: [{ state: "frozen", ySplit: 1 }],
  });

  worksheet.columns = columns;
  worksheet.addRows(rows);

  const outputName = `${fileName}_${formatDateStamp()}.xlsx`;
  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });

  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = outputName;
  document.body.appendChild(link);
  // link.click();
  link.remove();
  URL.revokeObjectURL(url);
}