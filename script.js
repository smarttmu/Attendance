// Attendance signature detector
// Everything runs in the browser: Excel parsing, OCR, table-row detection,
// signature ink detection, manual review, and CSV export.

// DOM references -------------------------------------------------------------
const elements = {
  excelInput: document.querySelector("#excelInput"),
  scanInput: document.querySelector("#scanInput"),
  analyzeButton: document.querySelector("#analyzeButton"),
  resetButton: document.querySelector("#resetButton"),
  downloadButton: document.querySelector("#downloadButton"),
  rerunButton: document.querySelector("#rerunButton"),
  excelFileName: document.querySelector("#excelFileName"),
  scanFileName: document.querySelector("#scanFileName"),
  statusPill: document.querySelector("#statusPill"),
  progressLabel: document.querySelector("#progressLabel"),
  progressPercent: document.querySelector("#progressPercent"),
  progressFill: document.querySelector("#progressFill"),
  attendanceRate: document.querySelector("#attendanceRate"),
  registeredCount: document.querySelector("#registeredCount"),
  presentCount: document.querySelector("#presentCount"),
  pendingCount: document.querySelector("#pendingCount"),
  absentCount: document.querySelector("#absentCount"),
  resultBody: document.querySelector("#resultBody"),
  matchSummary: document.querySelector("#matchSummary"),
  ocrText: document.querySelector("#ocrText"),
  ocrCount: document.querySelector("#ocrCount"),
};

// App state ------------------------------------------------------------------
const state = {
  roster: [],
  image: null,
  ocr: null,
  detectedRows: [],
  results: [],
};

const columnHints = {
  name: ["姓名", "名字", "name", "participant", "attendee", "報名人"],
  unit: ["單位", "機關", "公司", "學校", "部門", "系所", "組別", "organization", "company", "department", "unit"],
};

const matchStatus = {
  present: { label: "已簽到", badge: "present" },
  pending: { label: "人工確認", badge: "pending" },
  absent: { label: "未簽到", badge: "absent" },
};

// UI helpers -----------------------------------------------------------------
function setProgress(label, percent) {
  elements.progressLabel.textContent = label;
  elements.progressPercent.textContent = `${Math.round(percent)}%`;

  if (window.gsap) {
    gsap.to(elements.progressFill, {
      width: `${percent}%`,
      duration: 0.45,
      ease: "power3.out",
    });
    return;
  }

  elements.progressFill.style.width = `${percent}%`;
}

function setStatus(text) {
  elements.statusPill.textContent = text;
}

function animateIn(selector) {
  if (!window.gsap) return;

  gsap.fromTo(
    selector,
    { opacity: 0, y: 18 },
    { opacity: 1, y: 0, duration: 0.55, ease: "power3.out", stagger: 0.06 }
  );
}

function updateButtons() {
  elements.analyzeButton.disabled = !(
    elements.excelInput.files.length && elements.scanInput.files.length
  );
  elements.rerunButton.disabled = !state.ocr || !elements.ocrText.value.trim();
  elements.downloadButton.disabled = !state.results.length;
}

function updateOcrText(text) {
  elements.ocrText.value = text;
  elements.ocrCount.textContent = `${text.replace(/\s/g, "").length} 字`;
}

// Normalization --------------------------------------------------------------
function normalizeHeader(value) {
  return String(value ?? "")
    .toLowerCase()
    .replace(/\s+/g, "")
    .replace(/[()（）\-_.]/g, "")
    .trim();
}

function normalizeName(value) {
  return String(value ?? "")
    .toLowerCase()
    .replace(/\s+/g, "")
    .replace(/[·・．.。,:;，、；：'"“”‘’()（）[\]{}<>《》]/g, "")
    .trim();
}

function escapeHtml(value) {
  return String(value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}

function clamp(value, min, max) {
  return Math.max(min, Math.min(max, value));
}

// Excel parsing --------------------------------------------------------------
function guessColumn(rows, key) {
  const headers = Object.keys(rows[0] || {});
  const normalizedHeaders = headers.map((header) => ({
    raw: header,
    normalized: normalizeHeader(header),
  }));

  const found = normalizedHeaders.find(({ normalized }) =>
    columnHints[key].some((hint) => normalized.includes(normalizeHeader(hint)))
  );

  return found?.raw || "";
}

function makeRoster(rows) {
  const headers = Object.keys(rows[0] || {});
  const nameColumn = guessColumn(rows, "name") || headers[0] || "";
  const unitColumn = guessColumn(rows, "unit");

  return rows
    .map((row, index) => ({
      serial: index + 1,
      sourceRow: index + 2,
      unit: String(row[unitColumn] || "").trim(),
      name: String(row[nameColumn] || Object.values(row).find(Boolean) || "").trim(),
    }))
    .filter((person) => person.name);
}

async function readExcel(file) {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: "array" });
  const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(firstSheet, { defval: "" });
  return makeRoster(rows);
}

// Image loading --------------------------------------------------------------
function loadImage(file) {
  return new Promise((resolve, reject) => {
    const image = new Image();
    const url = URL.createObjectURL(file);

    image.onload = () => {
      URL.revokeObjectURL(url);
      const canvas = document.createElement("canvas");
      const context = canvas.getContext("2d", { willReadFrequently: true });
      canvas.width = image.naturalWidth;
      canvas.height = image.naturalHeight;
      context.drawImage(image, 0, 0);
      resolve({
        canvas,
        context,
        imageData: context.getImageData(0, 0, canvas.width, canvas.height),
        width: canvas.width,
        height: canvas.height,
      });
    };

    image.onerror = () => {
      URL.revokeObjectURL(url);
      reject(new Error("無法讀取掃描檔影像"));
    };

    image.src = url;
  });
}

// OCR ------------------------------------------------------------------------
async function runOcr(file) {
  const worker = await Tesseract.createWorker("chi_tra+eng", 1, {
    logger: (event) => {
      if (event.status === "recognizing text") {
        setProgress("使用 Tesseract.js 偵測表格文字", 35 + event.progress * 35);
      }
    },
  });

  try {
    const result = await worker.recognize(file);
    return {
      text: result.data.text || "",
      words: normalizeOcrWords(result.data.words || []),
    };
  } finally {
    await worker.terminate();
  }
}

function normalizeOcrWords(words) {
  return words
    .map((word) => ({
      text: String(word.text || "").trim(),
      confidence: Number(word.confidence ?? 0),
      box: {
        x0: Number(word.bbox?.x0 ?? 0),
        y0: Number(word.bbox?.y0 ?? 0),
        x1: Number(word.bbox?.x1 ?? 0),
        y1: Number(word.bbox?.y1 ?? 0),
      },
    }))
    .filter((word) => word.text && word.box.x1 > word.box.x0 && word.box.y1 > word.box.y0);
}

// Table structure and printed-name detection --------------------------------
function groupWordsIntoRows(words) {
  const sorted = [...words].sort((a, b) => a.box.y0 - b.box.y0 || a.box.x0 - b.box.x0);
  const rows = [];

  for (const word of sorted) {
    const wordCenterY = (word.box.y0 + word.box.y1) / 2;
    const row = rows.find((candidate) => Math.abs(candidate.centerY - wordCenterY) < candidate.height * 0.65);

    if (row) {
      row.words.push(word);
      refreshRowGeometry(row);
    } else {
      const newRow = { words: [word] };
      refreshRowGeometry(newRow);
      rows.push(newRow);
    }
  }

  return rows
    .map((row, index) => ({ ...row, rowIndex: index + 1, text: row.words.map((word) => word.text).join(" ") }))
    .filter((row) => !isHeaderLikeRow(row.text));
}

function refreshRowGeometry(row) {
  row.words.sort((a, b) => a.box.x0 - b.box.x0);
  row.x0 = Math.min(...row.words.map((word) => word.box.x0));
  row.x1 = Math.max(...row.words.map((word) => word.box.x1));
  row.y0 = Math.min(...row.words.map((word) => word.box.y0));
  row.y1 = Math.max(...row.words.map((word) => word.box.y1));
  row.centerY = (row.y0 + row.y1) / 2;
  row.height = Math.max(18, row.y1 - row.y0);
}

function isHeaderLikeRow(text) {
  return /姓名|簽名|簽到|單位|電話|備註|時間|signature|name/i.test(text);
}

function findPrintedNameInRow(row, roster) {
  const rowText = normalizeName(row.text);
  const exact = roster.find((person) => rowText.includes(normalizeName(person.name)));
  if (exact) return exact.name;

  const nameLikeText = extractNameLikeText(row.text);
  return nameLikeText || row.text.trim();
}

function extractNameLikeText(text) {
  const cleaned = text
    .replace(/姓名|簽到|簽名|單位|電話|備註|時間/gi, " ")
    .replace(/\d{1,4}[./-]\d{1,2}[./-]\d{1,2}/g, " ")
    .replace(/\d{1,2}:\d{2}/g, " ");
  const chinese = cleaned.match(/[\u3400-\u9fff]{2,6}/);
  const latin = cleaned.match(/[A-Za-z][A-Za-z\s.'-]{1,38}[A-Za-z]/);
  return (chinese?.[0] || latin?.[0] || "").trim();
}

function applyManualNames(detectedRows, manualText) {
  const manualNames = manualText
    .split(/\n+/)
    .map(extractNameLikeText)
    .filter(Boolean);

  if (manualNames.length !== detectedRows.length) return detectedRows;

  return detectedRows.map((row, index) => ({
    ...row,
    printedName: manualNames[index],
    manualNameApplied: true,
  }));
}

function buildDetectedRows(ocr, roster, image, manualText = "") {
  if (!ocr.words.length) {
    return [];
  }

  const groupedRows = groupWordsIntoRows(ocr.words);
  const rows = groupedRows.map((row) => ({
    ...row,
    printedName: findPrintedNameInRow(row, roster),
    signatureRegion: estimateSignatureRegion(row, image),
  }));

  const correctedRows = manualText ? applyManualNames(rows, manualText) : rows;
  return correctedRows.filter((row) => row.printedName);
}

function findDetectedRowForPerson(person, detectedRows) {
  const rosterName = normalizeName(person.name);
  return detectedRows.find((row) => {
    const printedName = normalizeName(row.printedName);
    const rowText = normalizeName(row.text);
    return printedName === rosterName || rowText.includes(rosterName);
  });
}

function estimateSignatureRegion(row, image) {
  // Most sign-in sheets place the handwritten signature column to the right of
  // the printed name. We inspect that right-side region for non-printed ink.
  const rowPadding = Math.max(12, row.height * 0.9);
  const nameRight = Math.max(...row.words.map((word) => word.box.x1));
  const x0 = clamp(nameRight + 12, image.width * 0.32, image.width - 40);
  const x1 = clamp(image.width - 28, x0 + 28, image.width);
  const y0 = clamp(row.y0 - rowPadding, 0, image.height);
  const y1 = clamp(row.y1 + rowPadding, y0 + 12, image.height);

  return { x0, y0, x1, y1 };
}

// Signature ink detection ----------------------------------------------------
function analyzeSignatureInk(image, region) {
  const bounds = {
    x0: Math.floor(region.x0),
    y0: Math.floor(region.y0),
    x1: Math.ceil(region.x1),
    y1: Math.ceil(region.y1),
  };
  const width = Math.max(1, bounds.x1 - bounds.x0);
  const height = Math.max(1, bounds.y1 - bounds.y0);
  const visited = new Uint8Array(width * height);
  const data = image.imageData.data;
  const darkMap = new Uint8Array(width * height);

  for (let y = 0; y < height; y += 1) {
    for (let x = 0; x < width; x += 1) {
      const pixelIndex = ((bounds.y0 + y) * image.width + bounds.x0 + x) * 4;
      const red = data[pixelIndex];
      const green = data[pixelIndex + 1];
      const blue = data[pixelIndex + 2];
      const alpha = data[pixelIndex + 3];
      const brightness = (red + green + blue) / 3;
      const contrast = Math.max(red, green, blue) - Math.min(red, green, blue);

      // Ignore blank paper and very light scan noise; keep dark strokes,
      // including blue/black pen marks.
      if (alpha > 16 && brightness < 178 && contrast < 170) {
        darkMap[y * width + x] = 1;
      }
    }
  }

  const components = [];
  for (let y = 0; y < height; y += 1) {
    for (let x = 0; x < width; x += 1) {
      const index = y * width + x;
      if (!darkMap[index] || visited[index]) continue;
      components.push(traceComponent(x, y, width, height, darkMap, visited));
    }
  }

  // Table borders are long straight components. Handwritten signatures tend to
  // produce several compact or curvy components, so those are scored higher.
  const inkComponents = components.filter((component) => {
    const longHorizontal = component.width > width * 0.52 && component.height <= 5;
    const longVertical = component.height > height * 0.65 && component.width <= 5;
    const dotLike = component.area < 14 || (component.width <= 5 && component.height <= 5);
    const shortAccidentalLine =
      Math.max(component.width, component.height) < 18 &&
      Math.min(component.width, component.height) <= 3;
    return !longHorizontal && !longVertical && !dotLike && !shortAccidentalLine;
  });

  const inkPixels = inkComponents.reduce((sum, component) => sum + component.area, 0);
  const density = inkPixels / (width * height);
  const meaningfulComponents = inkComponents.filter((component) => component.area >= 18).length;
  const largestComponent = inkComponents.reduce((largest, component) => {
    return component.area > largest.area ? component : largest;
  }, { area: 0, width: 0, height: 0 });
  const largestSpan = Math.max(largestComponent.width, largestComponent.height);

  return {
    density,
    inkPixels,
    components: meaningfulComponents,
    largestSpan,
    confidence: Math.min(1, density * 42 + meaningfulComponents * 0.09),
  };
}

function traceComponent(startX, startY, width, height, darkMap, visited) {
  const queue = [{ x: startX, y: startY }];
  let area = 0;
  let x0 = startX;
  let x1 = startX;
  let y0 = startY;
  let y1 = startY;
  visited[startY * width + startX] = 1;

  while (queue.length) {
    const point = queue.pop();
    area += 1;
    x0 = Math.min(x0, point.x);
    x1 = Math.max(x1, point.x);
    y0 = Math.min(y0, point.y);
    y1 = Math.max(y1, point.y);

    for (let dy = -1; dy <= 1; dy += 1) {
      for (let dx = -1; dx <= 1; dx += 1) {
        if (!dx && !dy) continue;
        const nextX = point.x + dx;
        const nextY = point.y + dy;
        if (nextX < 0 || nextY < 0 || nextX >= width || nextY >= height) continue;
        const index = nextY * width + nextX;
        if (!darkMap[index] || visited[index]) continue;
        visited[index] = 1;
        queue.push({ x: nextX, y: nextY });
      }
    }
  }

  return {
    area,
    width: x1 - x0 + 1,
    height: y1 - y0 + 1,
  };
}

function classifySignature(row, image) {
  if (!row.signatureRegion || row.signatureRegion.x1 <= row.signatureRegion.x0) {
    return {
      status: "pending",
      ink: null,
      rule: "無法定位簽名欄",
    };
  }

  const ink = analyzeSignatureInk(image, row.signatureRegion);

  const hasSignatureLikeStroke =
    ink.inkPixels >= 55 &&
    ink.largestSpan >= 24 &&
    (ink.components >= 2 || ink.density >= 0.012);

  if (ink.confidence >= 0.58 && hasSignatureLikeStroke) {
    return {
      status: "present",
      ink,
      rule: "簽名欄偵測到手寫筆跡",
    };
  }

  if (ink.confidence >= 0.28 || ink.inkPixels >= 24 || ink.largestSpan >= 18) {
    return {
      status: "pending",
      ink,
      rule: "簽名欄筆跡訊號不明確，需排除短線或零星墨點",
    };
  }

  return {
    status: "absent",
    ink,
    rule: "簽名欄未偵測到筆跡",
  };
}

function compareBySignaturePresence(roster, ocr, image, manualText = "") {
  const rows = buildDetectedRows(ocr, roster, image, manualText);
  state.detectedRows = rows;

  return roster.map((person) => {
    const row = findDetectedRowForPerson(person, rows);
    const missingReason = rows.length
      ? "未能在簽到單 OCR 表格列中定位此姓名"
      : "OCR 未取得可用表格列，保留報名表名冊待人工確認";

    if (!row) {
      return {
        serial: person.serial,
        unit: person.unit,
        name: person.name,
        rowIndex: "",
        status: "pending",
        ink: null,
        region: null,
        rule: missingReason,
      };
    }

    const decision = classifySignature(row, image);
    return {
      serial: person.serial,
      unit: person.unit,
      name: person.name,
      rowIndex: row.rowIndex,
      status: decision.status,
      ink: decision.ink,
      region: row.signatureRegion,
      rule: row.manualNameApplied ? `${decision.rule}；姓名由人工修正文字套用` : decision.rule,
    };
  });
}

// Rendering ------------------------------------------------------------------
function renderResults(results) {
  const total = results.length;
  const present = results.filter((person) => person.status === "present").length;
  const pending = results.filter((person) => person.status === "pending").length;
  const absent = results.filter((person) => person.status === "absent").length;
  const rate = total ? Math.round((present / total) * 1000) / 10 : 0;

  elements.attendanceRate.textContent = total ? `${rate}%` : "--";
  elements.registeredCount.textContent = total;
  elements.presentCount.textContent = present;
  elements.pendingCount.textContent = pending;
  elements.absentCount.textContent = absent;
  elements.matchSummary.textContent = total
    ? `${present} 已簽到 / ${pending} 人工確認 / ${absent} 未簽到`
    : "尚無結果";

  elements.resultBody.innerHTML = results.length
    ? results.map(renderResultRow).join("")
    : '<tr><td colspan="7" class="empty-cell">上傳資料後開始統計</td></tr>';

  animateIn(".metric-card, #resultBody tr");
}

function renderResultRow(person) {
  const status = matchStatus[person.status];
  const inkText = person.ink
    ? `${Math.round(person.ink.confidence * 100)}% / ${person.ink.inkPixels} px`
    : "-";
  const regionText = person.region
    ? `第 ${person.rowIndex} 列，x ${Math.round(person.region.x0)}-${Math.round(person.region.x1)}`
    : `第 ${person.rowIndex || "-"} 列`;

  return `
    <tr>
      <td>${escapeHtml(person.serial || "-")}</td>
      <td class="muted">${escapeHtml(person.unit || "-")}</td>
      <td>${escapeHtml(person.name || "-")}</td>
      <td><span class="badge ${status.badge}">${status.label}</span></td>
      <td>${escapeHtml(inkText)}</td>
      <td class="muted">${escapeHtml(regionText)}</td>
      <td>${escapeHtml(person.rule)}</td>
    </tr>
  `;
}

// Main workflows -------------------------------------------------------------
async function analyze() {
  const excelFile = elements.excelInput.files[0];
  const scanFile = elements.scanInput.files[0];
  if (!excelFile || !scanFile) return;

  elements.analyzeButton.disabled = true;
  setStatus("分析中");
  setProgress("讀取報名表", 10);

  try {
    state.roster = await readExcel(excelFile);
    if (!state.roster.length) {
      throw new Error("報名表沒有可辨識的姓名資料列");
    }

    setProgress("讀取掃描影像", 24);
    state.image = await loadImage(scanFile);

    setProgress("啟動 OCR", 32);
    state.ocr = await runOcr(scanFile);
    updateOcrText(state.ocr.text);

    setProgress("偵測表格列與簽名欄筆跡", 82);
    state.results = compareBySignaturePresence(state.roster, state.ocr, state.image, state.ocr.text);
    renderResults(state.results);

    setProgress("完成", 100);
    setStatus("統計完成");
  } catch (error) {
    console.error(error);
    setStatus("處理失敗");
    setProgress(error.message || "處理失敗", 0);
  } finally {
    updateButtons();
  }
}

function rerunCompare() {
  if (!state.ocr || !state.image) return;

  state.results = compareBySignaturePresence(
    state.roster,
    state.ocr,
    state.image,
    elements.ocrText.value
  );
  renderResults(state.results);
  setStatus("已重新比對");
  setProgress("完成", 100);
  updateButtons();
}

function downloadCsv() {
  const rows = [
    ["序號", "單位", "姓名", "出席狀態", "筆跡信心", "筆跡像素", "表格列", "判定依據"],
    ...state.results.map((person) => [
      person.serial,
      person.unit,
      person.name,
      matchStatus[person.status].label,
      person.ink ? `${Math.round(person.ink.confidence * 100)}%` : "",
      person.ink?.inkPixels ?? "",
      person.rowIndex || "",
      person.rule,
    ]),
  ];

  const csv = rows
    .map((row) => row.map((cell) => `"${String(cell ?? "").replace(/"/g, '""')}"`).join(","))
    .join("\n");
  const blob = new Blob([`\uFEFF${csv}`], { type: "text/csv;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");

  link.href = url;
  link.download = "attendance-signature-result.csv";
  link.click();
  URL.revokeObjectURL(url);
}

function resetAll() {
  elements.excelInput.value = "";
  elements.scanInput.value = "";
  elements.excelFileName.textContent = "Excel / CSV";
  elements.scanFileName.textContent = "JPG / PNG / WEBP";
  state.roster = [];
  state.image = null;
  state.ocr = null;
  state.detectedRows = [];
  state.results = [];
  updateOcrText("");
  renderResults([]);
  setStatus("待上傳資料");
  setProgress("等待資料", 0);
  updateButtons();
}

// Event binding --------------------------------------------------------------
elements.excelInput.addEventListener("change", () => {
  elements.excelFileName.textContent = elements.excelInput.files[0]?.name || "Excel / CSV";
  updateButtons();
});

elements.scanInput.addEventListener("change", () => {
  elements.scanFileName.textContent = elements.scanInput.files[0]?.name || "JPG / PNG / WEBP";
  updateButtons();
});

elements.ocrText.addEventListener("input", () => {
  elements.ocrCount.textContent = `${elements.ocrText.value.replace(/\s/g, "").length} 字`;
  updateButtons();
});

elements.analyzeButton.addEventListener("click", analyze);
elements.resetButton.addEventListener("click", resetAll);
elements.rerunButton.addEventListener("click", rerunCompare);
elements.downloadButton.addEventListener("click", downloadCsv);

animateIn(".topbar, .upload-panel, .action-row, .progress-area, .metric-card, .table-panel, .ocr-panel");
