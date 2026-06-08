const state = {
  view: "summary",
  table: "rating",
  scene: "1",
  data: emptyData(),
  selection: null,
  aggregateTables: {},
  headerDrag: null,
  visual: {
    chart: "bar",
    scene: "1",
    type: "rating",
    min: 0,
    max: 7,
    step: 1,
    selected: {},
    openGroups: {},
  },
};

const NOT_APPLICABLE = "__NA__";

const AGGREGATE_ROWS = [
  "Overall, I am satisfied with this animation.",
  "Animation is smooth and delicate.",
  "Animation has appropriate speed.",
  "Animation moves intuitively.",
  "Animation is concise with suitable complexity.",
  "Animation is visually appealing.",
  "Animation is interesting.",
  "Animation is innovative.",
  "3D Transform+",
  "Wallpaper Blur+",
  "Wallpaper Blur-",
  "Wallpaper Scaling+",
  "Wallpaper Scaling-",
  "Icon Blur+",
  "Icon Opacity-",
  "Icon Scaling+",
  "Icon Scaling-",
  "Dock Blur-",
  "Folder&Widget Background Blur-",
  "Entry Transition-",
  "Exit Transition-",
  "Blend Blur-",
];

const RATING_AGGREGATE_ROWS = [
  { metric: "满意度", label: "Overall, I am satisfied with this animation." },
  { metric: "Q1", label: "Animation is smooth and delicate." },
  { metric: "Q2", label: "Animation has appropriate speed." },
  { metric: "Q3", label: "Animation moves intuitively." },
  { metric: "Q4", label: "Animation is concise with suitable complexity." },
  { metric: "Q5", label: "Animation is visually appealing." },
  { metric: "Q6", label: "Animation is interesting." },
  { metric: "Q7", label: "Animation is innovative." },
];

const labels = {
  india: "印度",
  kenya: "肯尼亚",
  summary: "整体",
  rating: "评价分数",
  perception: "感知结果分数",
  choice: "选择结果",
};

const els = {
  indiaOriginal: document.getElementById("indiaOriginal"),
  kenyaOriginal: document.getElementById("kenyaOriginal"),
  buildBtn: document.getElementById("buildBtn"),
  exportBtn: document.getElementById("exportBtn"),
  clearBtn: document.getElementById("clearBtn"),
  status: document.getElementById("status"),
  tableHost: document.getElementById("tableHost"),
  sceneCount: document.getElementById("sceneCount"),
  userCount: document.getElementById("userCount"),
  missingCount: document.getElementById("missingCount"),
  invalidCount: document.getElementById("invalidCount"),
  sceneTabs: document.getElementById("sceneTabs"),
  resultTabs: document.querySelector(".result-tabs"),
  exportDialog: document.getElementById("exportDialog"),
  exportForm: document.getElementById("exportForm"),
  exportCloseBtn: document.getElementById("exportCloseBtn"),
  exportCancelBtn: document.getElementById("exportCancelBtn"),
};

document.querySelectorAll(".tab").forEach((btn) => {
  btn.addEventListener("click", () => {
    state.view = btn.dataset.view;
    activate(".tab", btn);
    render();
  });
});

document.querySelectorAll(".subtab").forEach((btn) => {
  btn.addEventListener("click", () => {
    state.table = btn.dataset.table;
    activate(".subtab", btn);
    render();
  });
});

[els.indiaOriginal, els.kenyaOriginal].forEach((input) => {
  input.addEventListener("change", () => updateUploadState(input));
  updateUploadState(input);
});

els.buildBtn.addEventListener("click", async () => {
  if (!window.XLSX) {
    els.status.textContent = "Excel 解析库未加载，请联网刷新页面后重试。";
    return;
  }

  try {
    setBusy(true);
    els.status.textContent = "正在读取 Excel 文件...";
    state.data = emptyData();
    state.aggregateTables = {};

    const originalFiles = [
      { country: "india", file: els.indiaOriginal.files[0] },
      { country: "kenya", file: els.kenyaOriginal.files[0] },
    ].filter((item) => item.file);

    for (const item of originalFiles) {
      const workbook = await readWorkbook(item.file);
      buildFromOriginal(state.data.countries[item.country], item.country, workbook.firstSheet);
    }

    state.data.summary = combineCountries([state.data.countries.india, state.data.countries.kenya]);
    els.status.textContent = statusText();
    render();
  } catch (error) {
    console.error(error);
    els.status.textContent = `读取失败：${error.message || error}`;
  } finally {
    setBusy(false);
  }
});

els.clearBtn.addEventListener("click", () => {
  els.indiaOriginal.value = "";
  els.kenyaOriginal.value = "";
  updateUploadState(els.indiaOriginal);
  updateUploadState(els.kenyaOriginal);
  state.data = emptyData();
  state.aggregateTables = {};
  els.status.textContent = "等待上传数据";
  render();
});

els.exportBtn.addEventListener("click", () => {
  openExportDialog();
});

els.exportCloseBtn.addEventListener("click", closeExportDialog);
els.exportCancelBtn.addEventListener("click", closeExportDialog);
els.exportDialog.addEventListener("click", (event) => {
  if (event.target === els.exportDialog) closeExportDialog();
});
els.exportForm.addEventListener("change", syncExportDialogMode);
els.exportForm.addEventListener("submit", (event) => {
  event.preventDefault();
  exportGeneratedWorkbook();
});

els.tableHost.addEventListener("change", (event) => {
  if (!event.target.closest(".visual-module")) return;
  updateVisualFromControl(event.target);
});

els.tableHost.addEventListener(
  "blur",
  (event) => {
    const cell = event.target.closest("td[data-row]");
    if (!cell) return;
    commitCellEdit(cell);
    render();
  },
  true
);

els.tableHost.addEventListener("input", (event) => {
  const cell = event.target.closest("td[data-row]");
  if (!cell) return;
  commitCellEdit(cell);
});

els.tableHost.addEventListener("paste", (event) => {
  const cell = event.target.closest("td[data-row]");
  if (!cell) return;
  const text = event.clipboardData?.getData("text/plain") || "";
  if (!text) return;
  event.preventDefault();
  pasteCells(cell, text);
});

els.tableHost.addEventListener("copy", (event) => {
  const text = selectedCellsText();
  if (!text) return;
  event.clipboardData.setData("text/plain", text);
  event.preventDefault();
});

els.tableHost.addEventListener("keydown", (event) => {
  const cell = event.target.closest("td[data-row]");
  if (!cell || event.key !== "Enter") return;
  event.preventDefault();
  commitCellEdit(cell);
  cell.blur();
});

els.tableHost.addEventListener("dragstart", (event) => {
  const header = event.target.closest("th[data-header-row][data-col]");
  if (!header) return;
  state.headerDrag = {
    row: Number(header.dataset.headerRow),
    col: Number(header.dataset.col),
    span: Number(header.dataset.span || 1),
  };
  header.classList.add("dragging-header");
  event.dataTransfer.effectAllowed = "move";
});

els.tableHost.addEventListener("dragover", (event) => {
  if (!state.headerDrag) return;
  const header = event.target.closest("th[data-header-row][data-col]");
  if (!header) return;
  event.preventDefault();
  event.dataTransfer.dropEffect = "move";
});

els.tableHost.addEventListener("drop", (event) => {
  if (!state.headerDrag) return;
  const header = event.target.closest("th[data-header-row][data-col]");
  if (!header) return;
  event.preventDefault();
  reorderHeaders(state.headerDrag, {
    row: Number(header.dataset.headerRow),
    col: Number(header.dataset.col),
    span: Number(header.dataset.span || 1),
  });
  state.headerDrag = null;
});

els.tableHost.addEventListener("dragend", () => {
  state.headerDrag = null;
  els.tableHost.querySelectorAll(".dragging-header").forEach((header) => header.classList.remove("dragging-header"));
});

els.tableHost.addEventListener("mousedown", (event) => {
  const cell = event.target.closest("td[data-row]");
  if (!cell || event.button !== 0) return;
  state.selection = {
    active: true,
    startRow: Number(cell.dataset.row),
    startCol: Number(cell.dataset.col),
    endRow: Number(cell.dataset.row),
    endCol: Number(cell.dataset.col),
  };
  applySelectionClasses();
  if (event.detail < 2) event.preventDefault();
});

els.tableHost.addEventListener("mouseover", (event) => {
  if (!state.selection?.active) return;
  const cell = event.target.closest("td[data-row]");
  if (!cell) return;
  state.selection.endRow = Number(cell.dataset.row);
  state.selection.endCol = Number(cell.dataset.col);
  applySelectionClasses();
});

document.addEventListener("mouseup", () => {
  if (state.selection) state.selection.active = false;
});

document.addEventListener("keydown", (event) => {
  if (!state.selection || !["Delete", "Backspace"].includes(event.key)) return;
  const activeCell = document.activeElement?.closest?.("td[data-row]");
  const range = normalizedSelection();
  const isSingleCell =
    range &&
    range.minRow === range.maxRow &&
    range.minCol === range.maxCol;
  if (activeCell && isSingleCell) return;
  clearSelectedCells();
  event.preventDefault();
});

document.addEventListener("copy", (event) => {
  const text = selectedCellsText();
  if (!text) return;
  event.clipboardData.setData("text/plain", text);
  event.preventDefault();
});

function emptyData() {
  return {
    countries: {
      india: emptyCountry("india"),
      kenya: emptyCountry("kenya"),
    },
    summary: emptyCountry("summary"),
  };
}

function emptyCountry(key) {
  return {
    key,
    scenes: new Set(),
    originalScenes: [],
    rating: emptyResultTable(),
    perception: emptyResultTable(),
    choice: emptyResultTable(),
  };
}

function emptyResultTable() {
  return {
    header1: ["国家", "场景"],
    header2: ["", ""],
    rows: [],
    byScene: {},
  };
}

async function readWorkbook(file) {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: "array", cellDates: false });
  const sheets = {};
  workbook.SheetNames.forEach((name) => {
    sheets[name] = XLSX.utils.sheet_to_json(workbook.Sheets[name], {
      header: 1,
      defval: "",
      raw: false,
    });
  });
  return {
    name: file.name,
    sheets,
    firstSheet: sheets[workbook.SheetNames[0]] || [],
  };
}

function buildFromOriginal(countryData, country, matrix) {
  const users = findUsers(matrix);
  const starts = detectOriginalScenes(matrix);
  countryData.originalScenes = starts;

  starts.forEach((start, index) => {
    const endRow = index + 1 < starts.length ? starts[index + 1].row - 2 : matrix.length - 1;
    const block = matrix.slice(start.row - 1, endRow + 1);
    countryData.scenes.add(`${country}-${start.scene}`);
    appendRatingFromBlock(countryData.rating, labels[country], start.scene, block, users);
    appendChoiceFromBlock(countryData.choice, labels[country], start.scene, block, users);
    appendPerceptionFromBlock(countryData.perception, labels[country], start.scene, block, users);
  });
}

function appendRatingFromBlock_oldMacroOffset(target, countryName, scene, block, allUsers) {
  const ratingRow = block.findIndex((row) => row.some((cell) => /rating:/i.test(String(cell))));
  if (ratingRow < 0) return;

  const users = usersInBlock(block, allUsers);
  const questionRows = [];
  const stop = findSectionRow(block, ratingRow + 1, /preference/i);
  for (let r = ratingRow + 1; r < (stop >= 0 ? stop : block.length); r += 1) {
    const text = block[r].join(" ");
    if (/switch\s*on/i.test(text)) continue;
    if (block[r].some((cell) => isScore(cell))) questionRows.push(r);
  }

  const headers = ["国家", "场景", "User"];
  const subheaders = ["", "", ""];
  const rows = users.map((user) => [countryName, `场景${scene}`, user.name]);
  const variantPlan = variantsForUsers(block[ratingRow], users, block);

  variantPlan.forEach((variant) => {
    ["满意度", "Q1", "Q2", "Q3", "Q4", "Q5", "Q6", "Q7"].forEach((metric, metricIndex) => {
      headers.push(variant.name);
      subheaders.push(metric);
      rows.forEach((row, userIndex) => {
        const questionRow = questionRows[metricIndex];
        const sourceUser = variant.users[userIndex];
        row.push(questionRow === undefined ? "" : scoreText(block[questionRow][sourceUser.col]));
      });
    });
  });

  mergeGeneratedTable(target, scene, headers, subheaders, rows);
}

function appendChoiceFromBlock_oldMacroOffset(target, countryName, scene, block, allUsers) {
  const choiceInfo = findChoiceRows(block);
  if (!choiceInfo) return;

  const users = usersInBlock(block, allUsers);
  const headers = ["国家", "场景", "User"];
  const subheaders = ["", "", ""];
  const rows = users.map((user) => [countryName, `场景${scene}`, user.name]);
  const ratingRow = block.findIndex((row) => row.some((cell) => /rating:/i.test(String(cell))));
  const scene5Handled = appendScene5ChoiceResult(target, countryName, scene, block, users, choiceInfo, ratingRow);
  if (scene5Handled) return;

  const plan = choicePlanFromMacroTemplate(scene, block, users, ratingRow, choiceInfo);

  plan.forEach((variant) => {
    headers.push(variant.name);
    subheaders.push("选择");
    rows.forEach((row, userIndex) => {
      const sourceUser = variant.users[userIndex];
      const choiceCell = readChoiceValue(block, choiceInfo, sourceUser.col, users[userIndex], users[userIndex + 1], block);
      row.push(choiceToScore(choiceCell));
    });
  });

  mergeGeneratedTable(target, scene, headers, subheaders, rows);
}

function appendScene5ChoiceResult(target, countryName, scene, block, users, choiceInfo, ratingRow) {
  if (Number(scene) !== 5 || ratingRow < 0 || !users.length) return false;
  const variants = variantsInFirstUserBlock(block, users, ratingRow);
  const baseline = variants.find((variant) => isABaseline(variant.name)) || variants.find((variant) => isBaselineName(variant.name));
  const choice = variants.find((variant) => /^a\s*1$/i.test(variant.name)) || variants.find((variant) => !isBaselineName(variant.name));
  if (!baseline || !choice) return false;

  const title = comparisonName(displayVariant(choice.name), displayVariant(baseline.name));
  const headers = ["国家", "场景", "User", title];
  const subheaders = ["", "", "", "选择"];
  const rows = users.map((user, userIndex) => {
    const nextUser = users[userIndex + 1];
    const col = user.col + choice.offset;
    const rawChoice = readScene5ChoiceValue(block, choiceInfo, col, user, nextUser);
    return [countryName, `场景${scene}`, user.name, choiceToScore(rawChoice)];
  });

  mergeGeneratedTable(target, scene, headers, subheaders, rows);
  return true;
}

function appendPerceptionFromBlock_oldMacroOffset(target, countryName, scene, block, allUsers) {
  const start = findSectionRow(block, 0, /change perception/i);
  if (start < 0) return;

  const users = usersInBlock(block, allUsers);
  const featureMap = new Map();
  const valuesByUser = users.map(() => new Map());

  users.forEach((user, userIndex) => {
    const nextCol = users[userIndex + 1]?.col ?? maxWidth(block);
    for (let c = user.col; c < nextCol; c += 1) {
      for (let r = start; r < block.length; r += 1) {
        const cell = String(block[r][c] || "").trim();
        if (!cell || !isFeatureLabel(cell)) continue;
        const score = perceptionScoreFromThreeRows(block, r, c);
        featureMap.set(cell, true);
        if (score !== "") {
          const existing = valuesByUser[userIndex].get(cell);
          valuesByUser[userIndex].set(cell, existing === undefined ? score : Math.max(existing, score));
        }
      }
    }
  });

  const features = [...featureMap.keys()];
  if (!features.length) return;

  const headers = ["国家", "场景", "User", ...features];
  const subheaders = ["", "", "", ...features.map(() => "分数")];
  const rows = users.map((user, userIndex) => [
    countryName,
    `场景${scene}`,
    user.name,
    ...features.map((feature) => {
      const value = valuesByUser[userIndex].get(feature);
      return value === undefined ? "" : String(value);
    }),
  ]);

  mergeGeneratedTable(target, scene, headers, subheaders, rows);
}

function mergeGeneratedTable(target, scene, header1, header2, rows) {
  if (!rows.length) return;
  const sceneKey = String(scene);
  const sceneTable = target.byScene[sceneKey] || {
    header1,
    header2,
    rows: [],
    byScene: {},
  };

  if (header1.length > sceneTable.header1.length) {
    sceneTable.header1 = header1;
    sceneTable.header2 = header2;
  }

  rows.forEach((row) => {
    while (row.length < sceneTable.header1.length) row.push("");
    sceneTable.rows.push(row);
    target.rows.push(row);
  });

  refreshMeans(sceneTable);
  target.byScene[sceneKey] = sceneTable;

  if (!target.header1.length || header1.length > target.header1.length) {
    target.header1 = header1;
    target.header2 = header2;
  }
  refreshMeans(target);
}

function refreshMeans(table) {
  const meanCols = [];
  table.header2.forEach((cell, index) => {
    const text = String(cell || "").trim();
    if (["满意度", "Q1", "Q2", "Q3", "Q4", "Q5", "Q6", "Q7", "选择"].includes(text)) {
      meanCols.push(index);
    }
    if (text && !["理由", "原始选择"].includes(text) && /分数|blur|scaling|opacity|transform|transition|选择/i.test(text)) {
      meanCols.push(index);
    }
  });

  const uniqueCols = [...new Set(meanCols)];
  table.meanRow = table.header1.map((_, index) => {
    if (index === 0) return "均值";
    if (!uniqueCols.includes(index)) return "";
    const nums = table.rows
      .map((row) => String(row[index] ?? "").trim())
      .filter((text) => text && text !== "!" && text !== NOT_APPLICABLE)
      .map((text) => Number(text))
      .filter((num) => Number.isFinite(num));
    return nums.length ? (nums.reduce((sum, num) => sum + num, 0) / nums.length).toFixed(2) : "";
  });
}

function choiceToScore(rawValue) {
  const raw = String(rawValue || "").trim();
  if (!raw || /^choice$/i.test(raw)) return "";
  const simple = raw.toLowerCase().replace(/[^a-z0-9]/g, "");

  if (simple.includes("baseline")) return "0";
  if (isBaselineTypo(simple)) return "0";
  if (/^[ab]\d+$/.test(simple)) return "1";
  if (/^[ab]\d+/.test(simple)) return "1";
  if (/\b[AB]\s*\d\b/i.test(raw)) return "1";
  return "";
}

function isBaselineTypo(simple) {
  const candidates = ["baseline", "baselone", "baselne", "baselien", "baselinse", "baselinee", "baeline", "basse", "basline", "baselin"];
  return candidates.some((word) => simple.includes(word)) || levenshteinWindow(simple, "baseline") <= 2;
}

function levenshteinWindow(text, target) {
  if (!text) return 99;
  let best = 99;
  for (let i = 0; i < text.length; i += 1) {
    for (let len = Math.max(4, target.length - 2); len <= target.length + 3; len += 1) {
      const part = text.slice(i, i + len);
      if (part.length >= 4) best = Math.min(best, levenshtein(part, target));
    }
  }
  return best;
}

function levenshtein(a, b) {
  const dp = Array.from({ length: a.length + 1 }, () => Array(b.length + 1).fill(0));
  for (let i = 0; i <= a.length; i += 1) dp[i][0] = i;
  for (let j = 0; j <= b.length; j += 1) dp[0][j] = j;
  for (let i = 1; i <= a.length; i += 1) {
    for (let j = 1; j <= b.length; j += 1) {
      dp[i][j] = Math.min(
        dp[i - 1][j] + 1,
        dp[i][j - 1] + 1,
        dp[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1)
      );
    }
  }
  return dp[a.length][b.length];
}

function detectOriginalScenes(matrix) {
  const scenes = [];
  matrix.forEach((row, index) => {
    const match = row.join(" ").match(/Scenario\s*(\d+)/i);
    if (match) scenes.push({ scene: Number(match[1]), row: index + 1 });
  });
  return scenes;
}

function findUsers(matrix) {
  const users = [];
  matrix.slice(0, 4).forEach((row) => {
    row.forEach((cell, col) => {
      const text = String(cell || "").trim();
      if (/^user\s*\d+/i.test(text) && !users.some((user) => user.col === col)) {
        users.push({ name: normalizeUser(text), rawName: text, col });
      }
    });
  });
  return users.sort((a, b) => a.col - b.col);
}

function usersInBlock(block, allUsers) {
  if (allUsers.length) return allUsers;
  return findUsers(block);
}

function variantsForUsers(headerRow = [], users, block) {
  if (!users.length) return [];
  const firstUser = users[0];
  const firstNextCol = users[1]?.col ?? maxWidth(block);
  const firstVariants = [];
  for (let c = firstUser.col; c < firstNextCol; c += 1) {
    const name = cleanVariant(headerRow[c]);
    if (name) firstVariants.push({ name, offset: c - firstUser.col });
  }

  return firstVariants.map((variant) => ({
    name: variant.name,
    users: users.map((user) => ({ ...user, col: user.col + variant.offset })),
  }));
}

function choiceComparisonsForUsers(headerRow = [], users, block) {
  if (!users.length) return [];
  const firstUser = users[0];
  const firstNextCol = users[1]?.col ?? maxWidth(block);
  const variants = [];

  for (let c = firstUser.col; c < firstNextCol; c += 1) {
    const name = cleanVariant(headerRow[c]);
    if (name) variants.push({ name, offset: c - firstUser.col });
  }

  const aBaseline = variants.find((variant) => isABaseline(variant.name));
  const bBaseline = variants.find((variant) => isBBaseline(variant.name));
  const plan = [];

  if (aBaseline && bBaseline) {
    plan.push({
      name: `${displayVariant(bBaseline.name)}/${displayVariant(aBaseline.name)}`,
      offset: bBaseline.offset,
    });
  }

  variants.forEach((variant) => {
    if (isBaselineName(variant.name)) return;
    const baseline = /^a/i.test(variant.name) ? aBaseline : /^b/i.test(variant.name) ? bBaseline : null;
    if (!baseline) return;
    plan.push({
      name: `${displayVariant(variant.name)}/${displayVariant(baseline.name)}`,
      offset: variant.offset,
    });
  });

  return plan.map((item) => ({
    name: item.name,
    users: users.map((user) => ({ ...user, col: user.col + item.offset })),
  }));
}

function choiceComparisonsFromChoiceRow(block, choiceInfo, users, ratingRow = -1) {
  if (!users.length) return [];
  const firstUser = users[0];
  const firstNextCol = users[1]?.col ?? maxWidth(block);
  const variants = [];

  for (let c = firstUser.col; c < firstNextCol; c += 1) {
    const headerValue = cleanVariant(block[ratingRow]?.[c]);
    if (isChoiceVariantName(headerValue)) {
      variants.push({ name: headerValue, ratingOffset: c - firstUser.col });
    }
  }

  if (!variants.length) {
    for (let c = firstUser.col; c < firstNextCol; c += 1) {
      const value = String(block[choiceInfo.choiceRow][c] || "").trim();
      if (!value) continue;
      if (/^reason$/i.test(value)) continue;
      if (/^choice$/i.test(value) && !hasChoiceAnswersAtOffset(block, choiceInfo.choiceRow, users, c - firstUser.col)) continue;
      variants.push({ name: findChoiceVariant(block, choiceInfo.choiceRow, c, ratingRow), ratingOffset: c - firstUser.col });
    }
  }

  const aBaseline = variants.find((variant) => isABaseline(variant.name));
  const bBaseline = variants.find((variant) => isBBaseline(variant.name));
  const plan = [];
  let explicitOffset = 0;

  if (aBaseline && bBaseline) {
    plan.push({
      name: "A baseline/B baseline",
      valueOffset: choiceInfo.mode === "explicit" ? explicitOffset : aBaseline.ratingOffset,
    });
    explicitOffset += 1;
  }

  variants.forEach((variant) => {
    if (isBaselineName(variant.name)) return;
    const baseline = /^b/i.test(variant.name) ? bBaseline : aBaseline;
    if (!baseline) return;
    plan.push({
      name: comparisonName(displayVariant(variant.name), displayVariant(baseline.name)),
      valueOffset: choiceInfo.mode === "explicit" ? explicitOffset : variant.ratingOffset,
    });
    explicitOffset += 1;
  });

  return plan.map((item) => ({
    name: item.name,
    users: users.map((user) => ({ ...user, col: user.col + item.valueOffset })),
  }));
}

function choicePlanFromMacroTemplate(scene, block, users, ratingRow, choiceInfo) {
  const variants = variantsInFirstUserBlock(block, users, ratingRow);
  const aBaseline = variants.find((variant) => isABaseline(variant.name));
  const bBaseline = variants.find((variant) => isBBaseline(variant.name));
  const plan = [];

  variants.forEach((variant) => {
    if (isBaselineName(variant.name)) return;
    const baseline = /^b/i.test(variant.name) ? bBaseline : aBaseline;
    if (!baseline) return;
    plan.push({
      name: comparisonName(displayVariant(variant.name), displayVariant(baseline.name)),
      valueOffset: variant.offset,
    });
  });

  return plan.map((item) => ({
    name: item.name,
    users: users.map((user) => ({ ...user, col: user.col + item.valueOffset })),
  }));
}

function variantsInFirstUserBlock(block, users, ratingRow) {
  if (ratingRow < 0 || !users.length) return [];
  const firstUser = users[0];
  const firstNextCol = users[1]?.col ?? maxWidth(block);
  const variants = [];
  for (let c = firstUser.col; c < firstNextCol; c += 1) {
    const name = cleanVariant(block[ratingRow]?.[c]);
    if (isChoiceVariantName(name)) variants.push({ name, offset: c - firstUser.col });
  }
  return variants;
}

function readScene5ChoiceValue(block, choiceInfo, col, user, nextUser) {
  const direct = String(block[choiceInfo.choiceRow]?.[col] || "").trim();
  if (choiceToScore(direct) !== "") return direct;

  const start = user.col;
  const end = nextUser?.col ?? maxWidth(block);
  for (let c = start; c < end; c += 1) {
    const value = String(block[choiceInfo.choiceRow]?.[c] || "").trim();
    if (choiceToScore(value) !== "") return value;
  }
  return direct;
}

function readScene5ChoiceReason(block, choiceInfo, col, user, nextUser) {
  const reasonRow = choiceInfo.reasonRow >= 0 ? choiceInfo.reasonRow : choiceInfo.choiceRow + 1;
  const direct = String(block[reasonRow]?.[col] || "").trim();
  if (direct && choiceToScore(direct) === "") return direct;

  const start = user.col;
  const end = nextUser?.col ?? maxWidth(block);
  for (let c = start; c < end; c += 1) {
    const value = String(block[reasonRow]?.[c] || "").trim();
    if (value && choiceToScore(value) === "") return value;
  }
  return "";
}

function variantFromChoiceValue(value) {
  const text = String(value || "").trim();
  const match = text.match(/\b([AB]\s*\d+)\b/i);
  return match ? match[1].replace(/\s+/g, "") : "";
}

function comparisonName(variant, baseline) {
  if (!baseline) return variant;
  if (isABaseline(variant) && isBBaseline(baseline)) return "A baseline/B baseline";
  if (isBBaseline(variant) && isABaseline(baseline)) return "A baseline/B baseline";
  if (isBaselineName(variant)) return `${variant}/${baseline}`;
  return `${baseline}/${variant}`;
}

function findChoiceVariant(block, choiceRow, col, ratingRow) {
  const fromRating = cleanVariant(block[ratingRow]?.[col]);
  if (isChoiceVariantName(fromRating)) return fromRating;
  return findVariantAbove(block, choiceRow, col);
}

function hasChoiceAnswersAtOffset(block, choiceRow, users, offset) {
  return users.some((user) => {
    const value = String(block[choiceRow][user.col + offset] || "").trim();
    return value && !/^choice$/i.test(value) && choiceToScore(value) !== "";
  });
}

function findVariantAbove(block, choiceRow, col) {
  for (let r = choiceRow - 1; r >= Math.max(0, choiceRow - 12); r -= 1) {
    const value = cleanVariant(block[r]?.[col]);
    if (!value) continue;
    if (/^\d/.test(value)) continue;
    if (isSwitchOnContent(value)) continue;
    if (isComparisonTitle(value)) continue;
    if (!isChoiceVariantName(value)) continue;
    return value;
  }
  return "";
}

function isChoiceVariantName(value) {
  const text = String(value || "").trim();
  return isBaselineName(text) || /^[AB]\s*\d+$/i.test(text);
}

function isSwitchOnContent(value) {
  const text = String(value || "").trim();
  if (!text) return false;
  if (/all\s*toggles\s*off/i.test(text)) return true;
  if (/toggle|dynamic|transition|scaling|blur|opacity|transform|dock|folder|widget|wallpaper|icon/i.test(text) && /\d-\d/.test(text)) return true;
  return false;
}

function findBaselineForChoice(block, choiceRow, col, variant) {
  if (isBaselineName(variant)) return oppositeOrSameBaseline(block, choiceRow, col, variant);
  const expected = /^b/i.test(String(variant || "")) ? "B baseline" : "A baseline";
  const groupTitle = findGroupTitleAbove(block, choiceRow, col);
  const titleBaseline = baselineFromGroupTitle(groupTitle);
  return titleBaseline || expected;
}

function oppositeOrSameBaseline(block, choiceRow, col, variant) {
  const groupTitle = findGroupTitleAbove(block, choiceRow, col);
  const titleBaseline = baselineFromGroupTitle(groupTitle);
  if (titleBaseline) return titleBaseline;
  return isABaseline(variant) ? "B baseline" : "A baseline";
}

function findGroupTitleAbove(block, choiceRow, col) {
  for (let r = choiceRow - 1; r >= Math.max(0, choiceRow - 12); r -= 1) {
    for (let c = col; c >= Math.max(0, col - 8); c -= 1) {
      const value = String(block[r]?.[c] || "").trim();
      if (isComparisonTitle(value)) return value;
    }
  }
  return "";
}

function isComparisonTitle(value) {
  return /对比.*baseline|compare.*baseline/i.test(String(value || ""));
}

function baselineFromGroupTitle(value) {
  const text = String(value || "").toLowerCase();
  if (!text) return "";
  if (/brand\s*b|b\s*baseline/.test(text)) return "B baseline";
  if (/brand\s*a|a\s*baseline/.test(text)) return "A baseline";
  return "";
}

function isChoiceLikeRow(row) {
  const cells = row.map((cell) => String(cell || "").trim());
  const hasChoiceLabel = cells.some((cell) => /^choice$/i.test(cell));
  const hasReasonNearby = cells.some((cell) => /^reason$/i.test(cell));
  const answerCount = cells.filter((cell) => choiceToScore(cell) !== "").length;
  return hasChoiceLabel || (hasReasonNearby && answerCount >= 2);
}

function displayVariant(value) {
  const text = cleanVariant(value).replace(/\s+/g, " ").trim();
  if (isABaseline(text)) return "A baseline";
  if (isBBaseline(text)) return "B baseline";
  return text;
}

function isBaselineName(value) {
  return isABaseline(value) || isBBaseline(value);
}

function isABaseline(value) {
  const text = String(value || "").toLowerCase().replace(/[^a-z]/g, "");
  return text.startsWith("a") && isBaselineTypo(text);
}

function isBBaseline(value) {
  const text = String(value || "").toLowerCase().replace(/[^a-z]/g, "");
  return text.startsWith("b") && isBaselineTypo(text);
}

function cleanVariant(value) {
  const text = String(value || "").replace(/--/g, " ").replace(/\s+/g, " ").trim();
  if (!text) return "";
  if (/scenario|rating|preference|reason|choice|switch/i.test(text)) return "";
  return text;
}

function findSectionRow(block, start, pattern) {
  for (let r = start; r < block.length; r += 1) {
    if (block[r].some((cell) => pattern.test(String(cell || "")))) return r;
  }
  return -1;
}

function findChoiceAnswerRow(block) {
  for (let r = 0; r < block.length; r += 1) {
    if (block[r].some((cell) => /^choice$/i.test(String(cell || "").trim()))) return r;
  }
  for (let r = 1; r < block.length; r += 1) {
    if (block[r].some((cell) => /^reason$/i.test(String(cell || "").trim())) && isChoiceLikeRow(block[r - 1])) {
      return r - 1;
    }
  }
  return -1;
}

function findChoiceRows(block) {
  const explicitChoice = findChoiceAnswerRow(block);
  if (explicitChoice >= 0) {
    return { choiceRow: explicitChoice, reasonRow: findReasonRow(block, explicitChoice), mode: "explicit" };
  }

  const preferenceRow = findSectionRow(block, 0, /preference/i);
  if (preferenceRow < 0) return null;

  for (let r = preferenceRow; r < Math.min(block.length, preferenceRow + 4); r += 1) {
    if (block[r].some((cell) => choiceToScore(cell) !== "")) {
      const reasonRow = r + 1 < block.length && !block[r + 1].some((cell) => /^change perception$/i.test(String(cell || "").trim())) ? r + 1 : -1;
      return { choiceRow: r, reasonRow, mode: "implicit" };
    }
  }
  return null;
}

function findReasonRow(block, choiceRow) {
  for (let r = choiceRow + 1; r < Math.min(block.length, choiceRow + 4); r += 1) {
    if (block[r].some((cell) => /^reason$/i.test(String(cell || "").trim()))) return r;
  }
  return -1;
}

function readChoiceReason(block, choiceInfo, col, user, nextUser, fullBlock) {
  if (choiceInfo.reasonRow >= 0) {
    const sameCol = String(block[choiceInfo.reasonRow]?.[col] || "").trim();
    if (sameCol && !/^reason$/i.test(sameCol)) return sameCol;
  }
  const rightCell = String(block[choiceInfo.choiceRow]?.[col + 1] || "").trim();
  if (rightCell && choiceToScore(rightCell) === "" && !/^reason$/i.test(rightCell)) return rightCell;
  if (choiceInfo.mode === "implicit" && user) {
    const start = user.col;
    const end = nextUser?.col ?? maxWidth(fullBlock || block);
    for (let c = start; c < end; c += 1) {
      const value = String(block[choiceInfo.reasonRow]?.[c] || "").trim();
      if (value && choiceToScore(value) === "" && !/^reason$/i.test(value)) return value;
    }
  }
  return "";
}

function readChoiceValue(block, choiceInfo, col, user, nextUser, fullBlock) {
  if (choiceInfo.mode === "implicit" && user) {
    const userBlockValue = scanChoiceInUserBlock(block, choiceInfo.choiceRow, user, nextUser, fullBlock);
    if (choiceToScore(userBlockValue) !== "") return userBlockValue;
  }

  const direct = String(block[choiceInfo.choiceRow]?.[col] || "").trim();
  if (choiceToScore(direct) !== "" || /^choice$/i.test(direct)) return direct;

  if (choiceInfo.mode === "implicit") {
    const left = String(block[choiceInfo.choiceRow]?.[col - 1] || "").trim();
    if (choiceToScore(left) !== "") return left;

    const right = String(block[choiceInfo.choiceRow]?.[col + 1] || "").trim();
    if (choiceToScore(right) !== "") return right;

    if (user) {
      const start = user.col;
      const end = nextUser?.col ?? maxWidth(fullBlock || block);
      for (let c = start; c < end; c += 1) {
        const value = String(block[choiceInfo.choiceRow]?.[c] || "").trim();
        if (choiceToScore(value) !== "") return value;
      }
    }
  }

  return direct;
}

function scanChoiceInUserBlock(block, choiceRow, user, nextUser, fullBlock) {
  const start = user.col;
  const end = nextUser?.col ?? maxWidth(fullBlock || block);
  for (let c = start; c < end; c += 1) {
    const value = String(block[choiceRow]?.[c] || "").trim();
    if (choiceToScore(value) !== "") return value;
  }
  return "";
}


function perceptionScoreFromThreeRows(block, featureRow, col) {
  const scoreRows = [
    { offset: 1, score: 2 },
    { offset: 2, score: 1 },
    { offset: 3, score: 0 },
  ];
  for (const item of scoreRows) {
    const value = String(block[featureRow + item.offset]?.[col] || "").trim();
    if (value === "1") return item.score;
  }
  return "";
}

function isScore(value) {
  const text = String(value ?? "").trim();
  return /^-?\d+(\.\d+)?$/.test(text);
}

function scoreText(value) {
  const text = String(value ?? "").trim();
  return isScore(text) ? text : "";
}

function isFeatureLabel(value) {
  const text = String(value || "").trim();
  return text && !isScore(text) && !/rating|preference|reason|choice|awareness|prompting|properties|scenario|switch/i.test(text);
}

function maxWidth(matrix) {
  return Math.max(0, ...matrix.map((row) => row.length));
}

function normalizeUser(value) {
  const match = String(value || "").match(/User\s*\d+/i);
  return match ? match[0].replace(/\s+/g, "") : String(value || "").trim();
}

function detectCountry(name) {
  const lower = name.toLowerCase();
  if (name.includes("印度") || lower.includes("india")) return "india";
  if (name.includes("肯尼亚") || lower.includes("kenya")) return "kenya";
  return "";
}

function detectSceneNumber(name) {
  const match = name.match(/场景\s*(\d)|scene\s*(\d)/i);
  return match ? Number(match[1] || match[2]) : 0;
}

function findOriginalFile(files, country) {
  return files.find((file) => detectCountry(file.name) === country && file.name.includes("原始")) || null;
}

function findSheet(sheets, predicate) {
  const name = Object.keys(sheets).find(predicate);
  return name ? { name, rows: sheets[name] } : null;
}

function combineCountries(countries) {
  const combined = emptyCountry("summary");
  ["rating", "perception", "choice"].forEach((key) => {
    const tables = countries.map((country) => country[key]).filter((table) => table.rows.length);
    combined[key] = combineTables(tables);
  });
  countries.forEach((country) => {
    country.scenes.forEach((scene) => combined.scenes.add(scene));
  });
  return combined;
}

function combineTables(tables) {
  if (!tables.length) return emptyResultTable();
  const result = emptyResultTable();
  const sceneKeys = new Set();
  tables.forEach((table) => {
    Object.keys(table.byScene || {}).forEach((scene) => sceneKeys.add(scene));
  });

  sceneKeys.forEach((scene) => {
    const sceneTables = tables.map((table) => table.byScene?.[scene]).filter(Boolean);
    const sceneResult = combineSceneTablesByHeader(sceneTables);
    refreshMeans(sceneResult);
    result.byScene[scene] = sceneResult;
    sceneResult.rows.forEach((row) => result.rows.push(row));
  });

  const widest = Object.values(result.byScene).sort((a, b) => b.header1.length - a.header1.length)[0];
  if (widest) {
    result.header1 = widest.header1;
    result.header2 = widest.header2;
  }
  refreshMeans(result);
  return result;
}

function combineSceneTablesByHeader(sceneTables) {
  const header1 = [];
  const header2 = [];
  const keys = [];

  sceneTables.forEach((table) => {
    table.header1.forEach((top, index) => {
      const bottom = table.header2[index] || "";
      const key = headerKey(top, bottom, index);
      if (!keys.includes(key)) {
        keys.push(key);
        header1.push(top);
        header2.push(bottom);
      }
    });
  });

  const rows = [];
  sceneTables.forEach((table) => {
    const sourceMap = new Map();
    table.header1.forEach((top, index) => {
      sourceMap.set(headerKey(top, table.header2[index] || "", index), index);
    });

    table.rows.forEach((row) => {
      rows.push(keys.map((key) => {
        const sourceIndex = sourceMap.get(key);
        return sourceIndex === undefined ? NOT_APPLICABLE : row[sourceIndex];
      }));
    });
  });

  return { header1, header2, rows, byScene: {} };
}

function headerKey(top, bottom, index) {
  if (index < 3) return `fixed:${index}`;
  return `${String(top || "").trim()}||${String(bottom || "").trim()}`;
}

function pad(row, width) {
  const next = [...row];
  while (next.length < width) next.push("");
  return next;
}

function render() {
  els.tableHost.classList.remove("table-ready");
  renderSceneTabs();
  els.resultTabs.hidden = state.table === "aggregate" || state.table === "visual";
  if (state.table === "visual") {
    ensureVisualDefaults();
    const sceneTable = visualSceneTable();
    els.sceneCount.textContent = currentDataset().scenes.size;
    els.userCount.textContent = new Set(sceneTable.rows.map((row) => `${row[0]}-${row[2]}`)).size;
    els.missingCount.textContent = countMissing(sceneTable);
    els.invalidCount.textContent = countInvalid(sceneTable);
    els.tableHost.innerHTML = buildVisualModule();
  } else if (state.table === "aggregate") {
    const aggregateTable = currentAggregateTable();
    els.sceneCount.textContent = currentDataset().scenes.size;
    els.userCount.textContent = new Set(currentDataset().rating.rows.map((row) => `${row[0]}-${row[2]}`)).size;
    els.missingCount.textContent = countMissing(aggregateTable);
    els.invalidCount.textContent = 0;
    els.tableHost.innerHTML = buildTable(aggregateTable);
  } else {
    const table = currentTable();
    els.sceneCount.textContent = currentDataset().scenes.size;
    const sceneTable = tableForScene(table);
    els.userCount.textContent = new Set(sceneTable.rows.map((row) => `${row[0]}-${row[2]}`)).size;
    els.missingCount.textContent = countMissing(sceneTable);
    els.invalidCount.textContent = countInvalid(sceneTable);
    els.tableHost.innerHTML = buildTable(sceneTable);
  }
  state.selection = null;
  requestAnimationFrame(() => els.tableHost.classList.add("table-ready"));
}

function currentDataset() {
  return state.view === "summary" ? state.data.summary : state.data.countries[state.view];
}

function currentTable() {
  return currentDataset()[state.table] || emptyResultTable();
}

function currentAggregateTable() {
  if (!state.aggregateTables[state.view]) {
    state.aggregateTables[state.view] = buildAggregateSummaryTable(currentDataset());
  }
  return state.aggregateTables[state.view];
}

function tableForScene(table) {
  const sceneSpecific = table.byScene?.[state.scene];
  const next = sceneSpecific
    ? {
        header1: sceneSpecific.header1,
        header2: sceneSpecific.header2,
        rows: sceneSpecific.rows,
        byScene: {},
      }
    : {
        header1: table.header1,
        header2: table.header2,
        rows: table.rows.filter((row) => row[1] === `场景${state.scene}`),
        byScene: {},
      };
  refreshMeans(next);
  return next;
}

function buildAggregateSummaryTable(dataset) {
  const headers = ["指标"];
  const subheaders = [""];
  const columnDefs = [];
  const scenes = [1, 2, 3, 4, 5];

  scenes.forEach((scene) => {
    const config = sceneConfigFromMacro(scene);
    if (!config) return;
    config.displayHeaders.forEach((displayHeader) => {
      headers.push(`场景${scene}`);
      subheaders.push(displayHeader);
      columnDefs.push({ scene, displayHeader });
    });
  });

  const rows = AGGREGATE_ROWS.map((label) => {
    const row = [label];
    const ratingConfig = RATING_AGGREGATE_ROWS.find((item) => item.label === label);
    columnDefs.forEach((column) => {
      const value = ratingConfig
        ? aggregateRatingMean(dataset.rating.byScene?.[String(column.scene)], column.displayHeader, ratingConfig.metric)
        : aggregatePerceptionMean(dataset.perception.byScene?.[String(column.scene)], column.displayHeader, label);
      row.push(value);
    });
    return row;
  });

  return { header1: headers, header2: subheaders, rows, byScene: {}, noMean: true };
}

function aggregateRatingMean(table, displayHeader, metric) {
  if (!table) return "";
  const index = findColumnIndex(table, displayHeader, metric);
  if (index < 0) return "";
  return meanForColumn(table.rows, index);
}

function aggregatePerceptionMean(table, displayHeader, featureLabel) {
  if (!table || isBaselineName(displayHeader)) return "";
  const targetFeature = normalizeFeatureLabel(featureLabel);
  const indexes = [];
  table.header1.forEach((top, index) => {
    if (String(top || "").trim() !== displayHeader) return;
    if (normalizeFeatureLabel(table.header2[index]) === targetFeature) indexes.push(index);
  });
  if (!indexes.length) return "";
  const values = [];
  table.rows.forEach((row) => {
    indexes.forEach((index) => values.push(row[index]));
  });
  return meanForValues(values);
}

function findColumnIndex(table, topLabel, bottomLabel) {
  return table.header1.findIndex((top, index) =>
    String(top || "").trim() === topLabel && String(table.header2[index] || "").trim() === bottomLabel
  );
}

function meanForColumn(rows, index) {
  return meanForValues(rows.map((row) => row[index]));
}

function meanForValues(values) {
  const nums = values
    .map((value) => String(value ?? "").trim())
    .filter((text) => text && text !== "!" && text !== NOT_APPLICABLE)
    .map((text) => Number(text))
    .filter((num) => Number.isFinite(num));
  return nums.length ? (nums.reduce((sum, num) => sum + num, 0) / nums.length).toFixed(2) : "";
}

function normalizeFeatureLabel(value) {
  return displayFeatureLabel(value).toLowerCase();
}

function displayFeatureLabel(value) {
  let text = String(value || "")
    .replace(/\([^)]*dynamic[^)]*\)/gi, "")
    .replace(/（[^）]*dynamic[^）]*）/gi, "")
    .replace(/[–—]/g, "-")
    .replace(/\s+/g, " ")
    .trim();
  if (!text) return "";
  if (!/[+-]\s*$/.test(text)) text += "+";
  return text.replace(/\s*([+-])\s*$/, "$1");
}

function reorderHeaders(source, target) {
  const table = currentHeaderTable();
  if (!table || source.row !== target.row || source.col === target.col) return;
  if (source.row === 0) {
    const sourceGroup = headerGroupAt(table, source.col);
    const targetGroup = headerGroupAt(table, target.col);
    if (!sourceGroup || !targetGroup || sourceGroup.start === targetGroup.start) return;
    moveColumnBlock(table, sourceGroup.start, sourceGroup.span, targetGroup.start);
  } else {
    if (table.header1[source.col] !== table.header1[target.col]) return;
    moveColumnBlock(table, source.col, 1, target.col);
  }
  if (state.table !== "aggregate") {
    refreshMeans(table);
    state.aggregateTables[state.view] = null;
  }
  render();
}

function currentHeaderTable() {
  if (state.table === "aggregate") return currentAggregateTable();
  const table = currentTable();
  return table.byScene?.[state.scene] || tableForScene(table);
}

function headerGroupAt(table, col) {
  if (col < fixedColumnCount() || col >= table.header1.length) return null;
  const label = table.header1[col];
  let start = col;
  while (start > 1 && table.header1[start - 1] === label && table.header2[start - 1]) start -= 1;
  let end = col;
  while (end + 1 < table.header1.length && table.header1[end + 1] === label && table.header2[end + 1]) end += 1;
  return { start, span: end - start + 1 };
}

function moveColumnBlock(table, fromStart, span, toStart) {
  if (toStart >= fromStart && toStart < fromStart + span) return;
  const indexes = table.header1.map((_, index) => index);
  const block = indexes.slice(fromStart, fromStart + span);
  const rest = indexes.filter((index) => index < fromStart || index >= fromStart + span);
  const insertAt = rest.indexOf(toStart);
  if (insertAt < 0) return;
  const order = [...rest.slice(0, insertAt), ...block, ...rest.slice(insertAt)];
  table.header1 = order.map((index) => table.header1[index]);
  table.header2 = order.map((index) => table.header2[index]);
  table.rows = table.rows.map((row) => order.map((index) => row[index]));
}

function renderSceneTabs() {
  const dataset = currentDataset();
  const scenes = [...dataset.scenes]
    .map((key) => String(key).match(/-(\d+)$/)?.[1])
    .filter(Boolean)
    .filter((scene, index, arr) => arr.indexOf(scene) === index)
    .sort((a, b) => Number(a) - Number(b));

  if (scenes.length && !["aggregate", "visual"].includes(state.table) && !scenes.includes(state.scene)) state.scene = scenes[0];
  els.sceneTabs.innerHTML = scenes
    .map((scene) => `<button class="scene-tab ${scene === state.scene ? "active" : ""}" data-scene="${scene}">场景${scene}</button>`)
    .join("") +
    `<button class="scene-tab ${state.table === "aggregate" ? "active" : ""}" data-table="aggregate">数据汇总</button>` +
    `<button class="scene-tab ${state.table === "visual" ? "active" : ""}" data-table="visual">可视化</button>`;

  els.sceneTabs.querySelectorAll(".scene-tab").forEach((btn) => {
    btn.addEventListener("click", () => {
      if (btn.dataset.table === "aggregate") {
        state.table = "aggregate";
        activate(".subtab", null);
      } else if (btn.dataset.table === "visual") {
        state.table = "visual";
        activate(".subtab", null);
      } else {
        state.scene = btn.dataset.scene;
        if (state.table === "aggregate" || state.table === "visual") state.table = "rating";
        activate(".subtab", document.querySelector('.subtab[data-table="rating"]'));
      }
      render();
    });
  });
}

function buildTable(table) {
  if (!table.rows.length) return `<div class="empty">暂无数据。请上传文件后点击“一键生成”。</div>`;
  const meanRow = table.meanRow || [];
  const meanHtml = table.noMean
    ? ""
    : `<tr class="mean-row">${table.header1.map((_, index) => `<td class="${stickyClass(index)}">${escapeHtml(meanRow[index] || "")}</td>`).join("")}</tr>`;
  return `<table class="${state.table === "aggregate" ? "aggregate-table" : "result-table"}">
    <thead>
      ${buildHeaderRows(table.header1, table.header2)}
    </thead>
    <tbody>
      ${table.rows.map((row, rowIndex) => `<tr>${row.map((cell, colIndex) => cellHtml(cell, table, rowIndex, colIndex)).join("")}</tr>`).join("")}
      ${meanHtml}
    </tbody>
  </table>`;
}

function buildVisualModule() {
  const scenes = scenesForDataset(currentDataset());
  if (!scenes.length) return `<div class="empty">暂无可视化数据。请先上传文件并点击“一键生成”。</div>`;
  const columns = visualColumns();
  const groups = visualColumnGroups(columns);
  const selected = selectedVisualColumns(columns);
  const chart = state.visual.chart === "radar" ? buildRadarChart(selected) : buildBarChart(selected);
  return `
    <div class="visual-module">
      <div class="visual-controls">
        <label>图表类型
          <select data-visual-control="chart">
            <option value="bar" ${state.visual.chart === "bar" ? "selected" : ""}>柱状图</option>
            <option value="radar" ${state.visual.chart === "radar" ? "selected" : ""}>雷达图</option>
          </select>
        </label>
        <label>场景
          <select data-visual-control="scene">
            ${scenes.map((scene) => `<option value="${scene}" ${scene === state.visual.scene ? "selected" : ""}>场景${scene}</option>`).join("")}
          </select>
        </label>
        <label>分数类型
          <select data-visual-control="type">
            <option value="rating" ${state.visual.type === "rating" ? "selected" : ""}>评价分数</option>
            <option value="perception" ${state.visual.type === "perception" ? "selected" : ""}>感知结果分数</option>
            <option value="choice" ${state.visual.type === "choice" ? "selected" : ""}>选择结果</option>
          </select>
        </label>
        <label>最小值
          <input type="number" step="0.1" data-visual-control="min" value="${escapeHtml(state.visual.min)}">
        </label>
        <label>最大值
          <input type="number" step="0.1" data-visual-control="max" value="${escapeHtml(state.visual.max)}">
        </label>
        <label>刻度
          <input type="number" step="0.1" min="0.1" data-visual-control="step" value="${escapeHtml(state.visual.step)}">
        </label>
      </div>
      <div class="visual-layout">
        <aside class="visual-picker">
          <div class="visual-picker-head">
            <strong>绘制数据</strong>
            <button type="button" data-visual-action="select-all">全选</button>
            <button type="button" data-visual-action="clear-all">清空</button>
          </div>
          <div class="visual-checks">
            ${groups.map((group) => buildVisualGroup(group, selected)).join("") || `<p>当前选择下暂无均值数据。</p>`}
          </div>
        </aside>
        <section class="chart-panel">${chart}</section>
      </div>
    </div>`;
}

function ensureVisualDefaults() {
  const scenes = scenesForDataset(currentDataset());
  if (scenes.length && !scenes.includes(state.visual.scene)) state.visual.scene = scenes[0];
  if (!["rating", "perception", "choice"].includes(state.visual.type)) state.visual.type = "rating";
  if (!["bar", "radar"].includes(state.visual.chart)) state.visual.chart = "bar";
  const defaults = { rating: { max: 7, step: 1 }, perception: { max: 2, step: 0.5 }, choice: { max: 1, step: 0.2 } };
  const current = defaults[state.visual.type] || defaults.rating;
  if (!Number.isFinite(Number(state.visual.min))) state.visual.min = 0;
  if (!Number.isFinite(Number(state.visual.max)) || Number(state.visual.max) <= Number(state.visual.min)) state.visual.max = current.max;
  if (!Number.isFinite(Number(state.visual.step)) || Number(state.visual.step) <= 0) state.visual.step = current.step;
}

function visualSceneTable() {
  return visualTableForScene(currentDataset()[state.visual.type] || emptyResultTable(), state.visual.scene);
}

function visualTableForScene(table, scene) {
  const sceneSpecific = table.byScene?.[String(scene)];
  const next = sceneSpecific
    ? {
        header1: [...sceneSpecific.header1],
        header2: [...sceneSpecific.header2],
        rows: sceneSpecific.rows.map((row) => [...row]),
        byScene: {},
      }
    : {
        header1: [...table.header1],
        header2: [...table.header2],
        rows: table.rows.filter((row) => row[1] === `场景${scene}`).map((row) => [...row]),
        byScene: {},
      };
  refreshMeans(next);
  return next;
}

function visualColumns() {
  const table = visualSceneTable();
  const fixed = 3;
  return table.header1
    .map((top, index) => {
      if (index < fixed) return null;
      const value = Number(table.meanRow?.[index]);
      if (!Number.isFinite(value)) return null;
      const bottom = String(table.header2[index] || "").trim();
      const group = String(top || bottom || `列${index + 1}`).trim();
      const metric = bottom && bottom !== top ? bottom : group;
      const label = bottom && bottom !== top ? `${group} / ${metric}` : group;
      return { key: `${index}:${label}`, col: index, group, metric, label, value };
    })
    .filter(Boolean);
}

function visualColumnGroups(columns) {
  const map = new Map();
  columns.forEach((item) => {
    const key = item.group || "未分组";
    if (!map.has(key)) map.set(key, { key, label: key, items: [] });
    map.get(key).items.push(item);
  });
  return [...map.values()];
}

function buildVisualGroup(group, selectedItems) {
  const selectedKeys = new Set(selectedItems.map((item) => item.key));
  const groupKeys = group.items.map((item) => item.key);
  const checkedCount = groupKeys.filter((key) => selectedKeys.has(key)).length;
  const checked = checkedCount === groupKeys.length && groupKeys.length ? "checked" : "";
  const open = visualGroupOpen(group.key) ? "open" : "";
  return `<div class="visual-group ${open ? "open" : ""}" data-visual-group="${escapeHtml(group.key)}">
    <div class="visual-group-summary">
      <input class="visual-group-check" type="checkbox" data-visual-group-check="${escapeHtml(group.key)}" ${checked}>
      <span class="visual-group-name">${escapeHtml(group.label)}</span>
      <em>${checkedCount}/${group.items.length}</em>
      <button type="button" class="visual-group-toggle" data-visual-toggle="${escapeHtml(group.key)}" aria-label="展开或收起"></button>
    </div>
    <div class="visual-group-items">
      ${group.items.map((item) => `
        <label title="${escapeHtml(item.label)}">
          <input type="checkbox" data-visual-item="${escapeHtml(item.key)}" ${selectedKeys.has(item.key) ? "checked" : ""}>
          <span>${escapeHtml(item.metric)}</span>
          <em>${item.value.toFixed(2)}</em>
        </label>
      `).join("")}
    </div>
  </div>`;
}

function visualGroupOpen(groupKey) {
  const key = visualSelectionKey();
  if (!state.visual.openGroups[key]) state.visual.openGroups[key] = {};
  if (state.visual.openGroups[key][groupKey] === undefined) {
    state.visual.openGroups[key][groupKey] = false;
  }
  return state.visual.openGroups[key][groupKey];
}

function selectedVisualColumns(columns) {
  const key = visualSelectionKey();
  const saved = state.visual.selected[key];
  if (!saved) {
    const firstGroup = visualColumnGroups(columns)[0];
    const defaults = firstGroup ? firstGroup.items.map((item) => item.key) : [];
    state.visual.selected[key] = defaults;
    return columns.filter((item) => defaults.includes(item.key));
  }
  return columns.filter((item) => saved.includes(item.key));
}

function visualSelectionKey() {
  return `${state.view}:${state.visual.scene}:${state.visual.type}`;
}

function updateVisualFromControl(target) {
  const control = target.dataset.visualControl;
  if (control) {
    if (["min", "max", "step"].includes(control)) {
      state.visual[control] = Number(target.value);
    } else {
      state.visual[control] = target.value;
      if (control === "type") {
        const defaults = { rating: { max: 7, step: 1 }, perception: { max: 2, step: 0.5 }, choice: { max: 1, step: 0.2 } }[state.visual.type];
        state.visual.min = 0;
        state.visual.max = defaults.max;
        state.visual.step = defaults.step;
      }
    }
    render();
    return;
  }

  if (target.dataset.visualItem) {
    const key = visualSelectionKey();
    const selected = new Set(state.visual.selected[key] || []);
    if (target.checked) selected.add(target.dataset.visualItem);
    else selected.delete(target.dataset.visualItem);
    state.visual.selected[key] = [...selected];
    render();
    return;
  }

  if (target.dataset.visualGroupCheck) {
    const groupKey = target.dataset.visualGroupCheck;
    const key = visualSelectionKey();
    const selected = new Set(state.visual.selected[key] || []);
    const group = visualColumnGroups(visualColumns()).find((item) => item.key === groupKey);
    if (group) {
      group.items.forEach((item) => {
        if (target.checked) selected.add(item.key);
        else selected.delete(item.key);
      });
      state.visual.selected[key] = [...selected];
      render();
    }
  }
}

els.tableHost.addEventListener("click", (event) => {
  const toggle = event.target.closest("[data-visual-toggle]");
  if (toggle) {
    const group = toggle.closest(".visual-group");
    if (group) {
      const key = visualSelectionKey();
      state.visual.openGroups[key] = state.visual.openGroups[key] || {};
      state.visual.openGroups[key][group.dataset.visualGroup] = !group.classList.contains("open");
      render();
    }
    event.preventDefault();
    event.stopPropagation();
    return;
  }
  if (event.target.closest(".visual-group-check")) return;
  const action = event.target.closest("[data-visual-action]")?.dataset.visualAction;
  if (!action) return;
  const columns = visualColumns();
  state.visual.selected[visualSelectionKey()] = action === "select-all" ? columns.map((item) => item.key) : [];
  render();
});


function buildBarChart(items) {
  if (!items.length) return `<div class="empty chart-empty">请选择至少一个数据项。</div>`;
  const width = Math.max(920, items.length * 70);
  const height = 430;
  const margin = { top: 28, right: 24, bottom: 112, left: 64 };
  const plotW = width - margin.left - margin.right;
  const plotH = height - margin.top - margin.bottom;
  const min = Number(state.visual.min);
  const max = Math.max(Number(state.visual.max), min + 0.1);
  const step = Number(state.visual.step) || 1;
  const ticks = chartTicks(min, max, step);
  const barW = Math.max(18, Math.min(46, plotW / items.length - 14));
  return `<svg class="bar-chart" viewBox="0 0 ${width} ${height}" role="img">
    <g transform="translate(${margin.left},${margin.top})">
      ${ticks.map((tick) => {
        const y = valueToY(tick, min, max, plotH);
        return `<g class="chart-grid"><line x1="0" y1="${y}" x2="${plotW}" y2="${y}"></line><text x="-12" y="${y + 4}">${formatNumber(tick)}</text></g>`;
      }).join("")}
      <line class="chart-axis" x1="0" y1="${plotH}" x2="${plotW}" y2="${plotH}"></line>
      <line class="chart-axis" x1="0" y1="0" x2="0" y2="${plotH}"></line>
      ${items.map((item, index) => {
        const x = index * (plotW / items.length) + (plotW / items.length - barW) / 2;
        const y = valueToY(item.value, min, max, plotH);
        const h = Math.max(0, plotH - y);
        return `<g class="bar-item">
          <rect x="${x}" y="${y}" width="${barW}" height="${h}" rx="5"></rect>
          <text class="bar-value" x="${x + barW / 2}" y="${Math.max(12, y - 8)}">${item.value.toFixed(2)}</text>
          <text class="bar-label" x="${x + barW / 2}" y="${plotH + 22}" transform="rotate(45 ${x + barW / 2} ${plotH + 22})">${escapeHtml(shortLabel(item.label, 24))}</text>
        </g>`;
      }).join("")}
    </g>
  </svg>`;
}

function buildRadarChart(items) {
  if (items.length < 3) return `<div class="empty chart-empty">雷达图至少选择三个数据项。</div>`;
  const picked = items.slice(0, 16);
  const width = 760;
  const height = 520;
  const cx = width / 2;
  const cy = height / 2;
  const radius = 170;
  const min = Number(state.visual.min);
  const max = Math.max(Number(state.visual.max), min + 0.1);
  const levels = 5;
  const points = picked.map((item, index) => radarPoint(index, picked.length, normalizeValue(item.value, min, max) * radius, cx, cy));
  return `<svg class="radar-chart" viewBox="0 0 ${width} ${height}" role="img">
    ${Array.from({ length: levels }, (_, i) => {
      const r = radius * (i + 1) / levels;
      const ring = picked.map((_, index) => radarPoint(index, picked.length, r, cx, cy)).map((p) => `${p.x},${p.y}`).join(" ");
      return `<polygon class="radar-ring" points="${ring}"></polygon>`;
    }).join("")}
    ${picked.map((item, index) => {
      const edge = radarPoint(index, picked.length, radius, cx, cy);
      const label = radarPoint(index, picked.length, radius + 42, cx, cy);
      return `<g>
        <line class="radar-axis" x1="${cx}" y1="${cy}" x2="${edge.x}" y2="${edge.y}"></line>
        <text class="radar-label" x="${label.x}" y="${label.y}">${escapeHtml(shortLabel(item.label, 18))}</text>
      </g>`;
    }).join("")}
    <polygon class="radar-area" points="${points.map((p) => `${p.x},${p.y}`).join(" ")}"></polygon>
    ${points.map((point, index) => `<g class="radar-dot"><circle cx="${point.x}" cy="${point.y}" r="4"></circle><text x="${point.x + 7}" y="${point.y - 7}">${picked[index].value.toFixed(2)}</text></g>`).join("")}
  </svg>`;
}

function chartTicks(min, max, step) {
  const ticks = [];
  for (let value = min; value <= max + step / 2; value += step) ticks.push(Number(value.toFixed(4)));
  if (!ticks.includes(max)) ticks.push(max);
  return ticks;
}

function valueToY(value, min, max, height) {
  return height - normalizeValue(value, min, max) * height;
}

function normalizeValue(value, min, max) {
  return Math.max(0, Math.min(1, (Number(value) - min) / (max - min)));
}

function radarPoint(index, total, radius, cx, cy) {
  const angle = -Math.PI / 2 + index * Math.PI * 2 / total;
  return { x: cx + Math.cos(angle) * radius, y: cy + Math.sin(angle) * radius };
}

function shortLabel(label, maxLength) {
  const text = String(label || "");
  return text.length > maxLength ? `${text.slice(0, maxLength - 1)}…` : text;
}

function formatNumber(value) {
  return Number(value).toFixed(Number.isInteger(value) ? 0 : 1);
}

function buildHeaderRows(header1, header2) {
  let first = "<tr>";
  let second = "<tr>";
  let col = 0;

  while (col < header1.length) {
    const top = header1[col] || "";
    const bottom = header2[col] || "";

    if (!bottom) {
      first += `<th rowspan="2" class="${stickyClass(col)}" ${headerDragAttrs(0, col, 1)}>${escapeHtml(top)}</th>`;
      col += 1;
      continue;
    }

    let span = 1;
    while (
      col + span < header1.length &&
      header1[col + span] === top &&
      header2[col + span]
    ) {
      span += 1;
    }

    first += `<th colspan="${span}" class="${stickyClass(col)}" ${headerDragAttrs(0, col, span)}>${escapeHtml(top)}</th>`;
    for (let i = 0; i < span; i += 1) {
      second += `<th class="${stickyClass(col + i)}" ${headerDragAttrs(1, col + i, 1)}>${escapeHtml(header2[col + i])}</th>`;
    }
    col += span;
  }

  first += "</tr>";
  second += "</tr>";
  return first + second;
}

function headerDragAttrs(row, col, span) {
  if (col < fixedColumnCount()) return "";
  return `draggable="true" data-header-row="${row}" data-col="${col}" data-span="${span}" title="拖动调整顺序"`;
}

function fixedColumnCount() {
  return state.table === "aggregate" ? 1 : 3;
}

function stickyClass(colIndex) {
  if (colIndex >= fixedColumnCount()) return "";
  if (colIndex === 0) return "sticky-col sticky-col-1";
  if (colIndex === 1) return "sticky-col sticky-col-2";
  if (colIndex === 2) return "sticky-col sticky-col-3";
  return "";
}

function cellHtml(value, table, rowIndex, colIndex) {
  const classes = [];
  const sticky = stickyClass(colIndex);
  if (sticky) classes.push(sticky);
  if (isMissingCell(value, table, colIndex)) classes.push("missing");
  if (isInvalidCell(value, table, colIndex)) classes.push("invalid");
  const display = value === NOT_APPLICABLE ? "" : classes.includes("missing") ? "!" : value;
  return `<td contenteditable="true" data-row="${rowIndex}" data-col="${colIndex}" class="${classes.join(" ")}">${escapeHtml(display)}</td>`;
}

function applySelectionClasses() {
  const range = normalizedSelection();
  els.tableHost.querySelectorAll("td.selected-cell, td.selection-anchor").forEach((cell) => {
    cell.classList.remove("selected-cell", "selection-anchor");
  });
  if (!range) return;
  els.tableHost.querySelectorAll("td[data-row][data-col]").forEach((cell) => {
    const row = Number(cell.dataset.row);
    const col = Number(cell.dataset.col);
    if (row >= range.minRow && row <= range.maxRow && col >= range.minCol && col <= range.maxCol) {
      cell.classList.add("selected-cell");
      if (row === state.selection.startRow && col === state.selection.startCol) {
        cell.classList.add("selection-anchor");
      }
    }
  });
}

function flashSelectionRange(range) {
  if (!range) return;
  requestAnimationFrame(() => {
    const cells = [];
    els.tableHost.querySelectorAll("td[data-row][data-col]").forEach((cell) => {
      const row = Number(cell.dataset.row);
      const col = Number(cell.dataset.col);
      if (row >= range.minRow && row <= range.maxRow && col >= range.minCol && col <= range.maxCol) {
        cells.push(cell);
      }
    });
    flashCells(cells);
  });
}

function flashCells(cells) {
  cells.forEach((cell) => {
    cell.classList.remove("edited-flash");
    void cell.offsetWidth;
    cell.classList.add("edited-flash");
  });
}

function normalizedSelection() {
  if (!state.selection) return null;
  return {
    minRow: Math.min(state.selection.startRow, state.selection.endRow),
    maxRow: Math.max(state.selection.startRow, state.selection.endRow),
    minCol: Math.min(state.selection.startCol, state.selection.endCol),
    maxCol: Math.max(state.selection.startCol, state.selection.endCol),
  };
}

function editableTable() {
  if (state.table === "aggregate") return currentAggregateTable();
  return tableForScene(currentTable());
}

function cellText(cell) {
  const text = cell.textContent.trim();
  return text === "!" ? "" : text;
}

function selectedCellsText() {
  const range = normalizedSelection();
  if (!range) return "";
  const table = editableTable();
  const lines = [];
  for (let r = range.minRow; r <= range.maxRow; r += 1) {
    const row = table.rows[r];
    if (!row) continue;
    const values = [];
    for (let c = range.minCol; c <= range.maxCol; c += 1) {
      values.push(copyCellValue(row[c]));
    }
    lines.push(values.join("\t"));
  }
  return lines.join("\n");
}

function copyCellValue(value) {
  if (value === NOT_APPLICABLE) return "";
  return String(value ?? "");
}

function commitCellEdit(cell) {
  const table = editableTable();
  const row = table.rows[Number(cell.dataset.row)];
  if (!row) return;
  const colIndex = Number(cell.dataset.col);
  row[colIndex] = cellText(cell);
  if (state.table !== "aggregate") {
    refreshMeans(table);
    state.aggregateTables[state.view] = null;
  }
  refreshCellState(cell, table, colIndex);
  updateLiveMetrics(table);
  flashCells([cell]);
}

function refreshCellState(cell, table, colIndex) {
  cell.classList.toggle("missing", isMissingCell(cellText(cell), table, colIndex));
  cell.classList.toggle("invalid", isInvalidCell(cellText(cell), table, colIndex));
}

function pasteCells(startCell, text) {
  const table = editableTable();
  const startRow = Number(startCell.dataset.row);
  const startCol = Number(startCell.dataset.col);
  const fixedCols = fixedColumnCount();
  const rows = text
    .replace(/\r\n/g, "\n")
    .replace(/\r/g, "\n")
    .split("\n")
    .filter((line, index, arr) => line || index < arr.length - 1)
    .map((line) => line.split("\t"));
  if (!rows.length) return;

  const range = normalizedSelection();
  const fillSelection =
    rows.length === 1 &&
    rows[0].length === 1 &&
    range &&
    (range.maxRow > range.minRow || range.maxCol > range.minCol);

  if (fillSelection) {
    for (let r = range.minRow; r <= range.maxRow; r += 1) {
      const row = table.rows[r];
      if (!row) continue;
      for (let c = range.minCol; c <= range.maxCol; c += 1) {
        if (c < fixedCols) continue;
        row[c] = rows[0][0].trim();
      }
    }
  } else {
    rows.forEach((pasteRow, rOffset) => {
      const row = table.rows[startRow + rOffset];
      if (!row) return;
      pasteRow.forEach((value, cOffset) => {
        const col = startCol + cOffset;
        if (col < fixedCols || col >= table.header1.length) return;
        row[col] = value.trim();
      });
    });
  }

  if (state.table !== "aggregate") {
    refreshMeans(table);
    state.aggregateTables[state.view] = null;
  }
  render();
  flashSelectionRange(range || {
    minRow: startRow,
    maxRow: startRow + rows.length - 1,
    minCol: startCol,
    maxCol: startCol + Math.max(...rows.map((row) => row.length)) - 1,
  });
}

function updateLiveMetrics(table) {
  els.missingCount.textContent = countMissing(table);
  els.invalidCount.textContent = countInvalid(table);
  const meanCells = els.tableHost.querySelectorAll("tr.mean-row td");
  if (!meanCells.length) return;
  table.header1.forEach((_, index) => {
    if (meanCells[index]) meanCells[index].textContent = table.meanRow?.[index] || "";
  });
}

function clearSelectedCells() {
  const range = normalizedSelection();
  if (!range) return;
  const table = editableTable();
  const fixedCols = fixedColumnCount();
  for (let r = range.minRow; r <= range.maxRow; r += 1) {
    const row = table.rows[r];
    if (!row) continue;
    for (let c = range.minCol; c <= range.maxCol; c += 1) {
      if (c < fixedCols) continue;
      row[c] = "";
    }
  }
  if (state.table !== "aggregate") {
    refreshMeans(table);
    state.aggregateTables[state.view] = null;
  }
  render();
  flashSelectionRange(range);
}

function isMissingCell(value, table, colIndex) {
  if (value === NOT_APPLICABLE) return false;
  const h2 = String(table.header2[colIndex] || "").trim();
  if (!["满意度", "Q1", "Q2", "Q3", "Q4", "Q5", "Q6", "Q7", "选择"].includes(h2)) return false;
  return String(value ?? "").trim() === "";
}

function isInvalidCell(value, table, colIndex) {
  if (value === NOT_APPLICABLE) return false;
  if (state.table !== "rating") return false;
  const h2 = String(table.header2[colIndex] || "").trim();
  if (!isRatingMetric(h2)) return false;
  const text = String(value ?? "").trim();
  if (!text) return false;
  const num = Number(text);
  return Number.isFinite(num) && (num < 1 || num > 7);
}

function isRatingMetric(value) {
  return ["满意度", "Q1", "Q2", "Q3", "Q4", "Q5", "Q6", "Q7"].includes(String(value || "").trim());
}

function countMissing(table) {
  return table.rows.reduce((sum, row) => sum + row.filter((cell, index) => isMissingCell(cell, table, index)).length, 0);
}

function countInvalid(table) {
  return table.rows.reduce((sum, row) => sum + row.filter((cell, index) => isInvalidCell(cell, table, index)).length, 0);
}

function statusText() {
  const indiaScenes = state.data.countries.india.scenes.size;
  const kenyaScenes = state.data.countries.kenya.scenes.size;
  const indiaOriginal = state.data.countries.india.originalScenes.length;
  const kenyaOriginal = state.data.countries.kenya.originalScenes.length;
  return `已生成：印度 ${indiaScenes} 个场景，肯尼亚 ${kenyaScenes} 个场景；原始表识别印度 ${indiaOriginal} 个场景，肯尼亚 ${kenyaOriginal} 个场景`;
}

function activate(selector, active) {
  document.querySelectorAll(selector).forEach((btn) => btn.classList.remove("active"));
  if (active) active.classList.add("active");
}

function updateUploadState(input) {
  const panel = input.closest(".upload-panel");
  if (!panel) return;
  panel.classList.toggle("has-file", Boolean(input.files?.length));
}

function setBusy(isBusy) {
  document.body.classList.toggle("is-processing", isBusy);
  els.tableHost.classList.toggle("is-updating", isBusy);
  els.buildBtn.disabled = isBusy;
  els.exportBtn.disabled = isBusy;
}

function openExportDialog() {
  if (!hasAnyExportableData()) {
    els.status.textContent = "暂无可导出的数据，请先一键生成。";
    return;
  }
  els.exportDialog.hidden = false;
  syncExportDialogMode();
}

function closeExportDialog() {
  els.exportDialog.hidden = true;
}

function syncExportDialogMode() {
  const mode = exportMode();
  els.exportForm.classList.toggle("is-summary-mode", mode === "summary");
}

function exportGeneratedWorkbook() {
  if (!window.XLSX) {
    els.status.textContent = "Excel 解析库未加载，无法导出。";
    return;
  }

  const mode = exportMode();
  const datasets = selectedExportDatasets(mode);
  const types = selectedExportTypes();

  if (!datasets.length || (mode === "detail" && !types.length)) {
    els.status.textContent = "暂无可导出的数据，请先一键生成。";
    return;
  }

  const workbook = XLSX.utils.book_new();
  if (mode === "summary") {
    datasets.forEach((dataset) => {
      appendWorkbookSheet(workbook, `${dataset.name}-数据汇总`, aggregateTableForExport(dataset));
    });
  } else {
    datasets.forEach((dataset) => {
      types.forEach((type) => {
      const table = dataset.data[type];
      if (!table?.rows?.length) return;
      scenesForDataset(dataset.data).forEach((scene) => {
        appendWorkbookSheet(workbook, `${dataset.name}-${exportTypeLabel(type)}-场景${scene}`, exportTableForScene(table, scene));
      });
    });
  });
  }

  if (!workbook.SheetNames.length) {
    els.status.textContent = "所选范围暂无可导出的数据。";
    return;
  }

  const date = new Date();
  const stamp = [
    date.getFullYear(),
    String(date.getMonth() + 1).padStart(2, "0"),
    String(date.getDate()).padStart(2, "0"),
    String(date.getHours()).padStart(2, "0"),
    String(date.getMinutes()).padStart(2, "0"),
  ].join("");
  XLSX.writeFile(workbook, `动效数据处理结果_${stamp}.xlsx`);
  els.status.textContent = "已导出 Excel 文件。";
  closeExportDialog();
}

function exportMode() {
  return els.exportForm.querySelector('input[name="exportMode"]:checked')?.value || "detail";
}

function selectedExportDatasets(mode) {
  const name = mode === "summary" ? "exportSummaryDataset" : "exportDataset";
  return [...els.exportForm.querySelectorAll(`input[name="${name}"]:checked`)]
    .map((input) => datasetExportItem(input.value))
    .filter((item) => item && hasDatasetRows(item.data));
}

function datasetExportItem(key) {
  const map = {
    summary: { key: "summary", name: "整体", data: state.data.summary },
    india: { key: "india", name: "印度", data: state.data.countries.india },
    kenya: { key: "kenya", name: "肯尼亚", data: state.data.countries.kenya },
  };
  return map[key] || null;
}

function selectedExportTypes() {
  return [...els.exportForm.querySelectorAll('input[name="exportType"]:checked')].map((input) => input.value);
}

function exportTypeLabel(type) {
  return { rating: "评价", perception: "感知", choice: "选择" }[type] || type;
}

function hasAnyExportableData() {
  return ["summary", "india", "kenya"].some((key) => {
    const item = datasetExportItem(key);
    return item && hasDatasetRows(item.data);
  });
}

function hasDatasetRows(dataset) {
  return ["rating", "perception", "choice"].some((key) => dataset[key]?.rows?.length);
}

function aggregateTableForExport(dataset) {
  return state.aggregateTables[dataset.key] || buildAggregateSummaryTable(dataset.data);
}

function scenesForDataset(dataset) {
  return [...dataset.scenes]
    .map((key) => String(key).match(/-(\d+)$/)?.[1])
    .filter(Boolean)
    .filter((scene, index, arr) => arr.indexOf(scene) === index)
    .sort((a, b) => Number(a) - Number(b));
}

function exportTableForScene(table, scene) {
  const sceneSpecific = table.byScene?.[String(scene)];
  const next = sceneSpecific
    ? {
        header1: [...sceneSpecific.header1],
        header2: [...sceneSpecific.header2],
        rows: sceneSpecific.rows.map((row) => [...row]),
        byScene: {},
      }
    : {
        header1: [...table.header1],
        header2: [...table.header2],
        rows: table.rows.filter((row) => row[1] === `场景${scene}`).map((row) => [...row]),
        byScene: {},
      };
  refreshMeans(next);
  return next;
}

function appendWorkbookSheet(workbook, requestedName, table) {
  if (!table?.rows?.length) return;
  const rows = [cleanExportRow(table.header1), cleanExportRow(table.header2), ...table.rows.map(cleanExportRow)];
  if (!table.noMean && table.meanRow?.length) rows.push(cleanExportRow(table.meanRow));
  const worksheet = XLSX.utils.aoa_to_sheet(rows);
  worksheet["!cols"] = estimateColumnWidths(rows);
  XLSX.utils.book_append_sheet(workbook, worksheet, uniqueSheetName(workbook, requestedName));
}

function cleanExportRow(row) {
  return row.map((value) => (value === NOT_APPLICABLE ? "" : value));
}

function estimateColumnWidths(rows) {
  const width = Math.max(...rows.map((row) => row.length));
  return Array.from({ length: width }, (_, col) => {
    const max = rows.reduce((current, row) => Math.max(current, String(row[col] ?? "").length), 8);
    return { wch: Math.min(Math.max(max + 2, 10), 28) };
  });
}

function uniqueSheetName(workbook, requestedName) {
  const clean = String(requestedName || "Sheet").replace(/[\\/?*\[\]:]/g, "-").slice(0, 31) || "Sheet";
  const existing = new Set(workbook.SheetNames);
  if (!existing.has(clean)) return clean;
  for (let i = 2; i < 1000; i += 1) {
    const suffix = `_${i}`;
    const name = clean.slice(0, 31 - suffix.length) + suffix;
    if (!existing.has(name)) return name;
  }
  return clean.slice(0, 27) + "_" + Date.now().toString().slice(-3);
}

function escapeHtml(value) {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function appendRatingFromBlock(target, countryName, scene, block, allUsers) {
  const users = usersInBlock(block, allUsers);
  const config = sceneConfigFromMacro(scene);
  if (!users.length || !config) return;

  const headers = ["国家", "场景", "User"];
  const subheaders = ["", "", ""];
  const rows = users.map((user) => [countryName, `场景${scene}`, user.name]);

  config.displayHeaders.forEach((displayHeader, headerIndex) => {
    const targetHeader = config.targetHeaders[headerIndex];
    ["满意度", "Q1", "Q2", "Q3", "Q4", "Q5", "Q6", "Q7"].forEach((metric, metricIndex) => {
      headers.push(displayHeader);
      subheaders.push(metric);
      rows.forEach((row, userIndex) => {
        const user = users[userIndex];
        const col = findHeaderColumnInBlockMacro(block, 2, user.col, user.col + config.userDataWidth - 1, targetHeader);
        row.push(col < 0 ? "" : scoreText(block[3 + metricIndex]?.[col]));
      });
    });
  });

  mergeGeneratedTable(target, scene, headers, subheaders, rows);
}

function appendChoiceFromBlock(target, countryName, scene, block, allUsers) {
  const users = usersInBlock(block, allUsers);
  const config = sceneConfigFromMacro(scene);
  if (!users.length || !config) return;

  const headers = ["国家", "场景", "User"];
  const subheaders = ["", "", ""];
  const rows = users.map((user) => [countryName, `场景${scene}`, user.name]);

  config.targetHeaders.forEach((targetHeader, headerIndex) => {
    if (isBaselineName(targetHeader)) return;
    const baseline = /^b/i.test(targetHeader) ? "B baseline" : "A baseline";
    headers.push(comparisonName(config.displayHeaders[headerIndex], baseline));
    subheaders.push("选择");
    rows.forEach((row, userIndex) => {
      const user = users[userIndex];
      const col = findHeaderColumnInBlockMacro(block, 2, user.col, user.col + config.userDataWidth - 1, targetHeader);
      row.push(col < 0 ? "" : choiceToScore(block[11]?.[col]));
    });
  });

  mergeGeneratedTable(target, scene, headers, subheaders, rows);
}

function appendPerceptionFromBlock(target, countryName, scene, block, allUsers) {
  const users = usersInBlock(block, allUsers);
  const config = sceneConfigFromMacro(scene);
  if (!users.length || !config) return;

  const effectsByAnim = new Map();
  config.animations.forEach((anim) => effectsByAnim.set(anim, []));

  users.forEach((user) => {
    config.animations.forEach((anim) => {
      const col = findHeaderColumnInBlockMacro(block, 2, user.col, user.col + config.userDataWidth - 1, anim);
      if (col < 0) return;
      config.perceptionStarts.forEach((rowIndex) => {
        const effect = String(block[rowIndex]?.[col] || "").trim();
        if (effect) addUniqueMacro(effectsByAnim.get(anim), effect);
      });
    });
  });

  const headers = ["国家", "场景", "User"];
  const subheaders = ["", "", ""];
  config.animations.forEach((anim) => {
    effectsByAnim.get(anim).forEach((effect) => {
      headers.push(anim);
      subheaders.push(effect);
    });
  });

  if (headers.length === 3) return;

  const rows = users.map((user) => {
    const row = [countryName, `场景${scene}`, user.name];
    config.animations.forEach((anim) => {
      const col = findHeaderColumnInBlockMacro(block, 2, user.col, user.col + config.userDataWidth - 1, anim);
      effectsByAnim.get(anim).forEach((effect) => {
        row.push(col < 0 ? "" : getPerceptionCodeFromMacroRows(block, col, effect, config.perceptionStarts));
      });
    });
    return row;
  });

  mergeGeneratedTable(target, scene, headers, subheaders, rows);
}

function sceneConfigFromMacro(scene) {
  const configs = {
    1: {
      userDataWidth: 8,
      targetHeaders: ["A--baseline", "B--baseline", "A1", "A2", "A3", "A4", "B1", "B2"],
      displayHeaders: ["A baseline", "B baseline", "A1", "A2", "A3", "A4", "B1", "B2"],
      animations: ["A1", "A2", "A3", "A4", "B1", "B2"],
      perceptionStarts: [13, 17, 21, 25],
    },
    2: {
      userDataWidth: 7,
      targetHeaders: ["A--baseline", "B--baseline", "A1", "A2", "A3", "B1", "B2"],
      displayHeaders: ["A baseline", "B baseline", "A1", "A2", "A3", "B1", "B2"],
      animations: ["A1", "A2", "A3", "B1", "B2"],
      perceptionStarts: [13, 17, 21, 25],
    },
    3: {
      userDataWidth: 9,
      targetHeaders: ["A--baseline", "B--baseline", "A1", "A2", "A3", "A4", "A5", "B1", "B2"],
      displayHeaders: ["A baseline", "B baseline", "A1", "A2", "A3", "A4", "A5", "B1", "B2"],
      animations: ["A1", "A2", "A3", "A4", "A5", "B1", "B2"],
      perceptionStarts: [13, 17, 21, 25],
    },
    4: {
      userDataWidth: 7,
      targetHeaders: ["A--baseline", "B--baseline", "A1", "A2", "B1", "B2", "B3"],
      displayHeaders: ["A baseline", "B baseline", "A1", "A2", "B1", "B2", "B3"],
      animations: ["A1", "A2", "B1", "B2", "B3"],
      perceptionStarts: [13, 17, 21, 25],
    },
    5: {
      userDataWidth: 2,
      targetHeaders: ["A--baseline", "A1"],
      displayHeaders: ["A baseline", "A1"],
      animations: ["A1"],
      perceptionStarts: [13, 17, 21, 25],
    },
  };
  return configs[Number(scene)] || null;
}

function normalizeHeaderKeyMacro(value) {
  return String(value || "")
    .toLowerCase()
    .trim()
    .replace(/\s+/g, "")
    .replace(/[‐‑‒–—―_\-]/g, "");
}

function findHeaderColumnInBlockMacro(block, headerRowIndex, startCol, endCol, targetHeader) {
  const target = normalizeHeaderKeyMacro(targetHeader);
  for (let c = startCol; c <= endCol; c += 1) {
    if (normalizeHeaderKeyMacro(block[headerRowIndex]?.[c]) === target) return c;
  }
  return -1;
}

function addUniqueMacro(list, value) {
  if (!list.some((item) => normalizeFeatureLabel(item) === normalizeFeatureLabel(value))) list.push(displayFeatureLabel(value));
}

function cellHasOneMacro(value) {
  const text = String(value ?? "").trim();
  if (text === "1") return true;
  const num = Number(text);
  return Number.isFinite(num) && num === 1;
}

function getPerceptionCodeFromMacroRows(block, col, effect, perceptionStarts) {
  const targetEffect = normalizeFeatureLabel(effect);
  for (const rowIndex of perceptionStarts) {
    const currentEffect = String(block[rowIndex]?.[col] || "").trim();
    if (normalizeFeatureLabel(currentEffect) !== targetEffect) continue;
    if (cellHasOneMacro(block[rowIndex + 1]?.[col])) return "2";
    if (cellHasOneMacro(block[rowIndex + 2]?.[col])) return "1";
    if (cellHasOneMacro(block[rowIndex + 3]?.[col])) return "0";
    return "";
  }
  return "";
}

function appendRatingFromBlock(target, countryName, scene, block, allUsers) {
  const users = usersInBlock(block, allUsers);
  const config = sceneConfigFromMacro(scene);
  const layout = detectScenarioLayout(block, config, users);
  if (!users.length || !config || !layout) return;

  const headers = ["国家", "场景", "User"];
  const subheaders = ["", "", ""];
  const rows = users.map((user) => [countryName, `场景${scene}`, user.name]);

  config.displayHeaders.forEach((displayHeader, headerIndex) => {
    const targetHeader = config.targetHeaders[headerIndex];
    ["满意度", "Q1", "Q2", "Q3", "Q4", "Q5", "Q6", "Q7"].forEach((metric, metricIndex) => {
      headers.push(displayHeader);
      subheaders.push(metric);
      rows.forEach((row, userIndex) => {
        const user = users[userIndex];
        const col = findHeaderColumnInBlockMacro(block, layout.headerRow, user.col, user.col + config.userDataWidth - 1, targetHeader);
        row.push(col < 0 ? "" : scoreText(block[layout.ratingStartRow + metricIndex]?.[col]));
      });
    });
  });

  mergeGeneratedTable(target, scene, headers, subheaders, rows);
}

function appendChoiceFromBlock(target, countryName, scene, block, allUsers) {
  const users = usersInBlock(block, allUsers);
  const config = sceneConfigFromMacro(scene);
  const layout = detectScenarioLayout(block, config, users);
  if (!users.length || !config || !layout) return;

  const headers = ["国家", "场景", "User"];
  const subheaders = ["", "", ""];
  const rows = users.map((user) => [countryName, `场景${scene}`, user.name]);

  config.targetHeaders.forEach((targetHeader, headerIndex) => {
    if (isBaselineName(targetHeader)) return;
    const baseline = /^b/i.test(targetHeader) ? "B baseline" : "A baseline";
    headers.push(comparisonName(config.displayHeaders[headerIndex], baseline));
    subheaders.push("选择");
    rows.forEach((row, userIndex) => {
      const user = users[userIndex];
      const col = findHeaderColumnInBlockMacro(block, layout.headerRow, user.col, user.col + config.userDataWidth - 1, targetHeader);
      row.push(col < 0 ? "" : choiceToScore(block[layout.choiceRow]?.[col]));
    });
  });

  mergeGeneratedTable(target, scene, headers, subheaders, rows);
}

function appendPerceptionFromBlock(target, countryName, scene, block, allUsers) {
  const users = usersInBlock(block, allUsers);
  const config = sceneConfigFromMacro(scene);
  const layout = detectScenarioLayout(block, config, users);
  if (!users.length || !config || !layout) return;

  const effectStartRows = findPerceptionEffectRows(block, layout.changeRow);
  const effectsByAnim = new Map();
  config.animations.forEach((anim) => effectsByAnim.set(anim, []));

  users.forEach((user) => {
    config.animations.forEach((anim) => {
      const col = findHeaderColumnInBlockMacro(block, layout.headerRow, user.col, user.col + config.userDataWidth - 1, anim);
      if (col < 0) return;
      effectStartRows.forEach((rowIndex) => {
        const effect = displayFeatureLabel(block[rowIndex]?.[col]);
        if (effect) addUniqueMacro(effectsByAnim.get(anim), effect);
      });
    });
  });

  const headers = ["国家", "场景", "User"];
  const subheaders = ["", "", ""];
  config.animations.forEach((anim) => {
    effectsByAnim.get(anim).forEach((effect) => {
      headers.push(anim);
      subheaders.push(effect);
    });
  });
  if (headers.length === 3) return;

  const rows = users.map((user) => {
    const row = [countryName, `场景${scene}`, user.name];
    config.animations.forEach((anim) => {
      const col = findHeaderColumnInBlockMacro(block, layout.headerRow, user.col, user.col + config.userDataWidth - 1, anim);
      effectsByAnim.get(anim).forEach((effect) => {
        row.push(col < 0 ? "" : getPerceptionCodeFromMacroRows(block, col, effect, effectStartRows));
      });
    });
    return row;
  });

  mergeGeneratedTable(target, scene, headers, subheaders, rows);
}

function detectScenarioLayout(block, config, users) {
  if (!config || !users.length) return null;
  const firstUser = users[0];
  let headerRow = -1;
  for (let r = 0; r < Math.min(block.length, 8); r += 1) {
    const found = config.targetHeaders.filter((header) =>
      findHeaderColumnInBlockMacro(block, r, firstUser.col, firstUser.col + config.userDataWidth - 1, header) >= 0
    ).length;
    if (found >= Math.min(2, config.targetHeaders.length)) {
      headerRow = r;
      break;
    }
  }
  if (headerRow < 0) return null;

  const ratingStartRow = headerRow + 2;
  const choiceRow = ratingStartRow + 8;
  const changeRow = findSectionRow(block, choiceRow, /change perception/i);
  return { headerRow, ratingStartRow, choiceRow, changeRow };
}

function findPerceptionEffectRows(block, changeRow) {
  if (changeRow < 0) return [];
  const rows = [];
  for (let r = changeRow; r < block.length; r += 1) {
    const leftText = `${block[r]?.[0] || ""} ${block[r]?.[1] || ""}`.toLowerCase();
    if (/properties/.test(leftText)) rows.push(r);
  }
  return rows;
}

function initParticles() {
  const canvas = document.getElementById("particlesCanvas");
  if (!canvas || window.matchMedia("(prefers-reduced-motion: reduce)").matches) return;
  const ctx = canvas.getContext("2d");
  if (!ctx) return;

  const resizeCanvas = () => {
    canvas.width = window.innerWidth;
    canvas.height = window.innerHeight;
  };
  resizeCanvas();
  window.addEventListener("resize", resizeCanvas);

  const particles = Array.from({ length: 90 }, () => ({
    x: Math.random() * canvas.width,
    y: Math.random() * canvas.height,
    size: Math.random() * 2 + 0.45,
    speedX: (Math.random() - 0.5) * 0.42,
    speedY: (Math.random() - 0.5) * 0.42,
    opacity: Math.random() * 0.45 + 0.12,
  }));

  const resetParticle = (particle) => {
    particle.x = Math.random() * canvas.width;
    particle.y = Math.random() * canvas.height;
    particle.size = Math.random() * 2 + 0.45;
    particle.speedX = (Math.random() - 0.5) * 0.42;
    particle.speedY = (Math.random() - 0.5) * 0.42;
    particle.opacity = Math.random() * 0.45 + 0.12;
  };

  const animate = () => {
    ctx.clearRect(0, 0, canvas.width, canvas.height);
    particles.forEach((particle) => {
      particle.x += particle.speedX;
      particle.y += particle.speedY;
      if (particle.x < 0 || particle.x > canvas.width || particle.y < 0 || particle.y > canvas.height) {
        resetParticle(particle);
      }
      ctx.fillStyle = `rgba(96, 165, 250, ${particle.opacity})`;
      ctx.beginPath();
      ctx.arc(particle.x, particle.y, particle.size, 0, Math.PI * 2);
      ctx.fill();
    });
    requestAnimationFrame(animate);
  };

  animate();
}

initParticles();
render();
