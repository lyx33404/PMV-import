const STORAGE_KEY = "pmv_static_records_v1";
const state = {
  schema: window.PMV_SCHEMA,
  records: {},
  currentKey: null,
  currentTab: "main",
  record: emptyRecord(),
};

const tabDefs = [
  ["main", "主量表"],
  ["pmv", "PMV家庭随访量表"],
  ["life", "生活质量量表"],
  ["bi", "生活自理能力量表"],
  ["zarit", "照顾者负担量表"],
];

const PMV_FIELD_OVERRIDES = {
  c4: {
    choices: [
      ["1", "1 - 存活"],
      ["2", "2 - 死亡"],
    ],
  },
  c8: {
    multi: true,
    otherCode: "9",
    choices: [
      ["1", "1 - 神经肌肉疾病"],
      ["2", "2 - 中枢驱动异常或先天性低通气综合征"],
      ["3", "3 - 颅脑创伤"],
      ["4", "4 - 脊髓损伤/创伤"],
      ["5", "5 - 先天性综合征"],
      ["6", "6 - 上气道"],
      ["7", "7 - 下呼吸道疾病"],
      ["8", "8 - 心脏外科术后"],
      ["9", "9 - 其它"],
    ],
  },
  c10: {
    multi: true,
    otherCode: "8",
    choices: [
      ["1", "1 - 肾上腺素"],
      ["2", "2 - 去甲肾上腺素"],
      ["3", "3 - 多巴胺"],
      ["4", "4 - 多巴酚丁胺"],
      ["5", "5 - 米力农"],
      ["6", "6 - 奥普力农"],
      ["7", "7 - 特利加压素"],
      ["8", "8 - 其它"],
    ],
  },
  c11: { otherCode: "5" },
  c17: { otherCode: "8" },
  c19: { otherCode: "3" },
  c20: { otherCode: "5" },
  c22: { otherCode: "3" },
  c27: {
    group: "E出院后死亡原因",
    otherCode: "6",
    choices: [
      ["1", "1 - 原发病进展"],
      ["2", "2 - 感染并发症"],
      ["3", "3 - 紧急事件（设备原因导致的意外）"],
      ["4", "4 - 气切并发症（气切造口脱落、堵管）"],
      ["5", "5 - 社会因素（识别病情不及时、救治延误）"],
      ["6", "6 - 其它"],
    ],
  },
};

function emptyRecord() {
  return {
    main: {},
    pmv: {},
    life: { age_group: "1-5", answers: {}, total: "0" },
    bi: { answers: {}, total: "0", level: "" },
    zarit: { answers: {}, total: "0", level: "" },
  };
}

function init() {
  state.records = loadRecords();
  renderTabs();
  bindActions();
  renderRecordList();
  render();
  setStatus("浏览器本地保存");
}

function bindActions() {
  document.querySelector("#new-btn").addEventListener("click", newRecord);
  document.querySelector("#save-btn").addEventListener("click", saveRecord);
  document.querySelector("#export-current-btn").addEventListener("click", () => exportExcel(state.currentKey));
  document.querySelector("#export-all-btn").addEventListener("click", () => exportExcel(null));
  document.querySelector("#backup-btn").addEventListener("click", backupJson);
  document.querySelector("#import-file").addEventListener("change", importJson);
  document.querySelector("#search").addEventListener("input", renderRecordList);
}

function loadRecords() {
  try {
    return JSON.parse(localStorage.getItem(STORAGE_KEY) || "{}");
  } catch {
    return {};
  }
}

function persistRecords() {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(state.records));
}

function renderTabs() {
  const tabs = document.querySelector("#tabs");
  tabs.innerHTML = "";
  for (const [id, label] of tabDefs) {
    const button = document.createElement("button");
    button.type = "button";
    button.className = `tab ${state.currentTab === id ? "active" : ""}`;
    button.textContent = label;
    button.addEventListener("click", () => {
      readForm();
      state.currentTab = id;
      renderTabs();
      render();
    });
    tabs.append(button);
  }
}

function renderRecordList() {
  const query = document.querySelector("#search").value.trim().toLowerCase();
  const list = document.querySelector("#record-list");
  const items = Object.entries(state.records)
    .sort(([a], [b]) => a.localeCompare(b, "zh-CN"))
    .map(([key, record]) => ({ key, record, main: record.main || {} }))
    .filter((item) => `${item.key} ${item.main.patient_name || ""} ${item.main.center || ""} ${item.main.visit_date || ""}`.toLowerCase().includes(query));

  document.querySelector("#record-count").textContent = `本地记录 ${Object.keys(state.records).length} 条`;
  list.innerHTML = "";
  if (!items.length) {
    list.innerHTML = `<div class="empty">暂无匹配记录</div>`;
    return;
  }
  for (const item of items) {
    const button = document.createElement("button");
    button.type = "button";
    button.className = `record-item ${item.key === state.currentKey ? "active" : ""}`;
    button.innerHTML = `<strong>${escapeHtml(item.key)} ${escapeHtml(item.main.patient_name || "")}</strong><span>${escapeHtml(item.main.center || "未填写中心")} · ${escapeHtml(item.main.visit_date || "未填写日期")}</span>`;
    button.addEventListener("click", () => loadRecord(item.key));
    list.append(button);
  }
}

function loadRecord(key) {
  readForm();
  state.currentKey = key;
  state.record = normalizeRecord(state.records[key] || emptyRecord());
  render();
  renderRecordList();
  setCurrentRecord();
  toast(`已载入：${key}`);
}

function newRecord() {
  state.currentKey = null;
  state.record = emptyRecord();
  state.currentTab = "main";
  renderTabs();
  render();
  renderRecordList();
  setCurrentRecord();
  setStatus("已新建空白记录");
}

function render() {
  const form = document.querySelector("#form");
  form.innerHTML = "";
  if (state.currentTab === "main") renderFields(form, state.schema.main, state.record.main, "main");
  if (state.currentTab === "pmv") renderFields(form, pmvFields(), state.record.pmv, "pmv");
  if (state.currentTab === "life") renderLife(form);
  if (state.currentTab === "bi") renderScore(form, "bi", "BI总分");
  if (state.currentTab === "zarit") renderScore(form, "zarit", "Zarit总分");
  setCurrentRecord();
}

function renderLife(form) {
  calculateScore("life");
  const switcher = document.createElement("div");
  switcher.className = "life-switch";
  switcher.innerHTML = `
    <strong>年龄版本</strong>
    <label><input type="radio" name="life-age" value="1-5" ${state.record.life.age_group !== "6-15" ? "checked" : ""}> 1-5岁</label>
    <label><input type="radio" name="life-age" value="6-15" ${state.record.life.age_group === "6-15" ? "checked" : ""}> 6-15岁</label>
    <span class="life-total"><strong>总分</strong><span class="score-number" id="life-total-number">${state.record.life.total}</span></span>
  `;
  form.append(switcher);
  switcher.querySelectorAll("input").forEach((input) => {
    input.addEventListener("change", () => {
      readForm();
      state.record.life.age_group = input.value;
      state.record.life.answers = {};
      render();
    });
  });
  const sheetName = state.record.life.age_group === "6-15" ? "生活质量6-15" : "生活质量1-5";
  renderFields(form, lifeFields(sheetName), state.record.life.answers, "life.answers", () => {
    readForm();
    calculateScore("life");
    updateLifeTotalDisplay();
  });
}

function updateLifeTotalDisplay() {
  const total = document.querySelector("#life-total-number");
  if (total) total.textContent = state.record.life.total;
}

function renderScore(form, area, title) {
  calculateScore(area);
  const bar = document.createElement("div");
  bar.className = "scorebar";
  bar.innerHTML = `<strong>${title}</strong><span class="score-number">${state.record[area].total}</span><span>${escapeHtml(state.record[area].level)}</span>`;
  form.append(bar);
  renderFields(form, state.schema[area], state.record[area].answers, `${area}.answers`, () => {
    readForm();
    calculateScore(area);
    render();
  });
}

function renderFields(form, fields, values, path, onChange) {
  const grid = document.createElement("div");
  grid.className = "field-grid";
  let currentGroup = "";
  for (const field of fields) {
    if (field.group && field.group !== currentGroup) {
      currentGroup = field.group;
      const title = document.createElement("div");
      title.className = "section-title";
      title.style.gridColumn = "1 / -1";
      title.textContent = currentGroup;
      grid.append(title);
    }

    const label = document.createElement("label");
    label.className = "field-label";
    label.setAttribute("for", `${path}-${field.key}`);
    label.innerHTML = `${escapeHtml(displayLabel(field.label))}${field.required ? '<span class="required">*</span>' : ""}`;
    grid.append(label);

    const control = createControl(field, values[field.key] || "");
    control.id = `${path}-${field.key}`;
    control.dataset.path = path;
    control.dataset.key = field.key;
    if (onChange) control.addEventListener("change", onChange);
    grid.append(control);
  }
  form.append(grid);
}

function createControl(field, value) {
  if (field.lifeInlineChoices?.length) {
    const select = document.createElement("select");
    select.innerHTML = `<option value=""></option>`;
    for (const [code, label] of field.lifeInlineChoices) {
      const option = document.createElement("option");
      option.value = code;
      option.textContent = label;
      option.selected = String(value || "") === code;
      select.append(option);
    }
    return select;
  }
  if (field.lifeAbility) {
    const select = document.createElement("select");
    select.innerHTML = `
      <option value=""></option>
      <option value="2">能</option>
      <option value="1">偶尔能</option>
      <option value="0">从来不能</option>
    `;
    select.value = String(value || "");
    return select;
  }
  if (field.lifeTwoStep) {
    const box = document.createElement("div");
    box.className = "life-frequency";
    const frequency = document.createElement("select");
    frequency.className = "life-frequency-select";
    frequency.innerHTML = `<option value=""></option>`;
    const frequencyOptions = field.lifeFrequencyOptions?.length
      ? field.lifeFrequencyOptions
      : [
          ["4", "从来没有"],
          ["needs_score", "偶尔有"],
          ["needs_score", "常有"],
        ];
    for (const [code, label] of frequencyOptions) {
      const option = document.createElement("option");
      option.value = code;
      option.textContent = label;
      frequency.append(option);
    }
    const score = document.createElement("select");
    score.className = "life-score-select";
    score.innerHTML = `<option value=""></option>`;
    const scoreOptions = field.lifeScoreOptions?.length
      ? field.lifeScoreOptions
      : [
          ["3", "没事"],
          ["2", "还好"],
          ["1", "不太好"],
          ["0", "不好"],
        ];
    for (const [code, label] of scoreOptions) {
      const option = document.createElement("option");
      option.value = code;
      option.textContent = label;
      score.append(option);
    }
    if (String(value) === "4") {
      frequency.value = "4";
      score.hidden = true;
    } else if (String(value).trim()) {
      frequency.value = "needs_score";
      score.value = String(value);
      score.hidden = false;
    } else {
      score.hidden = true;
    }
    frequency.addEventListener("change", () => {
      score.hidden = frequency.value !== "needs_score";
      if (frequency.value === "4") score.value = "";
      if (frequency.value === "needs_score") score.focus();
    });
    box.append(frequency, score);
    return box;
  }
  if (field.multi) {
    const box = document.createElement("div");
    box.className = "check-grid";
    const selectedItems = parseMultiValue(value);
    const selected = new Set(selectedItems.map((item) => item.code));
    const otherValue = selectedItems.find((item) => item.code === field.otherCode)?.other || "";
    for (const [code, label] of field.choices || []) {
      const item = document.createElement("label");
      item.className = "check-item";
      item.innerHTML = `<input type="checkbox" value="${escapeHtml(code)}" ${selected.has(code) ? "checked" : ""}> <span>${escapeHtml(label)}</span>`;
      if (field.otherCode === code) {
        item.classList.add("with-other");
        const otherInput = document.createElement("input");
        otherInput.className = "other-input";
        otherInput.type = "text";
        otherInput.placeholder = "请填写其它内容";
        otherInput.value = otherValue;
        otherInput.hidden = !selected.has(code);
        item.append(otherInput);
        item.querySelector("input[type='checkbox']").addEventListener("change", (event) => {
          otherInput.hidden = !event.target.checked;
          if (event.target.checked) otherInput.focus();
        });
      }
      box.append(item);
    }
    return box;
  }
  if (field.kind === "text") {
    const textarea = document.createElement("textarea");
    textarea.value = value;
    return textarea;
  }
  if (field.choices && field.choices.length) {
    const select = document.createElement("select");
    const parsed = parseSingleValue(value);
    select.innerHTML = `<option value=""></option>`;
    for (const [code, label] of field.choices) {
      const option = document.createElement("option");
      option.value = code;
      option.textContent = label;
      option.selected = parsed.code === code;
      select.append(option);
    }
    if (!field.otherCode) return select;

    const box = document.createElement("div");
    box.className = "other-select";
    const otherInput = document.createElement("input");
    otherInput.className = "other-input";
    otherInput.type = "text";
    otherInput.placeholder = "请填写其它内容";
    otherInput.value = parsed.code === field.otherCode ? parsed.other : "";
    otherInput.hidden = parsed.code !== field.otherCode;
    select.addEventListener("change", () => {
      otherInput.hidden = select.value !== field.otherCode;
      if (select.value === field.otherCode) otherInput.focus();
    });
    box.append(select, otherInput);
    return box;
  }
  const input = document.createElement("input");
  input.value = value;
  input.type = field.kind === "date" ? "date" : field.kind === "month" ? "month" : "text";
  input.inputMode = field.kind === "number" ? "decimal" : "text";
  return input;
}

function readForm() {
  document.querySelectorAll("[data-path][data-key]").forEach((control) => {
    let value = "";
    if (control.classList.contains("check-grid")) {
      value = Array.from(control.querySelectorAll("input[type='checkbox']:checked"))
        .map((input) => {
          const other = input.closest(".check-item")?.querySelector(".other-input")?.value.trim() || "";
          return formatChoiceValue(input.value, other);
        })
        .join(",");
    } else if (control.classList.contains("life-frequency")) {
      const frequency = control.querySelector(".life-frequency-select")?.value || "";
      value = frequency === "needs_score" ? control.querySelector(".life-score-select")?.value || "" : frequency;
    } else if (control.classList.contains("other-select")) {
      const select = control.querySelector("select");
      const other = control.querySelector(".other-input")?.value.trim() || "";
      value = formatChoiceValue(select.value, other);
    } else {
      value = control.value.trim();
    }
    getPath(state.record, control.dataset.path)[control.dataset.key] = value;
  });
  const checkedAge = document.querySelector("input[name='life-age']:checked");
  if (checkedAge) state.record.life.age_group = checkedAge.value;
  calculateScore("life");
  calculateScore("bi");
  calculateScore("zarit");
}

function getPath(root, path) {
  return path.split(".").reduce((obj, part) => obj[part], root);
}

function calculateScore(area) {
  const total = Object.values(state.record[area].answers || {}).reduce((sum, value) => {
    const number = Number.parseInt(value, 10);
    return Number.isFinite(number) ? sum + number : sum;
  }, 0);
  state.record[area].total = String(total);
  if (area === "bi") {
    state.record[area].level =
      total <= 40 ? "重度依赖" : total <= 60 ? "中度依赖" : total <= 99 ? "轻度依赖" : "无依赖";
  } else if (area === "zarit") {
    state.record[area].level = total < 21 ? "无负担或轻度负担" : total <= 39 ? "中度负担" : "重度负担";
  }
}

function saveRecord() {
  readForm();
  const errors = validateRecord(state.record);
  if (errors.length) {
    toast(`保存失败：\n${errors.slice(0, 8).join("\n")}`);
    return false;
  }
  const key = (state.record.main.record_id || "").trim() || `record_${timestamp()}`;
  if (state.currentKey && state.currentKey !== key) delete state.records[state.currentKey];
  state.record.updated_at = new Date().toISOString().slice(0, 19);
  state.records[key] = structuredClone(state.record);
  state.currentKey = key;
  persistRecords();
  renderRecordList();
  setCurrentRecord();
  setStatus(`已保存：${key}`);
  toast(`保存成功：${key}`);
  return true;
}

function validateRecord(record) {
  const errors = [];
  validateFields(state.schema.main, record.main || {}, errors);
  validateFields(pmvFields(), record.pmv || {}, errors);
  const lifeSheetName = record.life?.age_group === "6-15" ? "生活质量6-15" : "生活质量1-5";
  validateFields(lifeFields(lifeSheetName), record.life?.answers || {}, errors);
  validateFields(state.schema.bi, record.bi?.answers || {}, errors);
  validateFields(state.schema.zarit, record.zarit?.answers || {}, errors);
  return errors;
}

function validateFields(fields, values, errors) {
  for (const field of fields) {
    const value = String(values[field.key] || "").trim();
    if (field.required && !value) errors.push(`${field.label} 为必填项`);
    if (value && field.kind === "number" && !field.choices?.length && Number.isNaN(Number(value))) errors.push(`${field.label} 必须填写数字`);
    if (value && field.choices?.length) {
      const validCodes = new Set(field.choices.map(([code]) => code));
      const selectedCodes = field.multi
        ? parseMultiValue(value).map((item) => item.code)
        : [parseSingleValue(value).code];
      if (!selectedCodes.every((code) => validCodes.has(code))) errors.push(`${field.label} 必须从选项中选择`);
    }
  }
}

function parseSingleValue(value) {
  const text = String(value || "").trim();
  const match = text.match(/^([^：:]+)[：:](.*)$/);
  return match ? { code: match[1].trim(), other: match[2].trim() } : { code: text, other: "" };
}

function parseMultiValue(value) {
  return String(value || "")
    .split(",")
    .map((item) => item.trim())
    .filter(Boolean)
    .map(parseSingleValue);
}

function formatChoiceValue(code, other) {
  if (!code) return "";
  return other ? `${code}：${other}` : code;
}

function exportExcel(key) {
  if (key && !saveRecord()) return;
  const records = key ? { [key]: state.records[key] } : state.records;
  if (!Object.keys(records).length) {
    toast("请先保存至少一条记录");
    return;
  }
  const workbook = buildWorkbook(records);
  downloadText(`PMV_followup_export_${timestamp()}.xls`, workbook, "application/vnd.ms-excel;charset=utf-8");
  toast("Excel 已生成");
}

function buildWorkbook(records) {
  const sheets = [];
  const values = Object.values(records);
  sheets.push(["主量表", state.schema.main, values.map((record) => record.main || {})]);
  sheets.push(["PMV家庭随访量表", pmvFields(), values.map((record) => record.pmv || {})]);
  for (const [group, name] of [
    ["1-5", "生活质量1-5"],
    ["6-15", "生活质量6-15"],
  ]) {
    sheets.push([name, lifeFields(name), values.filter((record) => record.life?.age_group === group).map((record) => record.life?.answers || {})]);
  }
  sheets.push(["BI生活自理能力量表", [...state.schema.bi, { key: "total", label: "总分" }, { key: "level", label: "分级" }], values.map((record) => ({ ...(record.bi?.answers || {}), total: record.bi?.total || "", level: record.bi?.level || "" }))]);
  sheets.push(["照顾者负担量表", [...state.schema.zarit, { key: "total", label: "总分" }, { key: "level", label: "分级" }], values.map((record) => ({ ...(record.zarit?.answers || {}), total: record.zarit?.total || "", level: record.zarit?.level || "" }))]);

  return `<?xml version="1.0"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:o="urn:schemas-microsoft-com:office:office"
 xmlns:x="urn:schemas-microsoft-com:office:excel"
 xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
 <Styles>
  <Style ss:ID="Header"><Font ss:Bold="1" ss:Color="#FFFFFF"/><Interior ss:Color="#0F766E" ss:Pattern="Solid"/><Alignment ss:Horizontal="Center" ss:Vertical="Center" ss:WrapText="1"/></Style>
  <Style ss:ID="Cell"><Alignment ss:Vertical="Top" ss:WrapText="1"/></Style>
 </Styles>
 ${sheets.map(([name, fields, rows]) => worksheetXml(name, fields, rows)).join("")}
</Workbook>`;
}

function worksheetXml(name, fields, rows) {
  return `<Worksheet ss:Name="${xml(name.slice(0, 31))}"><Table>
    <Row>${fields.map((field) => `<Cell ss:StyleID="Header"><Data ss:Type="String">${xml(displayLabel(field.label))}</Data></Cell>`).join("")}</Row>
    ${rows.map((row) => `<Row>${fields.map((field) => `<Cell ss:StyleID="Cell"><Data ss:Type="String">${xml(row[field.key] || "")}</Data></Cell>`).join("")}</Row>`).join("")}
  </Table><AutoFilter x:Range="R1C1:R1C${fields.length}" xmlns="urn:schemas-microsoft-com:office:excel"/></Worksheet>`;
}

function backupJson() {
  readForm();
  downloadText(`PMV_records_backup_${timestamp()}.json`, JSON.stringify(state.records, null, 2), "application/json;charset=utf-8");
}

function importJson(event) {
  const file = event.target.files[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = () => {
    try {
      const imported = JSON.parse(reader.result);
      state.records = imported && typeof imported === "object" ? imported : {};
      persistRecords();
      newRecord();
      renderRecordList();
      toast("备份已导入");
    } catch (error) {
      toast(`导入失败：${error.message}`);
    }
  };
  reader.readAsText(file, "utf-8");
  event.target.value = "";
}

function normalizeRecord(record) {
  return {
    ...emptyRecord(),
    ...record,
    life: { ...emptyRecord().life, ...(record.life || {}) },
    bi: { ...emptyRecord().bi, ...(record.bi || {}) },
    zarit: { ...emptyRecord().zarit, ...(record.zarit || {}) },
  };
}

function pmvFields() {
  return state.schema.pmv
    .filter((field) => !["c1", "c2"].includes(field.key))
    .map((field) => ({ ...field, ...(PMV_FIELD_OVERRIDES[field.key] || {}) }));
}

function displayLabel(label) {
  return String(label || "")
    .replace(/\s*\/\s*\/\s*/g, "")
    .replace(/\s*\/\s*/g, " / ")
    .replace(/\s+/g, " ")
    .trim();
}

function lifeFields(sheetName) {
  return state.schema[sheetName].map((field) => {
    const inlineChoices = parseLifeInlineChoices(field.label);
    const lifeTwoStep = isLifeTwoStepField(field.label);
    return {
      ...field,
      label: cleanLifeLabel(field.label, lifeTwoStep, inlineChoices.length > 0),
      group: cleanLifeGroup(field.group),
      choices: inlineChoices.length ? inlineChoices : field.choices,
      lifeTwoStep,
      lifeAbility: isLifeAbilityField(field.label),
      lifeInlineChoices: inlineChoices,
      lifeFrequencyOptions: lifeTwoStep ? parseLifeFrequencyOptions(field.label) : [],
      lifeScoreOptions: lifeTwoStep ? parseLifeScoreOptions(field.label) : [],
    };
  });
}

function cleanLifeGroup(group) {
  if (!group || group === "题目") return "";
  const text = String(group).trim();
  const match = text.match(/^([一二三四五六七八九十]+、\s*[^0-9/]+?)(?=\d|\/|$)/);
  return match ? match[1].trim() : text;
}

function cleanLifeLabel(label, twoStep = false, ability = false) {
  const text = String(label || "")
    .replace(/^[一二三四五六七八九十]+、\s*[^0-9/]+\/\s*/, "")
    .replace(/^[一二三四五六七八九十]+、\s*[^0-9/]+(?=\d)/, "")
    .trim();
  if (ability) return text.split("/")[0].trim();
  return twoStep ? text.split("/")[0].trim() : text;
}

function isLifeTwoStepField(label) {
  const text = String(label || "");
  return /(?:^|\/)\s*4\s*/.test(text) && /(?:^|\/)\s*3\s*.+?\s*2\s*.+?\s*1\s*.+?\s*0\s*/.test(text);
}

function isLifeAbilityField(label) {
  const text = String(label || "");
  return text.includes("2能") && text.includes("1偶尔能") && text.includes("0从来不能");
}

function parseLifeInlineChoices(label) {
  const text = String(label || "");
  if (isLifeTwoStepField(text)) return [];
  const part = text.split("/").map((item) => item.trim()).at(-1) || "";
  if (!/^2\s*/.test(part)) return [];
  const matches = [...part.matchAll(/([210])\s*([^210]+?)(?=\s*[210]\s*|$)/g)]
    .map((match) => [match[1], `${match[1]} - ${match[2].trim()}`])
    .filter(([, option]) => option.length > 4);
  const codes = new Set(matches.map(([code]) => code));
  return codes.has("2") && codes.has("1") && codes.has("0") ? matches : [];
}

function parseLifeFrequencyOptions(label) {
  const part = String(label || "")
    .split("/")
    .map((item) => item.trim())
    .find((item) => /^4\s*/.test(item));
  if (!part) return [];
  const labels = part.replace(/^4\s*/, "").trim().split(/\s+/).filter(Boolean);
  return labels.length >= 3 ? [["4", labels[0]], ["needs_score", labels[1]], ["needs_score", labels.slice(2).join("")]] : [];
}

function parseLifeScoreOptions(label) {
  const part = String(label || "")
    .split("/")
    .map((item) => item.trim())
    .find((item) => /^3\s*/.test(item) && /\s2\s*/.test(item) && /\s1\s*/.test(item) && /\s0\s*/.test(item));
  if (!part) return [];
  return [...part.matchAll(/([3210])\s*([^3210]+?)(?=\s*[3210]\s*|$)/g)].map((match) => [match[1], match[2].trim()]);
}

function setCurrentRecord() {
  const main = state.record.main || {};
  const title = state.currentKey ? `${state.currentKey} ${main.patient_name || ""}`.trim() : "未选择";
  document.querySelector("#current-record").textContent = `当前记录：${title}`;
}

function setStatus(text) {
  document.querySelector("#save-state").textContent = text;
}

function toast(message) {
  const box = document.querySelector("#toast");
  box.textContent = message;
  box.classList.add("show");
  clearTimeout(toast.timer);
  toast.timer = setTimeout(() => box.classList.remove("show"), 2800);
}

function downloadText(filename, content, type) {
  const blob = new Blob(["\ufeff", content], { type });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = filename;
  document.body.append(link);
  link.click();
  link.remove();
  URL.revokeObjectURL(url);
}

function timestamp() {
  return new Date().toISOString().slice(0, 19).replace(/[-:T]/g, "");
}

function escapeHtml(value) {
  return String(value).replace(/[&<>"']/g, (char) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[char]);
}

function xml(value) {
  return escapeHtml(value);
}

init();
