const state = {
  schema: null,
  records: [],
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

function emptyRecord() {
  return {
    main: {},
    pmv: {},
    life: { age_group: "1-5", answers: {}, total: "0" },
    bi: { answers: {}, total: "0", level: "" },
    zarit: { answers: {}, total: "0", level: "" },
  };
}

async function api(path, options = {}) {
  const response = await fetch(path, {
    headers: { "Content-Type": "application/json", ...(options.headers || {}) },
    ...options,
  });
  if (!response.ok) {
    const text = await response.text();
    try {
      throw new Error(JSON.parse(text).error || text);
    } catch {
      throw new Error(text || response.statusText);
    }
  }
  return response;
}

async function init() {
  const schemaResponse = await api("/api/schema");
  const payload = await schemaResponse.json();
  state.schema = payload.schema;
  renderTabs();
  bindActions();
  await refreshRecords();
  render();
  setStatus("已就绪");
}

function bindActions() {
  document.querySelector("#new-btn").addEventListener("click", newRecord);
  document.querySelector("#save-btn").addEventListener("click", saveRecord);
  document.querySelector("#export-current-btn").addEventListener("click", () => exportExcel(state.currentKey));
  document.querySelector("#export-all-btn").addEventListener("click", () => exportExcel(null));
  document.querySelector("#search").addEventListener("input", renderRecordList);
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

async function refreshRecords() {
  const response = await api("/api/records");
  state.records = (await response.json()).records;
  renderRecordList();
}

function renderRecordList() {
  const query = document.querySelector("#search").value.trim().toLowerCase();
  const list = document.querySelector("#record-list");
  const filtered = state.records.filter((item) =>
    `${item.key} ${item.name} ${item.center} ${item.visit_date}`.toLowerCase().includes(query),
  );
  document.querySelector("#record-count").textContent = `本地记录 ${state.records.length} 条`;
  list.innerHTML = "";
  if (!filtered.length) {
    list.innerHTML = `<div class="empty">暂无匹配记录</div>`;
    return;
  }
  for (const item of filtered) {
    const button = document.createElement("button");
    button.type = "button";
    button.className = `record-item ${item.key === state.currentKey ? "active" : ""}`;
    button.innerHTML = `<strong>${escapeHtml(item.key)} ${escapeHtml(item.name || "")}</strong><span>${escapeHtml(item.center || "未填写中心")} · ${escapeHtml(item.visit_date || "未填写日期")}</span>`;
    button.addEventListener("click", () => loadRecord(item.key));
    list.append(button);
  }
}

async function loadRecord(key) {
  readForm();
  const response = await api(`/api/records/${encodeURIComponent(key)}`);
  const payload = await response.json();
  state.currentKey = payload.key;
  state.record = normalizeRecord(payload.record);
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
  if (state.currentTab === "pmv") renderFields(form, state.schema.pmv, state.record.pmv, "pmv");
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
  if (field.kind === "text") {
    const textarea = document.createElement("textarea");
    textarea.value = value;
    return textarea;
  }
  if (field.choices && field.choices.length) {
    const select = document.createElement("select");
    select.innerHTML = `<option value=""></option>`;
    for (const [code, label] of field.choices) {
      const option = document.createElement("option");
      option.value = code;
      option.textContent = label;
      option.selected = value === code;
      select.append(option);
    }
    return select;
  }
  const input = document.createElement("input");
  input.value = value;
  input.type = field.kind === "date" ? "date" : field.kind === "month" ? "month" : "text";
  input.inputMode = field.kind === "number" ? "decimal" : "text";
  return input;
}

function readForm() {
  document.querySelectorAll("[data-path][data-key]").forEach((control) => {
    const target = getPath(state.record, control.dataset.path);
    if (control.classList.contains("life-frequency")) {
      const frequency = control.querySelector(".life-frequency-select")?.value || "";
      target[control.dataset.key] = frequency === "needs_score" ? control.querySelector(".life-score-select")?.value || "" : frequency;
    } else {
      target[control.dataset.key] = control.value.trim();
    }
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
  const answers = state.record[area].answers || {};
  const total = Object.values(answers).reduce((sum, value) => {
    const number = Number.parseInt(value, 10);
    return Number.isFinite(number) ? sum + number : sum;
  }, 0);
  state.record[area].total = String(total);
  if (area === "bi") {
    state.record[area].level = total <= 40 ? "重度依赖" : total <= 60 ? "中度依赖" : total <= 99 ? "轻度依赖" : "无依赖";
  } else if (area === "zarit") {
    state.record[area].level = total < 21 ? "无负担或轻度负担" : total <= 39 ? "中度负担" : "重度负担";
  }
}

async function saveRecord() {
  readForm();
  try {
    const response = await api("/api/records", {
      method: "POST",
      body: JSON.stringify({ previous_key: state.currentKey, record: state.record }),
    });
    const payload = await response.json();
    state.currentKey = payload.key;
    await refreshRecords();
    setCurrentRecord();
    setStatus(`已保存：${payload.key}`);
    toast(`保存成功：${payload.key}`);
  } catch (error) {
    toast(`保存失败：\n${error.message}`);
  }
}

async function exportExcel(key) {
  readForm();
  try {
    if (key) await saveRecord();
    const response = await api("/api/export", {
      method: "POST",
      body: JSON.stringify({ key }),
    });
    const blob = await response.blob();
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = `PMV_followup_export_${new Date().toISOString().slice(0, 19).replace(/[-:T]/g, "")}.xlsx`;
    document.body.append(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(url);
    toast("Excel 已生成");
  } catch (error) {
    toast(`导出失败：\n${error.message}`);
  }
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

function escapeHtml(value) {
  return String(value).replace(/[&<>"']/g, (char) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[char]);
}

init().catch((error) => {
  setStatus("启动失败");
  toast(error.message);
});
