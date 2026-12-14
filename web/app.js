"use strict";

const $ = (selector) => document.querySelector(selector);
let labels, fields, definitions;
const modes = {
  excel: "Excel 业务方报表", simulation_base: "内置模拟报表 · 基线",
  simulation_changed: "内置模拟报表 · 变更版", custom_base: "自选 Excel 基线",
};
let imported = null;
let report = null;
let agents = [];
let selectedAgent = "";
let agentPoll = null;
let lastPath = "";
const cloudPresets = {
  deepseek: {url: "https://api.deepseek.com", model: "deepseek-flash"},
  gpt: {url: "https://api.openai.com/v1", model: "gpt-5.4-mini"},
};
const defaultCloud = cloudPresets.deepseek;
let cloudConfig = null, serverModel = false, previewTicket = "", previewVersion = 0;
let cloudProfiles = [];

function esc(value) {
  return String(value ?? "").replace(/[&<>"']/g, (character) =>
    ({"&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"})[character]);
}

async function api(path, data) {
  const request = data ? {method: "POST", headers: {"Content-Type": "application/json"}, body: JSON.stringify(data)} : {};
  const response = await fetch(path, request);
  const result = await response.json();
  if (!response.ok) throw new Error(result.error || "请求失败。");
  return result;
}

function fillCloud(values) {
  const vendor = Object.keys(cloudPresets).find(key => values.url === cloudPresets[key].url) || "custom";
  $("#cloud-vendor").value = vendor;
  $("#cloud-url").value = values.url;
  $("#cloud-url").readOnly = vendor !== "custom";
  $("#cloud-model").value = values.model;
  if (vendor === "deepseek") $("#cloud-model").setAttribute("list", "deepseek-models");
  else $("#cloud-model").removeAttribute("list");
  $("#cloud-profiles").value = values.profile_id || "";
  $("#cloud-key").value = "";
  updateKeyHint();
  clearCheck();
}

function selectedProfile() {
  return cloudProfiles.find(p => p.profile_id === $("#cloud-profiles").value);
}

function updateKeyHint() {
  const saved = selectedProfile();
  const same = saved && saved.model === $("#cloud-model").value.trim();
  const typed = $("#cloud-key").value.trim();
  $("#cloud-key").required = !saved;
  $("#cloud-key").placeholder = saved ? "留空沿用已保存的密钥" : "输入此服务商的 API Key";
  $("#cloud-delete").hidden = !same;
  $("#cloud-key-note").textContent = !saved ? "请核对服务地址。切换模型不会删除其他配置。" :
    same ? "密钥已保存。如需更换，请输入新密钥。" :
    "将在同一服务地址下另存模型。留空可沿用所选配置的密钥，原配置保留。";
  $("#cloud-save").textContent = same ? (typed ? "更新密钥并使用" : "使用此配置") : "保存并使用";
}

function listProfiles() {
  const list = $("#cloud-profiles");
  list.replaceChildren(new Option("＋ 添加新配置", ""));
  for (const p of cloudProfiles) {
    list.add(new Option((p.active ? "当前 · " : "") + p.model + " · " + p.url, p.profile_id));
  }
  $("#cloud-clear").hidden = !cloudProfiles.some(p => p.active);
}

async function openCloud() {
  if ($("#whole-preview").disabled) return;
  try {
    cloudProfiles = await api("/api/cloud/profiles");
  } catch (error) {
    window.alert("无法读取本机配置。" + error.message);
    return;
  }
  if ($("#cloud-dialog").open) return;
  listProfiles();
  fillCloud(cloudProfiles.find(p => p.active) || cloudProfiles[0] || defaultCloud);
  $("#cloud-dialog").showModal();
}

function clearPreview() {
  previewVersion++;
  previewTicket = "";
  $("#whole-confirm").hidden = true;
  $("#whole-agree").checked = false;
  $("#whole-send").disabled = true;
  $("#whole-manifest").textContent = "";
  $("#whole-status").textContent = "";
}

function cloudLabel() {
  return cloudConfig ? cloudConfig.model + " · " + cloudConfig.url : "尚未配置 · 默认 DeepSeek " + defaultCloud.model;
}

function updateCloud(config) {
  cloudConfig = config;
  $("#cloud-settings").title = cloudLabel();
  clearPreview();
  $("#model-option").hidden = !(config || serverModel);
  $("#model-target").textContent = config ? cloudLabel() : "使用启动时配置的模型";
  $("#whole-target").textContent = cloudLabel();
  $("#whole-settings").textContent = config ? "切换模型" : "设置云端模型";
  $("#model").checked = false;
  if (imported?.model) {
    imported.model = false;
    $("#rules-note").textContent = "模型配置已更改。本次改用本地 SQL，如需启用新模型请重新导入并勾选模型解析。";
  }
  if (config) selectedAgent = "cloud";
  syncAgentOptions();
}

$("#cloud-settings").onclick = $("#whole-settings").onclick = openCloud;
$("#cloud-profiles").onchange = () => fillCloud(selectedProfile() || defaultCloud);
$("#cloud-vendor").onchange = () => {
  const preset = cloudPresets[$("#cloud-vendor").value];
  fillCloud(cloudProfiles.find(p => p.url === preset?.url) || preset || {url: "", model: ""});
};
$("#cloud-url").oninput = () => {
  $("#cloud-profiles").value = "";
  $("#cloud-key").value = "";
};
$("#cloud-model").oninput = () => {
  const existing = cloudProfiles.find(p => p.url === $("#cloud-url").value.trim() && p.model === $("#cloud-model").value.trim());
  if (existing && existing.profile_id !== $("#cloud-profiles").value) {
    $("#cloud-profiles").value = existing.profile_id;
    $("#cloud-key").value = "";
  }
};
$("#cloud-dialog").onclose = () => { $("#cloud-key").value = ""; clearCheck(); };
$("#cloud-cancel").onclick = () => $("#cloud-dialog").close();
$("#cloud-clear").onclick = () => changeProfile({action: "disable"});
$("#cloud-delete").onclick = () => {
  const profile = selectedProfile();
  if (profile && window.confirm("删除本机保存的 " + profile.model + " 配置和密钥？其他配置会保留。")) {
    changeProfile({action: "delete", profile_id: profile.profile_id});
  }
};

async function changeProfile(payload) {
  clearCheck();
  const form = $("#cloud-form");
  for (const control of form.elements) control.disabled = true;
  try {
    cloudProfiles = await api("/api/cloud/profiles", payload);
    const active = cloudProfiles.find(p => p.active) || null;
    if (active?.profile_id !== cloudConfig?.profile_id) updateCloud(active);
    $("#cloud-dialog").close();
  } catch (error) {
    $("#cloud-error").textContent = error.message;
  } finally {
    for (const control of form.elements) control.disabled = false;
  }
}
let checkVersion = 0;
function clearCheck() {
  checkVersion++;
  $("#cloud-error").textContent = $("#cloud-check").textContent = "";
  $("#cloud-test").disabled = false;
}
$("#cloud-form").oninput = () => { clearCheck(); updateKeyHint(); };
async function checkCloud(test) {
  if (!$("#cloud-form").reportValidity()) return;
  clearCheck();
  const version = checkVersion;
  const config = {url: $("#cloud-url").value.trim(), model: $("#cloud-model").value.trim(),
    profile_id: selectedProfile()?.profile_id, api_key: $("#cloud-key").value.trim()};
  if (!test) {
    if (config.api_key && selectedProfile()?.model === config.model &&
        !window.confirm("确认替换 " + config.model + " 已保存的密钥？")) return;
    await changeProfile({...config, action: "save"});
    return;
  }
  $("#cloud-test").disabled = true;
  $("#cloud-check").textContent = "正在测试连接…";
  try {
    const result = await api("/api/cloud/test", config);
    if (version !== checkVersion) return;
    $("#cloud-check").textContent = "连接和 JSON 测试通过 · " + result.model + "。";
  } catch (error) {
    if (version !== checkVersion) return;
    $("#cloud-check").textContent = "";
    $("#cloud-error").textContent = error.message;
  } finally {
    if (version === checkVersion) $("#cloud-test").disabled = false;
  }
}
$("#cloud-test").onclick = () => checkCloud(true);
$("#cloud-form").onsubmit = (event) => {
  event.preventDefault();
  checkCloud(false);
};

$("#whole-question").oninput = clearPreview;
$("#whole-agree").onchange = () => { $("#whole-send").disabled = !$("#whole-agree").checked || !previewTicket; };
$("#whole-preview").onclick = async () => {
  clearPreview();
  const version = previewVersion;
  const {url, model} = cloudConfig || defaultCloud;
  const status = $("#whole-status");
  status.textContent = "正在本机读取全部工作表…";
  try {
    const result = await api("/api/cloud/preview", {path: imported.path, cloud: {url, model},
      question: $("#whole-question").value});
    if (version !== previewVersion) return;
    previewTicket = result.ticket;
    $("#whole-manifest").innerHTML = "<strong>" + esc(result.file) + " → " + esc(result.model) + " · " +
      esc(result.endpoint) + "</strong><p>" + result.sheets.length + " 张表 · 约 " + Math.ceil(result.bytes / 1024) +
      " KiB 数据 · " + result.batches + " 批 · 共 " + result.calls + " 次 API 请求（含汇总）。预览 10 分钟内有效。</p>" +
      table(["工作表", "可见性", "非空行（含表头）", "可读取的公式"], result.sheets.map(s =>
        cells([s.name, s.visibility, s.rows, s.formulas])));
    $("#whole-confirm").hidden = false;
    $("#whole-agree").disabled = !cloudConfig;
    status.textContent = cloudConfig ? "仅完成本机预览，尚未发送。" : "预览完成。请先设置云端模型和密钥，再重新预览。";
  } catch (error) { if (version === previewVersion) status.textContent = error.message; }
};

function renderCloudAnswer(reply) {
  const findings = reply.findings || [];
  const actions = reply.actions || [];
  const summary = reply.analysis.trim();
  // A provider may still return a long plain-text answer. Only split at a sentence boundary.
  const first = summary.length > 150 && summary.match(/^.{1,140}?[。！？\n]/u);
  const lead = first ? first[0].trim() : summary;
  const rest = first ? summary.slice(first[0].length).trim() : "";
  $("#whole-answer").innerHTML =
    '<header><h3>核心结论</h3><div class="analysis-lead">' + esc(lead) + '</div></header>' +
    (rest ? '<details class="analysis-more"><summary>展开其余分析</summary><div>' + esc(rest) + '</div></details>' : "") +
    (findings.length ? '<section class="analysis-findings"><h4>关键发现</h4><ol>' +
      findings.map(item => '<li><strong>' + esc(item.point) + '</strong>' +
        (item.evidence ? '<div>' + esc(item.evidence) + '</div>' : "") + '</li>').join("") + '</ol></section>' : "") +
    (actions.length ? '<section class="analysis-actions"><h4>建议先做</h4><ul>' +
      actions.map(action => '<li>' + esc(action) + '</li>').join("") + '</ul></section>' : "") +
    (reply.limitation ? '<div class="analysis-limit"><strong>仍需核实</strong>　' + esc(reply.limitation) + '</div>' : "");
}

$("#whole-send").onclick = async () => {
  if (!previewTicket || !cloudConfig || !$("#whole-agree").checked) return;
  const payload = {path: imported.path, question: $("#whole-question").value, cloud: cloudConfig,
    confirmed: true, ticket: previewTicket};
  const source = cloudLabel();
  clearPreview();
  const status = $("#whole-status");
  const controls = ["#whole-preview", "#whole-question", "#add", "#whole-settings", "#cloud-settings",
    "#map-apply", "#run", "#agent-settings"].map($).filter(Boolean);
  controls.forEach(control => { control.disabled = true; });
  $("#whole-result").hidden = true;
  status.textContent = "正在分批请求云端模型，请保留本页。较大的工作簿可能需要几分钟。";
  try {
    const reply = await api("/api/cloud/analyze", payload);
    if (imported.path !== payload.path) return;
    $("#whole-source").textContent = payload.question + "\n" + source + " · " + reply.calls + " 次请求 · 结果仅在本页显示";
    $("#whole-context").open = false;
    renderCloudAnswer(reply);
    $("#whole-result").hidden = false;
    status.textContent = reply.calls > 1 ? "分批分析已完成。跨批去重和精确金额请在本机复核。" : "分析已完成。";
  } catch (error) { status.textContent = error.message; }
  finally { controls.forEach(control => { control.disabled = false; }); }
};

function table(headers, body) {
  return '<div class="table-scroll"><table><thead><tr>' +
    headers.map((value) => '<th scope="col">' + esc(value) + '</th>').join("") +
    "</tr></thead><tbody>" + body.join("") + "</tbody></table></div>";
}

function cells(values) {
  return "<tr>" + values.map((value) => "<td>" + esc(value ?? "—") + "</td>").join("") + "</tr>";
}

function documentProof(proof) {
  const rows = Object.entries(proof || {});
  if (!rows.length) return '<p class="issue">缺少口径原文。</p>';
  return '<details><summary>查看口径原文</summary>' + rows.map(([title, item]) =>
    '<div class="proof"><strong>' + esc(title) + "</strong><p>" + esc(item.text) + "</p><small>" +
    esc(item.cell) + "</small></div>").join("") + "</details>";
}

function promptDetails(prompt) {
  if (!prompt) return "";
  return '<details class="codex-prompt"><summary>生成基线的 Codex 提示词</summary><pre>' + esc(prompt) +
    '</pre><div class="prompt-actions"><button type="button" data-prompt-action="copy">复制提示词</button>' +
    '<button type="button" data-prompt-action="download">下载 TXT</button><span role="status"></span></div></details>';
}

function downloadText(text, type, name) {
  downloadBlob(new Blob([text], {type}), name);
}

function downloadBlob(blob, name) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = name;
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

document.addEventListener("click", async (event) => {
  const button = event.target.closest("[data-prompt-action]");
  if (!button) return;
  const details = button.closest(".codex-prompt");
  const text = details.querySelector("pre").textContent;
  const status = details.querySelector('[role="status"]');
  if (button.dataset.promptAction === "download") {
    downloadText(text, "text/plain;charset=utf-8", "Codex-制作业务基线提示词.txt");
    return;
  }
  try {
    await navigator.clipboard.writeText(text);
    status.textContent = "已复制";
  } catch {
    const range = document.createRange();
    range.selectNodeContents(details.querySelector("pre"));
    window.getSelection().removeAllRanges();
    window.getSelection().addRange(range);
    status.textContent = "已选中提示词，可按 Ctrl+C 复制。";
  }
});

function ruleField(key, value, evidence, source) {
  const {label, options} = fields[key];
  const attrs = 'data-field="' + esc(key) + '"';
  const input = options
    ? "<select " + attrs + '><option value="">待确认</option>' + Object.entries(options).map(([id, text]) =>
      '<option value="' + esc(id) + '"' + (id === String(value) ? " selected" : "") + ">" + esc(text) + "</option>").join("") + "</select>"
    : "<input " + attrs + ' value="' + esc(Array.isArray(value) ? value.join("、") : value) + '">';
  const origin = evidence?.state === "未识别" ?
    '<small data-unparsed>未识别 · ' + (evidence.has_document ? "文档未明确" : "缺少原文") +
      "，当前为" + (value == null || value === "" || value.length === 0 ? "待确认" : source) + "</small>" :
    evidence ? '<small title="' + esc(evidence.cell + " · " + evidence.quote) + '">' +
    (evidence.value == null ? "文档冲突" : "已识别 · " + esc(Array.isArray(evidence.value)
      ? evidence.value.join("、") : options?.[String(evidence.value)] ?? evidence.value)) + "</small>" : "<small>需人工核实</small>";
  return "<label><span>" + esc(label) + origin + "</span>" + input + "</label>";
}

function showInput(data, useModel) {
  if (!data || !Array.isArray(data.sheets) || !Array.isArray(data.months) ||
      !data.rules || typeof data.path !== "string" || typeof data.version !== "string") {
    throw new Error("看板服务没有返回可用的导入结果。请用「启动看板」重新打开后再试。");
  }
  const supportsMapping = Array.isArray(data.roles) && Array.isArray(data.catalog) && Boolean(data.layout);
  const supportsProfile = Array.isArray(data.sheet_names) && data.sheet_names.length > 0;
  const sheetRows = data.sheets.map((sheet) => cells([sheet.role, sheet.name, sheet.rows]));
  if (supportsProfile) {
    const mapped = new Set(data.sheets.map((sheet) => sheet.name));
    for (const name of data.sheet_names) {
      if (!mapped.has(name)) sheetRows.push(cells(["未映射", name, "见数据概览"]));
    }
  }
  const readiness = data.readiness || {};
  const canReconcile = Object.values(readiness).some((metric) => !metric.source && !metric.report);
  imported = {...data, model: useModel, supportsMapping};
  clearPreview();
  $("#whole-book").hidden = false;
  $("#whole-book").open = !canReconcile;
  $("#whole-result").hidden = true;
  $("#whole-answer").textContent = $("#whole-source").textContent = "";
  $("#whole-question").value = $("#whole-question").defaultValue;
  lastPath = data.path;
  $("#empty").hidden = true;
  $("#input-section").hidden = false;
  $("#rules-section").hidden = false;
  $("#results").hidden = true;
  $("#input-section").innerHTML =
    '<div class="section-title"><div><h2 class="file-name">' + esc(data.name) +
    "</h2><p>" + (supportsProfile ? data.sheet_names.length + " 张工作表 · " : "") + data.sheets.length +
    (supportsMapping ? " 张已映射 · " : " 张输入表 · ") +
    (data.months.length ? esc(data.months.at(0)) + " 至 " + esc(data.months.at(-1)) : "尚未识别期间") +
    '</p></div><button id="whole-jump" type="button">云端分析整本 Excel</button></div><details><summary>查看已读入的表</summary>' +
    table(["用途", "工作表", "数据行数"], sheetRows) +
    "</details>" + (supportsProfile ? profilePanel(data, !canReconcile) : "") +
    (supportsMapping ? mappingForm(data) : '<p class="mapping-note">' +
      "当前服务使用旧版导入接口，可继续对账。使用「启动看板」重新打开即可使用工作表与列映射。</p>") +
    promptDetails(data.prompt);
  $("#whole-jump").onclick = () => {
    $("#whole-book").open = true;
    $("#whole-book").scrollIntoView({block: "start"});
  };
  if (supportsMapping) bindMapping(data);
  if (supportsProfile) bindProfile(data);
  $("#custom-baseline").checked = false;
  $("#baseline-path").value = "";
  syncBaseline();
  $("#rules-note").textContent = data.draft_warning || (data.saved?.length
    ? "已载入同一版文档确认过的口径。修改字段后可重新确认。"
    : "核对候选规则后，勾选本次运行的指标。字段旁可查看原文依据，未明确的内容请手动确认。");
  $("#rule-list").innerHTML = Object.entries(labels).map(([metric, label]) =>
    '<article class="rule" data-metric="' + metric + '"><label class="check"><input type="checkbox" class="approved"' +
    (readiness[metric]?.source ? " disabled" : data.saved?.includes(metric) ? " checked" : "") +
    ">确认 " + esc(label) + "</label>" +
    (readiness[metric]?.source || readiness[metric]?.report
      ? '<p class="mapping-note">' + esc(readiness[metric].source || readiness[metric].report) + "</p>" : "") +
    '<div class="rule-fields">' + definitions[metric].rule_fields.map((key) =>
      ruleField(key, data.rules[metric]?.[key], data.extracted?.[metric]?.[key],
        data.saved?.includes(metric) ? "历史确认值" : useModel && !data.draft_warning ? "模型建议值" : "默认值")).join("") +
    "</div>" + documentProof(data.evidence?.[metric]) + "</article>").join("");
  $("#rule-list").querySelectorAll("[data-field]").forEach((control) => {
    control.addEventListener("input", () => {
      control.closest(".rule").querySelector(".approved").checked = false;
      const hint = control.closest("label").querySelector("[data-unparsed]");
      if (hint) hint.textContent = hint.textContent.split("，")[0] + (control.value ? "，已手动修改" : "，待确认");
    });
  });
  $("#sql-schema").textContent = Object.entries({...data.schema, audit_periods: {month: "TEXT"}})
    .map(([key, cols]) => key + " (" + Object.keys(cols).join(", ") + ")").join("\n");
  $("#business-inputs").innerHTML = Object.entries(labels).map(([key, name]) =>
    '<label>' + esc(name) + '<textarea spellcheck="false" data-business="' + key +
    '" rows="3" maxlength="15000" placeholder="SELECT … AS bucket, … AS value FROM … GROUP BY bucket"></textarea></label>').join("");
  $("#business-panel").open = false;
}

function profilePanel(data, open) {
  return '<details id="workbook-profile"' + (open ? " open" : "") + '><summary>数据概览</summary>' +
    '<div class="profile-controls"><label>工作表<select id="profile-sheet">' +
    data.sheet_names.map((name) => option(name, name)).join("") + '</select></label>' +
    '<label>表头行<input type="number" id="profile-header" min="0" max="1048576" placeholder="自动识别"></label>' +
    '<button type="button" id="profile-run">查看概览</button></div>' +
    '<p class="mapping-note">表头留空时自动识别，填 0 表示无表头。</p>' +
    '<div id="profile-output" aria-live="polite"></div></details>';
}

function bindProfile(data) {
  const panel = $("#workbook-profile");
  const target = $("#profile-output");
  const sheet = $("#profile-sheet");
  const header = $("#profile-header");
  const button = $("#profile-run");
  let request = 0;
  async function refresh() {
    if (!header.reportValidity()) return;
    const current = ++request;
    button.disabled = true;
    target.textContent = "正在读取工作表…";
    try {
      const report = await api("/api/profile", {path: data.path, sheet: sheet.value,
        header: header.value ? Number(header.value) : null});
      if (!panel.isConnected || current !== request) return;
      const summary = [[report.rows, "非空数据行"], [report.width, "列数"], [report.missing, "空单元格"],
        [report.duplicates, "重复数据行"]];
      target.innerHTML = '<p class="mapping-note">' +
        (report.header ? "表头为第 " + report.header + " 行" : "按无表头读取") +
        (report.limited ? " · 当前显示前 " + report.scanned + " 行的统计" : "") +
        (report.width > report.columns.length ? " · 显示前 " + report.columns.length + " 列的明细" : "") +
        '</p><div class="stats profile-stats">' +
        summary.map(([count, label]) => '<div class="stat"><strong>' + esc(count.toLocaleString("zh-CN")) +
          "</strong><span>" + label + "</span></div>").join("") + "</div>" +
        (report.columns.length ? table(["列", "字段", "值类型与数量", "空值"], report.columns.map((col) =>
          cells([col.letter, col.name, Object.entries(col.types).map(([key, n]) => key + " " + n).join("、"), col.missing])))
          : "<p>该工作表为空。</p>");
    } catch (error) {
      if (panel.isConnected && current === request) target.textContent = error.message;
    } finally {
      if (panel.isConnected && current === request) button.disabled = false;
    }
  }
  button.addEventListener("click", refresh);
  sheet.addEventListener("change", () => { header.value = ""; refresh(); });
  panel.addEventListener("toggle", () => { if (panel.open && !target.textContent) refresh(); });
  if (panel.open) refresh();
}

function option(value, text, selected = false) {
  return '<option value="' + esc(value) + '"' + (selected ? " selected" : "") + ">" + esc(text) + "</option>";
}

function mappingForm(data) {
  return '<details id="sheet-mapping"' + (data.sheets.length ? "" : " open") +
    '><summary>工作表与列映射</summary><p>可选择任意表名。选择表头行后，展开列映射可指定实际列。</p>' +
    '<div class="mapping-list">' + data.roles.map((role) => {
      const selection = data.layout[role.id];
      return '<section class="mapping-role" data-role="' + role.id + '"><div class="mapping-top">' +
        '<label>' + esc(role.label) + '<select class="map-sheet">' + option("", "未选择") +
        data.catalog.map((sheet) => option(sheet.name, sheet.name, sheet.name === selection?.sheet)).join("") +
        '</select></label><label>表头行<input class="map-header" type="number" min="1" max="1048576" step="1"></label></div>' +
        '<details class="map-fields"><summary>列映射</summary><div class="rule-fields"></div></details></section>';
    }).join("") + '</div><div class="actions"><button type="button" id="map-apply">应用映射</button></div>' +
    '<p class="form-error" id="map-error" role="alert"></p></details>';
}

function keyHeader(value) {
  return String(value ?? "").normalize("NFKC").toLowerCase().replace(/[\s_-]+/g, "");
}

function bindMapping(data) {
  const catalog = new Map(data.catalog.map((sheet) => [sheet.name, sheet.headers]));
  const sections = [...$("#sheet-mapping").querySelectorAll("[data-role]")];
  for (const section of sections) {
    const role = data.roles.find((item) => item.id === section.dataset.role);
    const sheet = section.querySelector(".map-sheet");
    const header = section.querySelector(".map-header");
    let revision = 0;
    function defaults(head) {
      return Object.fromEntries(Object.entries(role.fields).map(([name, aliases]) => {
        const keys = new Set([name, ...aliases].map(keyHeader));
        const indices = head.flatMap((item, index) => keys.has(keyHeader(item)) ? [index + 1] : []);
        return [name, indices.length === 1 ? indices[0] : null];
      }));
    }
    async function drawColumns(preset) {
      const current = ++revision;
      const row = Number(header.value);
      const fields = section.querySelector(".map-fields");
      section.dataset.loading = "";
      let head = catalog.get(sheet.value)?.[row - 1];
      if (!head && sheet.value && row > 0 && header.validity.valid) {
        section.dataset.loading = "yes";
        try {
          const preview = await api("/api/headers", {path: data.path, sheet: sheet.value, row});
          head = preview.headers;
        } catch (error) {
          if (section.isConnected && current === revision) $("#map-error").textContent = error.message;
        }
      }
      if (!section.isConnected || current !== revision) return;
      section.dataset.loading = "";
      head ||= [];
      const columns = preset || defaults(head);
      fields.hidden = !head.length;
      fields.querySelector(".rule-fields").innerHTML = Object.keys(role.fields).map((name) =>
        '<label>' + esc(name) + '<select data-column="' + esc(name) + '">' + option("", "未映射") +
        head.map((label, i) => label ? option(i + 1, (i + 1) + " · " + label, columns[name] === i + 1) : "").join("") +
        "</select></label>").join("");
    }
    function drawHeaders(preset) {
      const heads = catalog.get(sheet.value) || [];
      header.disabled = !heads.length;
      const best = heads.map((row, index) => ({
        row: index + 1, score: Object.values(defaults(row)).filter(Boolean).length,
      })).sort((a, b) => b.score - a.score)[0];
      header.value = preset?.header || best?.row || "";
      drawColumns(preset?.fields);
    }
    sheet.addEventListener("change", () => drawHeaders());
    header.addEventListener("change", () => drawColumns());
    drawHeaders(data.layout[role.id]);
  }
  $("#map-apply").addEventListener("click", async (event) => {
    const button = event.currentTarget, error = $("#map-error");
    if (sections.some((section) => section.dataset.loading)) {
      error.textContent = "正在读取表头，请稍等。";
      return;
    }
    const mapping = {};
    for (const section of sections) {
      const sheet = section.querySelector(".map-sheet").value;
      const header = Number(section.querySelector(".map-header").value);
      const fields = Object.fromEntries([...section.querySelectorAll("[data-column]")].filter((field) => field.value)
        .map((field) => [field.dataset.column, Number(field.value)]));
      mapping[section.dataset.role] = sheet ? {sheet, header, fields} : null;
    }
    const useModel = imported.model;
    const originalCloud = cloudConfig;
    button.disabled = true;
    error.textContent = "";
    try {
      const response = await api("/api/import", {path: imported.path, document: imported.document, model: useModel, mapping,
        ...(useModel && cloudConfig ? {cloud: cloudConfig} : {})});
      if (useModel && originalCloud !== cloudConfig) throw new Error("模型设置已变化，请重新导入。");
      showInput(response, useModel);
      $("#sheet-mapping").open = true;
    } catch (problem) {
      error.textContent = problem.message;
    } finally {
      button.disabled = false;
    }
  });
}

function rulesFromForm() {
  const rules = {};
  for (const row of $("#rule-list").querySelectorAll(".rule")) {
    if (!row.querySelector(".approved").checked) continue;
    const values = {};
    for (const input of row.querySelectorAll("[data-field]")) {
      const key = input.dataset.field;
      const value = input.value.trim();
      if (fields[key].type === "boolean") values[key] = value === "" ? null : value === "true";
      else if (fields[key].type === "list") values[key] = value.split(/[、,，]/).map((part) => part.trim()).filter(Boolean);
      else values[key] = value || null;
    }
    rules[row.dataset.metric] = values;
  }
  return rules;
}

function detail(label, sql) {
  return sql ? "<details><summary>" + esc(label) + "</summary><pre>" + esc(sql) + "</pre></details>" : "";
}

function causeGroups(metric, result) {
  if (result.blocked) return [];
  const groups = [];
  const {rows, conflict, overrides} = result;
  const numeric = rows.filter((row) => row.status === "数值偏差");
  function add(kind, title, buckets, description, sql) {
    groups.push({kind, title, buckets, description, sql});
  }
  for (const item of conflict) {
    const {label: title, options} = fields[item.field];
    const display = (value) => options?.[String(value)] || value;
    add("已确认", title + "的规则不同", numeric.map((row) => row.bucket),
      "已确认口径为「" + display(item.expected) + "」，模拟报表为「" + display(item.reported) + "」。" +
      (numeric.length ? "" : "本次数据上没有数值差异。"), result.actual_sql);
  }
  const changes = Object.entries(overrides);
  if (changes.length) {
    add("已确认", "模拟报表直接改值", changes.map(([bucket]) => bucket),
      changes.map(([bucket, change]) => bucket + "由 " + change.before + " 改为 " + change.after + "。").join(" "));
  }
  for (const item of result.hypotheses || []) {
    if (item.matched?.length) {
      add("可复现", item.title, item.matched,
        "替换这一项规则后可得到相同报表值。业务方的实际取数逻辑待确认。", item.sql);
    } else if (item.closer?.length) {
      add("排查线索", item.title, item.closer,
        "单独调整该规则后，" + item.tested + " 个可比异常中有 " + item.closer.length +
        " 个差距缩小。仍有剩余差额，建议核对取数逻辑。", item.sql);
    }
  }
  if (result.aliases?.links.length) {
    const {links, sql} = result.aliases;
    add("源表证据", "报表分组与标准品类不一致", [...new Set(links.map((link) => link.alias))],
      links.map((link) => link.alias + " → " + link.standard + "（" + link.rows + " 行明细）").join("、") + "。", sql);
  }
  const explained = new Set(groups.filter((group) => group.kind !== "排查线索").flatMap((group) => group.buckets));
  const residual = numeric.filter((row) => !explained.has(row.bucket));
  if (residual.length) add("待定位", "尚未完整复现的数值偏差", residual.map((row) => row.bucket), definitions[metric].next_check);
  const statuses = new Set(rows.map((row) => row.status).filter((status) => !["通过", "数值偏差"].includes(status)));
  for (const status of statuses) {
    const remaining = rows.filter((row) => row.status === status && !explained.has(row.bucket));
    if (remaining.length) {
      add("待定位", status, remaining.map((row) => row.bucket), remaining[0].reason || definitions[metric].next_check);
    }
  }
  return groups;
}

function causeOverview(causes) {
  return Object.entries(labels).filter(([metric]) => causes[metric].length).map(([metric, label]) =>
    '<article class="cause-panel"><h4>' + esc(label) + "</h4>" + causes[metric].map((group, index) =>
      '<details class="cause"><summary><span class="cause-kind" data-kind="' + esc(group.kind) + '">' + esc(group.kind) +
      "</span><strong>" + esc(group.title) + '</strong><span class="cause-count">' +
      (group.buckets.length ? group.buckets.length + " 组" : "规则") + "</span></summary>" +
      '<div class="cause-body"><p>' + esc(group.description) + "</p>" +
      (group.buckets.length
        ? '<p class="cause-buckets">' + esc(group.buckets.join("、")) + "</p>" +
          '<button type="button" data-cause="' + metric + ":" + index + '">筛查这 ' +
            group.buckets.length + " 组</button>" : "") +
      detail(group.kind === "源表证据" ? "定位 SQL" : "查看 SQL", group.sql) +
      "</div></details>").join("") + "</article>").join("");
}

function auditRows(result) {
  const magnitude = (row) => row.difference == null ? -1 : Math.abs(row.difference);
  return Object.entries(labels).flatMap(([metric]) => (result.metrics[metric].rows || [])
    .map((row) => ({...row, metric, severity: row.severity ??
      (row.status === "通过" ? "正常" : row.status === "数值偏差" ? "重要" : "阻断")})))
    .sort((a, b) => magnitude(b) - magnitude(a));
}

function drilldownRow(row) {
  const detail = row.drilldown;
  if (!detail) return "";
  const label = row.metric === "conversion" ? "会话 ID" : "订单 ID";
  const entries = detail.items.map((item) => cells([item.id,
    item.value.toLocaleString("zh-CN", {maximumFractionDigits: row.metric === "conversion" ? 10 : 6})]));
  return '<tr><td colspan="9"><details class="drilldown"><summary>' + esc(detail.measure) +
    " · " + entries.length + " 条明细</summary><p>" + esc(detail.note) + "</p>" +
    (entries.length ? table([label, detail.measure + "（按绝对值降序）"], entries) : "") +
    "</details></td></tr>";
}

function previousJudgment(row) {
  const old = row.previous_judgment;
  return old ? "上次 #" + old.run_id + " · " + old.verdict + " " + old.note + "（仅供参考）" : "";
}

function judgmentCell(row, index, editable) {
  const value = row.judgment?.verdict;
  return '<td class="judgment">' + (editable
    ? '<button type="button" data-judge="' + index + '">' + esc(value || "标注") + "</button>"
    : esc(value || "—")) + "<small>" + esc(row.judgment?.note) + "</small><small>" +
    esc(previousJudgment(row)) + "</small></td>";
}

function detailTable(rows, showDetails = true) {
  if (!rows.length) return "<p>没有符合条件的分组。</p>";
  return table(["指标", "分组", "报表值", "重算值", "偏差", "状态", "级别", "报表单元格", "人工判定"], rows.map((row, index) => {
    const number = (value) => typeof value === "number"
      ? value.toLocaleString("zh-CN", {minimumFractionDigits: definitions[row.metric].precision, maximumFractionDigits: definitions[row.metric].precision})
      : value ?? "—";
    return '<tr><td>' + esc(labels[row.metric]) + "</td><td>" + esc(row.bucket) + "</td>" +
      [row.reported, row.expected, row.difference].map((value) => '<td class="number">' + esc(number(value)) + "</td>").join("") +
      '<td class="' + (row.status === "通过" ? "fine" : "issue") + '">' + esc(row.status) +
      "</td><td>" + esc(row.severity) + "</td><td>" + esc(row.cells.join("、") || "—") + "</td>" +
      judgmentCell(row, index, showDetails) + "</tr>" +
      (row.unit_warning ? '<tr><td colspan="9" class="issue">' + esc(row.unit_warning) + "</td></tr>" : "") +
      (showDetails ? drilldownRow(row) : "");
  }));
}

function renderMetricEvidence(metric, result) {
  return '<article class="evidence-item"><h4>' + esc(labels[metric]) + "</h4>" +
    (result.blocked ? '<p class="issue">' + esc(result.blocked) + "</p>" : "") +
    documentProof(result.evidence) + detail("校验 SQL", result.sql) +
    detail("模拟报表 SQL", result.actual_sql) + "</article>";
}

function bindFilters(rows, causes) {
  const metric = $("#filter-metric");
  const status = $("#filter-status");
  const severity = $("#filter-severity");
  const search = $("#filter-search");
  let selectedCause = null;
  let visible = [];
  let exporting = false;
  const exportButton = $("#export-excel");
  $("#audit-rows").addEventListener("click", (event) => {
    const button = event.target.closest("[data-judge]");
    if (!button) return;
    const row = visible[Number(button.dataset.judge)];
    const run = report, dialog = $("#verdict-dialog");
    $("#verdict-title").textContent = labels[row.metric] + " · " + row.bucket;
    $("#verdict-previous").textContent = previousJudgment(row);
    $("#verdict-choice").value = row.judgment?.verdict || "";
    $("#verdict-note").value = row.judgment?.note || "";
    $("#verdict-error").textContent = "";
    $("#verdict-cancel").onclick = () => dialog.close();
    $("#verdict-form").onsubmit = async (submit) => {
      submit.preventDefault();
      const save = submit.target.querySelector('[type="submit"]');
      save.disabled = true;
      try {
        const saved = await api("/api/verdict", {run_id: run.id, metric: row.metric, bucket: row.bucket,
          verdict: $("#verdict-choice").value, note: $("#verdict-note").value});
        run.metrics[row.metric].rows.find((item) => item.bucket === row.bucket).judgment = saved;
        row.judgment = saved;
        dialog.close();
        if (run === report) refresh();
      } catch (error) {
        $("#verdict-error").textContent = error.message;
      } finally {
        save.disabled = false;
      }
    };
    dialog.showModal();
  });
  function refresh() {
    const term = search.value.trim().toLowerCase();
    const matches = rows.filter((row) =>
      (!metric.value || row.metric === metric.value) &&
      (!severity.value || row.severity === severity.value) &&
      (!status.value || (status.value === "issues" ? row.status !== "通过" : row.status === status.value)) &&
      (!term || [row.bucket, ...row.cells].some((value) => value.toLowerCase().includes(term))) &&
      (!selectedCause || (selectedCause.buckets.has(row.bucket) && row.metric === selectedCause.metric)));
    $("#filter-count").textContent = "显示 " + matches.length + " / " + rows.length + " 组";
    $("#active-cause").textContent = selectedCause ? "原因筛选 · " + selectedCause.title : "";
    $("#audit-rows").innerHTML = detailTable(matches);
    visible = matches;
    exportButton.disabled = exporting || visible.length === 0;
  }
  metric.addEventListener("change", () => { selectedCause = null; refresh(); });
  status.addEventListener("change", refresh);
  severity.addEventListener("change", () => {
    if (severity.value === "正常" && status.value === "issues") status.value = "";
    refresh();
  });
  search.addEventListener("input", refresh);
  $("#clear-filters").addEventListener("click", () => {
    metric.value = "";
    status.value = "";
    severity.value = "";
    search.value = "";
    selectedCause = null;
    refresh();
  });
  $("#results").querySelectorAll("[data-cause]").forEach((button) => {
    button.addEventListener("click", () => {
      const [key, index] = button.dataset.cause.split(":");
      const group = causes[key][Number(index)];
      selectedCause = {metric: key, title: group.title, buckets: new Set(group.buckets)};
      metric.value = key;
      severity.value = "";
      search.value = "";
      status.value = "";
      refresh();
      $("#audit-detail-heading").focus();
    });
  });
  exportButton.addEventListener("click", async () => {
    const id = report.id;
    const selection = visible.map((row) => [row.metric, row.bucket]);
    const message = $("#export-status");
    exporting = true;
    exportButton.disabled = true;
    message.textContent = "";
    try {
      const response = await fetch("/api/export", {method: "POST", headers: {"Content-Type": "application/json"},
        body: JSON.stringify({run_id: id, selection})});
      if (!response.ok) throw new Error((await response.json()).error);
      downloadBlob(await response.blob(), "稽核筛查结果-" + id + ".xlsx");
      message.textContent = "已导出 " + selection.length + " 组";
    } catch (error) {
      message.textContent = error.message;
    } finally {
      exporting = false;
      exportButton.disabled = visible.length === 0;
    }
  });
  refresh();
}

function agentPanel() {
  return '<details class="report-extra" id="agent-panel"' + (agents.length ? " open" : "") +
    '><summary>Agent 原因复核</summary><div id="agent-controls" class="agent-actions"' +
    (agents.length ? "" : " hidden") + '><label>Agent<select id="agent-provider"></select></label>' +
    '<button type="button" class="primary" id="agent-start">后台分析并回填</button></div>' +
    '<p id="agent-destination" class="agent-status"></p><div id="cloud-config" class="cloud-config" hidden>' +
    '<p id="agent-target"></p><button type="button" id="agent-settings">设置或切换云端模型</button></div>' +
    '<div id="agent-prior"></div><div id="agent-output" class="agent-status" aria-live="polite"></div>' +
    '<details id="agent-transfer"><summary>手动传递任务</summary><button type="button" id="agent-task">下载复核任务</button>' +
    '<label for="agent-json">将 Agent 的 JSON 结果粘贴到这里</label>' +
    '<textarea id="agent-json" spellcheck="false"></textarea><button type="button" id="agent-import">整合到当前报告</button>' +
    '<p id="agent-error" class="form-error" role="alert"></p></details></details>';
}

function syncAgentOptions() {
  const control = $("#agent-provider");
  if (!control) return;
  if (!agents.some((item) => item.id === selectedAgent)) selectedAgent = agents[0]?.id || "";
  control.innerHTML = agents.map((item) => '<option value="' + esc(item.id) + '">' + esc(item.label) + "</option>").join("");
  control.value = selectedAgent;
  $("#agent-controls").hidden = !agents.length;
  $("#cloud-config").hidden = selectedAgent !== "cloud";
  $("#agent-target").textContent = cloudLabel();
  $("#agent-destination").textContent = selectedAgent === "workbuddy"
    ? "提交偏差汇总和证据至 WorkBuddy。原始 Excel 和订单明细留在本机。"
    : selectedAgent === "cloud" ? "此处仅发送偏差汇总和证据。如需分析全部工作表，请在读入文件后展开「云端分析整本 Excel」。" : "";
}

function bindAgent(id) {
  clearTimeout(agentPoll);
  const start = $("#agent-start"), output = $("#agent-output"), error = $("#agent-error");
  const provider = $("#agent-provider");
  $("#agent-settings").onclick = openCloud;
  syncAgentOptions();
  provider.addEventListener("change", () => {
    selectedAgent = provider.value;
    syncAgentOptions();
  });
  function render(state) {
    if (report?.id !== id || !output.isConnected) return;
    clearTimeout(agentPoll);
    start.disabled = state.status === "running";
    provider.disabled = state.status === "running";
    $("#agent-prior").innerHTML = Object.values(state.previous_decisions || {}).map((d) =>
      '<p class="mapping-note">' + esc(labels[d.metric]) + " · 上次对该指标结论的处理是" +
      esc(d.decision) + "（#" + esc(d.run_id) + "，仅供参考）</p>").join("");
    if (state.status === "running") {
      output.textContent = (state.source || "Agent") + " 正在后台整理原因，可以继续使用看板。";
      agentPoll = setTimeout(refresh, 1700);
    } else if (state.status === "done") {
      output.innerHTML = '<p>复核来源 · ' + esc(state.source) + '</p>' +
        state.items.map((item, index) => '<article class="agent-result" data-index="' + index +
        '" data-rejected="' + (item.review?.decision === "驳回") + '"><strong>' + esc(labels[item.metric]) +
        '</strong>' + (item.confidence ? ' <span class="agent-confidence">置信度　' + esc(item.confidence) + '</span>' : '') +
        '<p class="agent-assessment">' + esc(item.assessment) + '</p><p><strong>优先核对</strong>　' + esc(item.next_check) +
        '</p><details class="agent-evidence"><summary>查看证据（' + item.evidence_ids.length + '）</summary><ul>' +
        item.evidence_ids.map(key => '<li>' + esc(key) +
          (state.evidence_states?.[key] ? " · " + esc(state.evidence_states[key]) : "") + '</li>').join("") + '</ul></details>' +
        (item.review ? '<p><strong>' + (item.review.decision === "驳回" ? "已驳回" :
          "人工复核后 · " + esc(item.review.decision)) + "</strong> " + esc(item.review.final_assessment) + "</p>" : "") +
        '<div class="decision-editor"><label hidden>修改后的结论<textarea rows="3" maxlength="1000"></textarea></label>' +
        '<input aria-label="复核备注" placeholder="复核备注（可选，仅本机保存）" maxlength="1000" value="' +
        esc(item.review?.note) + '"><div class="agent-actions">' +
        ["采纳", "修改后采纳", "驳回"].map((action) => '<button type="button" data-decision="' + action + '">' +
          action + "</button>").join("") + '</div><p class="form-error" role="alert"></p></div></article>').join("");
      output.onclick = async (event) => {
        const button = event.target.closest("[data-decision]");
        if (!button) return;
        const article = button.closest(".agent-result");
        const item = state.items[Number(article.dataset.index)];
        const edited = article.querySelector("textarea");
        const action = button.dataset.decision;
        if (action === "修改后采纳" && edited.parentElement.hidden) {
          edited.parentElement.hidden = false;
          edited.value = item.review?.final_assessment || item.assessment;
          button.textContent = "保存修改并采纳";
          edited.focus();
          return;
        }
        button.disabled = true;
        try {
          render(await api("/api/agent/decision", {run_id: id, task_id: state.task_id, metric: item.metric,
            original_assessment: item.assessment, decision: action, final_assessment: edited.value,
            note: article.querySelector("input").value}));
        } catch (problem) {
          article.querySelector(".form-error").textContent = problem.message;
          button.disabled = false;
        }
      };
    } else if (state.status === "failed") {
      output.textContent = state.error;
    } else {
      output.textContent = agents.length ? "提交当前报告的偏差汇总和证据，分析完成后自动回填。"
        : "当前没有检测到可调用的 Agent。";
    }
  }
  async function refresh() {
    try { render(await api("/api/agent/status/" + id)); }
    catch (problem) { if (output.isConnected) output.textContent = problem.message; }
  }
  start.addEventListener("click", async () => {
    error.textContent = "";
    const job = {run_id: id, provider: provider.value};
    if (provider.value === "cloud") {
      if (!cloudConfig) { openCloud(); return; }
      job.cloud = cloudConfig;
    }
    start.disabled = true;
    try { render(await api("/api/agent/run", job)); }
    catch (problem) { start.disabled = false; output.textContent = problem.message; }
  });
  $("#agent-task").addEventListener("click", async () => {
    try {
      const task = await api("/api/agent/task/" + id);
      downloadText(task.prompt, "text/plain;charset=utf-8", "Codex-偏差复核任务-" + id + ".txt");
    } catch (problem) { output.textContent = problem.message; }
  });
  $("#agent-import").addEventListener("click", async () => {
    const input = $("#agent-json");
    error.textContent = "";
    let value;
    try { value = JSON.parse(input.value); }
    catch { error.textContent = "请粘贴完整的 JSON 对象。"; return; }
    try {
      render(await api("/api/agent/import", {run_id: id, result: value}));
      input.value = "";
    } catch (problem) { error.textContent = problem.message; }
  });
  refresh();
}

function reviewOverview(result, rows) {
  const checks = result.checks || [];
  const changes = result.rule_changes || [];
  const chosen = Object.keys(labels).filter((metric) => result.rules[metric]);
  const docs = chosen.flatMap((key) => Object.entries(result.metrics[key].document_fields || {})
    .map(([field, item]) => {
      const value = result.rules[key][field];
      return cells([labels[key], fields[field].label, item.state,
        Array.isArray(value) ? value.join("、") : fields[field].options?.[String(value)] ?? value,
        item.cell ? item.cell + " · " + item.quote : (item.has_document ? "文档未明确" : "缺少本指标原文") +
          (item.matches_default ? "，当前与本地默认值一致" : "，请核实本次取值")]);
    }));
  const missing = chosen.flatMap((key) => Object.entries(result.metrics[key].document_fields || {})
    .filter(([, item]) => item.state === "未识别").map(([field]) => labels[key] + " · " + fields[field].label));
  const overview = chosen.map((metric) => {
    const groups = rows.filter((row) => row.metric === metric);
    const failures = groups.filter((row) => row.status !== "通过");
    const value = failures.find((row) => row.difference != null);
    const code = result.metrics[metric].sql_checks?.business;
    const codeResult = code?.error ? "未完成" : !code ? "未提供" :
      code.rule.different ? "与口径有差异" : code.report.different ? "与报表有差异" : "结果一致";
    return cells([labels[metric], groups.length ? failures.length + " / " + groups.length : "未完成",
      value ? value.bucket + " · " + value.difference : "—", codeResult +
        (code?.fingerprint ? " · 指纹 " + code.fingerprint + "（原文仅存本机）" : "")]);
  });
  const examples = chosen.flatMap((key) => (result.metrics[key].sql_checks?.business?.examples || [])
    .map((sample) => cells([labels[key], sample.bucket, sample.reported, sample.sql, sample.expected,
      sample.rule_check, sample.report_check])));
  return '<section class="report-section overview"><h3>指标核对</h3>' +
    table(["指标", "异常 / 全部分组", "最大偏差所在组 · 差额", "业务 SQL"], overview) +
    (docs.length ? "<details><summary>文档核对 · 未识别 " + missing.length + " 项</summary>" +
      table(["指标", "字段", "状态", "本次取值", "原文依据或待核实项"], docs) + "</details>" +
      (missing.length ? '<p class="mapping-note">未识别字段　' + esc(missing.join("、")) + "</p>" : "") : "") +
    (checks.length ? '<div class="check-list">' + checks.map((c) => '<p><strong>' +
      esc(labels[c.metric]) + " · " + esc(c.category) + "</strong>" + esc(c.message) + "</p>").join("") + "</div>" : "") +
    (examples.length ? '<details><summary>查看业务 SQL 差异样例（每项最多 20 组）</summary>' +
      table(["指标", "分组", "报表", "业务 SQL", "确认口径重算", "SQL 对口径", "SQL 对报表"], examples) + "</details>" : "") +
    (changes.length ? '<h3>口径变更 · ' + changes.length + ' 项</h3>' +
      table(["指标", "上次运行", "变更前 → 变更后"], changes.map((c) =>
        cells([labels[c.metric], "#" + c.baseline_id, c.description]))) : "") + "</section>";
}

function showReport(result) {
  report = result;
  const root = $("#results");
  const metrics = Object.values(result.metrics);
  const rows = auditRows(result);
  const causes = Object.fromEntries(Object.keys(labels).map((metric) => [metric, causeGroups(metric, result.metrics[metric])]));
  const important = rows.filter((row) => row.severity === "重要").length;
  const notices = rows.filter((row) => row.severity === "提示").length;
  const conflicts = metrics.reduce((sum, value) => sum + (value.conflict?.length || 0) +
    (value.document_issues || []).filter((item) => item.field && (item.value != null || item.state === "文档冲突")).length +
    Object.values(value.sql_checks || {}).filter((item) => item.rule?.different).length, 0);
  const issues = metrics.flatMap((value) => value.rows || []).filter((row) => !["通过", "数值偏差"].includes(row.status)).length;
  const partial = result.uncompared.length > 0;
  const driftCount = !result.baseline && !result.drift.length ? "无可比基线" :
    partial && !result.drift.length ? "未完全比较" : result.drift.length;
  const stats = [[important, "重要偏差"], [notices, "提示"], [conflicts, "口径与代码差异"],
    [issues, "分组与格式问题"], [driftCount, partial && result.baseline ? "漂移（部分分组）" : "漂移"]];
  const baseline = result.baseline ? "基线 #" + (result.baseline_ids || [result.baseline]).join("、#") +
    (result.baseline_name ? " · " + result.baseline_name : "") :
    result.mode === "custom_base" ? "作为自选基线保存" : "无可比基线";
  const drift = result.drift.length
    ? table(["指标", "分组或变更", "基线编号", "基线状态或指纹", "当前状态或指纹", "基线重算值", "当前重算值", "基线报表值", "当前报表值", "基线差值", "当前差值"],
      result.drift.map((row) => cells([labels[row.metric], row.bucket, row.baseline_id ?? result.baseline,
        row.before, row.after, row.before_expected, row.after_expected,
        row.before_reported, row.after_reported, row.before_delta, row.after_delta])))
    : "<p>" + (!result.baseline ? "找到可比的历史运行后将显示漂移。" :
      partial ? "部分结果缺少可比基线，已比较的分组没有变化。" : "可对比的校验结果没有变化。") + "</p>";
  const skipped = partial ? '<p class="mapping-note">未进入漂移比较 · ' +
    esc(result.uncompared.map((metric) => {
      const groups = result.uncompared_groups?.[metric];
      return labels[metric] + (groups?.length ? "（" + groups.length + " 组）" : "");
    }).join("、")) + "</p>" : "";
  const risks = result.risks.map((risk) => "<article><p><strong>" + esc(risk.title) + "</strong> · " +
    esc(risk.count) + " 处</p>" + detail("定位 SQL", risk.sql) + "</article>").join("");
  const statuses = [...new Set(rows.map((row) => row.status))];
  const statusOption = (value, text, selected = false) =>
    '<option value="' + esc(value) + '"' + (selected ? " selected" : "") + ">" + esc(text) + "</option>";
  const filters = '<div id="audit-filters" class="audit-filters"><label>指标<select id="filter-metric">' +
    statusOption("", "全部指标") + Object.entries(labels).map(([metric, label]) => statusOption(metric, label)).join("") +
    '</select></label><label>状态<select id="filter-status">' + statusOption("", "全部状态") +
    statusOption("issues", "仅异常", important + notices + issues > 0) +
    statuses.map((status) => statusOption(status, status)).join("") +
    '</select></label><label>级别<select id="filter-severity">' + statusOption("", "全部级别") +
    ["阻断", "重要", "提示", "正常"].map((level) => statusOption(level, level)).join("") +
    '</select></label><label>查找分组<input type="search" id="filter-search" placeholder="月份、品类或单元格"></label>' +
    '<button id="clear-filters" type="button">重置</button></div>';
  root.innerHTML = '<div class="section-title"><div><h2>稽核报告</h2><p>#' + result.id + " · " +
    esc(modes[result.mode]) + " · " + esc(result.engine) + " · " + esc(baseline) + "</p><p>" +
    esc(result.name) + " · " + esc(localTime(result.created)) + "</p></div>" +
    '<div class="report-actions"><a class="md-export" href="/api/markdown/' + result.id +
    '" download>导出 Markdown</a><button type="button" id="download">导出 HTML</button></div></div><div class="stats">' +
    stats.map(([number, label]) => '<div class="stat"><strong>' + number + "</strong><span>" + label + "</span></div>").join("") +
    '</div>' + skipped + reviewOverview(result, rows) +
    '<details class="report-extra"' + (result.drift.length ? " open" : "") + '><summary>漂移记录 · ' + driftCount +
    (typeof driftCount === "number" ? " 条" : "") + "</summary>" + drift +
    '</details><details class="report-extra"' + (result.risks.length ? " open" : "") + '><summary>源表风险 · ' + result.risks.length +
    " 类</summary>" + (risks || "<p>已启用的源表风险检查未命中。</p>") + '</details>' +
    '<section class="report-section"><h3>原因与排查线索</h3><div id="cause-overview" class="cause-overview">' +
    (causeOverview(causes) || (rows.length ? "<p>已产出的分组没有发现数值偏差。请另行核对文档与代码检查项。</p>" :
      '<p class="issue">没有产出可对账的分组，请先处理未完成的指标。</p>')) +
    '</div></section><section class="report-section"><div class="report-detail-title">' +
    '<h3 id="audit-detail-heading" tabindex="-1">对账明细</h3><button type="button" id="export-excel">导出筛查 Excel</button></div>' +
    (rows.some((row) => row.drilldown) ? '<p class="mapping-note">展开查看明细。试算仅反映候选规则的影响。筛查 Excel 包含所选组的明细 ID，HTML 仅保留分组。</p>' : "") +
    (metrics.some((item) => item.drilldown_limited) ? '<p class="issue">下钻已达运行上限，部分分组未附明细。</p>' : "") +
    filters + '<div class="filter-meta" aria-live="polite"><span id="filter-count"></span><strong id="active-cause"></strong></div>' +
    '<p id="export-status" class="export-status" role="status"></p><div id="audit-rows"></div></section>' + agentPanel() +
    '<details class="report-extra"><summary>校验 SQL 与口径原文</summary>' +
    Object.keys(labels).map((metric) => renderMetricEvidence(metric, result.metrics[metric])).join("") + "</details>" +
    promptDetails(result.prompt);
  root.hidden = false;
  bindFilters(rows, causes);
  bindAgent(result.id);
  $("#download").addEventListener("click", downloadReport);
  root.scrollIntoView({block: "start"});
}

async function downloadReport() {
  const opened = report;
  const content = $("#results").cloneNode(true);
  const css = await (await fetch("/style.css")).text();
  content.querySelector(".report-actions").remove();
  content.querySelector("#export-excel").remove();
  content.querySelector("#export-status").remove();
  content.querySelector(".prompt-actions")?.remove();
  content.querySelector("#audit-filters").remove();
  content.querySelector(".filter-meta").remove();
  content.querySelectorAll("[data-cause]").forEach((button) => button.remove());
  const agent = content.querySelector("#agent-panel");
  agent.querySelectorAll('[data-rejected="true"], .decision-editor, #agent-prior').forEach((node) => node.remove());
  if (agent.querySelector(".agent-result")) {
    agent.querySelector(".agent-actions").remove();
    agent.querySelector("#agent-destination").remove();
    agent.querySelector("#cloud-config").remove();
    agent.querySelector("#agent-transfer").remove();
    agent.open = true;
  } else {
    agent.remove();
  }
  content.querySelector("#audit-rows").innerHTML = detailTable(auditRows(opened), false);
  const markup = '<!doctype html><html lang="zh-CN"><meta charset="utf-8"><meta name="viewport" content="width=device-width">' +
    "<title>稽核报告 #" + opened.id + "</title><style>" + css + "</style><main>" +
    content.outerHTML + "</main></html>";
  downloadText(markup, "text/html;charset=utf-8", "指标稽核报告-" + opened.id + ".html");
}

function localTime(value) {
  return new Date(value).toLocaleString("zh-CN", {hour12: false});
}

async function refreshHistory() {
  const root = $("#history-list");
  try {
    const history = await api("/api/history");
    $("#history-count").textContent = history.length + " 条";
    root.innerHTML = history.length ? table(["编号", "运行时间", "工作簿", "报表版本", "SQL 来源", "报告"],
      history.map((row) => cells(["#" + row.id, localTime(row.created), row.name, modes[row.mode], row.engine]).replace(
        "</tr>", '<td><button type="button" data-id="' + row.id + '">查看</button></td></tr>'))) : "<p>暂无记录。</p>";
    for (const button of root.querySelectorAll("[data-id]")) {
      button.addEventListener("click", async () => {
        try {
          if ($("#history-dialog").open) $("#history-dialog").close();
          showReport(await api("/api/history/" + button.dataset.id));
        } catch (error) {
          root.insertAdjacentHTML("afterbegin", '<p class="form-error" role="alert">' + esc(error.message) + "</p>");
        }
      });
    }
  } catch (error) {
    root.textContent = error.message;
  }
}

$("#history-expand").addEventListener("click", () => {
  $("#history-large").append($("#history-list"));
  $("#history-dialog").showModal();
  $("#history-close").focus();
});
$("#history-close").addEventListener("click", () => $("#history-dialog").close());
$("#history-dialog").addEventListener("close", () => {
  $("#history-compact").append($("#history-list"));
  $("#history-expand").focus({preventScroll: true});
});

$("#add").addEventListener("click", () => {
  $("#import-error").textContent = "";
  $("#doc-file").value = "";
  $("#doc-text").value = "";
  $("#extra-document").open = false;
  $("#path").value = lastPath || $("#path").value;
  $("#import-dialog").showModal();
  $("#path").focus();
});
$("#resume-open").addEventListener("click", () => $("#add").click());
$("#doc-file").addEventListener("change", async (event) => {
  const file = event.target.files[0];
  if (!file) return;
  $("#import-submit").disabled = true;
  $("#import-error").textContent = "";
  $("#doc-text").value = "";
  try {
    if (file.size > 64000 || !/\.(md|txt)$/i.test(file.name)) throw new Error();
    const text = new TextDecoder("utf-8", {fatal: true}).decode(await file.arrayBuffer());
    if (text.length > 16000) throw new Error();
    $("#doc-text").value = text;
  } catch {
    $("#import-error").textContent = "请使用 16,000 字以内的 UTF-8 Markdown 或纯文本文档。";
    event.target.value = "";
  } finally {
    $("#import-submit").disabled = false;
  }
});
$("#cancel-import").addEventListener("click", () => $("#import-dialog").close());
function syncBaseline() {
  $("#business-panel").hidden = $("#mode").value !== "excel";
  const acceptsCustom = $("#mode").value !== "simulation_base";
  $("#baseline-options").hidden = !acceptsCustom;
  $("#baseline-fields").hidden = !acceptsCustom || !$("#custom-baseline").checked;
}
$("#mode").addEventListener("change", syncBaseline);
$("#custom-baseline").addEventListener("change", () => {
  syncBaseline();
  if (!$("#baseline-fields").hidden) $("#baseline-path").focus();
});
$("#import-form").addEventListener("submit", async (event) => {
  event.preventDefault();
  const button = $("#import-submit");
  const useModel = $("#model").checked;
  $("#import-error").textContent = "";
  button.disabled = true;
  button.textContent = "读入中…";
  try {
    showInput(await api("/api/import", {path: $("#path").value, model: useModel, document: $("#doc-text").value,
      ...(useModel && cloudConfig ? {cloud: cloudConfig} : {})}), useModel);
    $("#run-error").textContent = "";
    $("#import-dialog").close();
  } catch (error) {
    const output = $("#import-error");
    if (error.message.includes("应有且仅有一张")) {
      output.textContent = "当前服务仍要求旧模板。请双击项目的「启动看板.cmd」，在新打开的页面添加文件，无需改名。";
    } else {
      output.textContent = error.message;
    }
  } finally {
    button.disabled = false;
    button.textContent = "读入 Excel";
  }
});
$("#run").addEventListener("click", async () => {
  if (!$("#top-n").reportValidity()) return;
  const button = $("#run");
  const rules = rulesFromForm();
  const errorBox = $("#run-error");
  if (!Object.keys(rules).length) {
    errorBox.textContent = "请至少确认一项指标口径。";
    return;
  }
  for (const rule of $("#rule-list").querySelectorAll(".rule")) {
    if (!rule.querySelector(".approved").checked) continue;
    const empty = [...rule.querySelectorAll("[data-field]")].find((item) => !item.value.trim());
    if (empty) {
      errorBox.textContent = "请先补全" + labels[rule.dataset.metric] + "的「" + fields[empty.dataset.field].label + "」。";
      empty.focus();
      empty.setCustomValidity(errorBox.textContent);
      empty.reportValidity();
      empty.setCustomValidity("");
      return;
    }
  }
  const useBaseline = !$("#baseline-fields").hidden;
  const baselinePath = useBaseline ? $("#baseline-path").value.trim() : null;
  if (useBaseline && !baselinePath) {
    errorBox.textContent = "请填写自选基线 Excel 的本机路径。";
    $("#baseline-path").focus();
    return;
  }
  button.disabled = true;
  $("#add").disabled = true;
  button.textContent = "校验中…";
  errorBox.textContent = "";
  try {
    const payload = {path: imported.path, document: imported.document, version: imported.version, model: imported.model,
      mode: $("#mode").value, rules, baseline_path: baselinePath, top_n: $("#top-n").valueAsNumber};
    if (imported.model && cloudConfig) payload.cloud = cloudConfig;
    if (payload.mode === "excel") {
      payload.report_sql = Object.fromEntries([...document.querySelectorAll("[data-business]")]
        .filter((input) => input.value.trim()).map((input) => [input.dataset.business, input.value]));
      const missing = Object.keys(payload.report_sql).filter((key) => !rules[key]);
      if (missing.length) throw new Error("请先勾选已填写 SQL 的指标，或清空对应查询。涉及 " + missing.map(k => labels[k]).join("、"));
    }
    if (imported.supportsMapping) {
      payload.mapping = Object.fromEntries(imported.roles.map((role) => [role.id, imported.layout[role.id] || null]));
    }
    showReport(await api("/api/run", payload));
    await refreshHistory();
  } catch (error) {
    errorBox.textContent = error.message;
  } finally {
    button.disabled = false;
    $("#add").disabled = false;
    button.textContent = "运行校验";
  }
});
$("#add").disabled = true;
api("/api/config").then(async (config) => {
  fields = config.fields;
  labels = Object.fromEntries(config.metrics.map((item) => [item.key, item.label]));
  definitions = Object.fromEntries(config.metrics.map((item) => [item.key, item]));
  refreshHistory();
  serverModel = config.model;
  agents = Array.isArray(config.agents) ? config.agents : [];
  try {
    cloudProfiles = await api("/api/cloud/profiles");
  } catch (error) {
    $("#cloud-settings").textContent = "云端配置读取失败";
  }
  updateCloud(cloudProfiles.find(p => p.active) || null);
  $("#add").disabled = false;
  lastPath = config.last_path || lastPath;
  if (lastPath) {
    $("#resume-label").textContent = "上次读入";
    $("#resume-name").textContent = lastPath.split(/[\\/]/).pop();
    $("#resume-note").textContent = "重新读入最新数据。单独补充的口径文档需再次提供。";
    $("#resume-open").textContent = "重新读入";
  }
  if ($("#import-dialog").open && !$("#path").value) $("#path").value = lastPath;
  syncAgentOptions();
  if (location.hash === "#last" && lastPath && !$("#import-dialog").open) {
    $("#add").click();
    $("#model").checked = false;
    $("#import-form").requestSubmit();
  }
}).catch(() => {
  $("#empty").textContent = "无法读取指标配置，请检查 metrics.json 并重新启动看板。";
});
