// 前端主控：导入预览、分片与映射表单、期间和规则确认、历史、模型设置与 API 请求调度。
"use strict";

const $ = (selector) => document.querySelector(selector);
let metricExamples, metricFields;
let labels, fields, definitions, activeLabels, activeDefinitions;
const modes = {
  excel: "Excel 业务方报表", custom_base: "自选 Excel 标准值",
};
let imported = null;
let report = null;
let agents = [];
let pendingExploration = null, explorationRun = null;
let agentPoll = null;
let lastPath = "";
const cloudPresets = {
  deepseek: {url: "https://api.deepseek.com", model: "deepseek-flash"},
  gpt: {url: "https://api.openai.com/v1", model: "gpt-5.4-mini"},
};
const defaultCloud = cloudPresets.deepseek;
let cloudConfig = null, serverModel = false, previewTicket = "", previewVersion = 0;
let cloudProfiles = [];

// Apply only to generated explanations. Keep source cells, SQL, form values and status codes intact.
function plain(value) {
  if (typeof value !== "string") return value;
  return value.replaceAll("基线值","标准值").replaceAll("基线","标准值").replaceAll("口径","计算规则")
    .replaceAll("重要性阈值","多大差额算重要").replaceAll("容差","允许误差")
    .replaceAll("数值偏差","对不上").replaceAll("无依据即阻断","缺少依据时不计算")
    .replaceAll("阻断","算不了").replaceAll("原通过组","原本对得上的组")
    .replaceAll("数值通过","对得上").replaceAll("通过","对得上")
    .replaceAll("未隔离","未排除行").replaceAll("隔离","排除")
    .replaceAll("候选试算","可能原因试算").replaceAll("下钻贡献","明细行贡献").replaceAll("下钻","查看明细行")
    .replaceAll("重算值","按规则算出的值").replaceAll("报表值","报表上的值");
}

function standardLabel(type) {
  return {interval:"标准范围", minimum:"标准下限", maximum:"标准上限"}[type] || "标准值";
}

function esc(value) {
  return String(value ?? "").replace(/[&<>"']/g, (character) =>
    ({"&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"})[character]);
}

async function trackedRequest(path, request) {
  const token = crypto.randomUUID().replaceAll("-", "");
  request.headers["X-Audit-Operation"] = token;
  const dialog = document.createElement("dialog");
  dialog.className = "task-progress";
  dialog.setAttribute("aria-label", "操作进度");
  dialog.innerHTML = '<strong role="status">正在准备…</strong><progress aria-label="正在处理"></progress><button type="button">取消操作</button>';
  const label = dialog.querySelector("strong"), button = dialog.querySelector("button");
  let finished = false, cancel = false, timer;
  async function poll() {
    if (finished) return;
    try {
      const job = await api("/api/progress", {token, cancel});
      if (finished || !job.active) return;
      if (!dialog.open) {
        document.body.append(dialog);
        dialog.showModal();
      }
      label.textContent = job.cancelled ? "正在取消，等待当前步骤结束…" : plain(job.stage);
      button.disabled = cancel || job.sealed;
      button.hidden = job.sealed;
    } catch {
      label.textContent = "正在重新获取进度…";
    } finally {
      if (!finished) timer = setTimeout(poll, 300);
    }
  }
  button.onclick = () => {
    cancel = true;
    button.disabled = true;
    label.textContent = "正在请求取消…";
    api("/api/progress", {token, cancel:true}).catch(() => {}); // The next poll retries if needed.
  };
  dialog.oncancel = event => { event.preventDefault(); if (!button.disabled) button.click(); };
  timer = setTimeout(poll, 250);
  try {
    return await fetch(path, request);
  } finally {
    finished = true;
    clearTimeout(timer);
    dialog.close();
    dialog.remove();
  }
}

async function api(path, data) {
  const request = data ? {method: "POST", headers: {"Content-Type": "application/json"}, body: JSON.stringify(data)} : {};
  const tracked = ["/api/import", "/api/issues", "/api/run", "/api/files/preview", "/api/baselines/preview", "/api/group-export"];
  const response = await (tracked.includes(path) ? trackedRequest(path, request) : fetch(path, request));
  const result = await response.json();
  if (!response.ok) throw new Error(plain(result.error) || "请求失败。");
  return result;
}

function loadReport(id) {
  return api("/api/history/" + id + "?view=report");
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
  const active = cloudProfiles.find(p => p.active) || null;
  if (active?.profile_id !== cloudConfig?.profile_id) updateCloud(active);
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
  return cloudConfig ? cloudConfig.model + " · " + cloudConfig.url : "未启用全局模型";
}

function updateCloud(config) {
  cloudConfig = config;
  $("#cloud-settings").title = cloudLabel();
  clearPreview();
  $("#model-option").hidden = !(config || serverModel);
  $("#model-target").textContent = config ? cloudLabel() : "使用启动时配置的模型";
  $("#whole-target").textContent = config ? "全局模型 · " + cloudLabel() : cloudLabel();
  $("#whole-settings").textContent = config ? "切换全局模型" : "设置全局模型";
  $("#model").checked = false;
  if (imported?.model) {
    imported.model = false;
    $("#rules-note").textContent = "模型配置已更改。本次改用本地 SQL，如需启用新模型请重新导入并勾选模型解析。";
  }
  if ($("#agent-provider")) $("#agent-provider").value = "cloud";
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
    $("#cloud-check").textContent = "连接和 JSON 测试成功 · " + result.model + "。";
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

function currentMapping() {
  if (!imported.supportsMapping) return undefined;
  // Explicit nulls preserve the sheets the analyst chose to unmap.
  return Object.fromEntries(imported.roles.map(role => [role.id, imported.layout[role.id] || null]));
}

function matchesReport(data, run) {
  return data && run.workbook_key && data.workbook_key === run.workbook_key &&
    data.source_hash === run.source_hash && (!run.reports_hash || data.reports_hash === run.reports_hash);
}

function openExploration() {
  $("#whole-book").open = true;
  $("#whole-book").hidden = false;
  $("#whole-book").scrollIntoView({block: "start"});
  $("#whole-question").focus({preventScroll:true});
}

function exploreMetric(item) {
  if ($("#whole-preview").disabled) return;
  const metric = item.metric;
  const examples = auditRows(report).filter(row => row.metric === metric &&
    ["重要", "阻断"].includes(row.severity)).slice(0, 3);
  const lines = examples.map(row => {
    const group = String(row.bucket).slice(0, 100);
    return group + " · " + row.status + "，报表 " + measure(metric, row.reported) +
      "，重算 " + measure(metric, row.expected) + "，差额 " + measure(metric, row.difference, true);
  });
  const question = [
    "请核对「" + labels[metric] + "」的原始数据。以下为「" + modes[report.mode] + "」的稽核结果，差额为报表上的值减按规则算出的值。",
    ...lines, "待核实事项：" + item.next_check,
    "请引用工作表和行号范围，区分可验证的事实与推测。证据不足时说明还需要什么。"
  ].join("\n").slice(0, 1500);
  const context = {run:report, label:labels[metric], question};
  if (matchesReport(imported, report)) fillExploration(context);
  else openImport(context);
}

function fillExploration({run, label, question}) {
  clearPreview();
  explorationRun = run.id;
  $("#explore-source").hidden = false;
  $("#explore-source").textContent = "来自报告 #" + run.id + " · " + label +
    "。请核对预填问题，数据探索会分析整本工作簿。";
  $("#whole-question").value = question;
  $("#whole-result").hidden = true;
  openExploration();
}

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
      question: $("#whole-question").value,
      mapping:currentMapping(), ...(explorationRun ? {explore_run: explorationRun} : {})});
    if (version !== previewVersion) return;
    previewTicket = result.ticket;
    $("#whole-manifest").innerHTML = "<strong>" + esc(result.file) + " → " + esc(result.model) + " · " +
      esc(result.endpoint) + "</strong><p>" + result.sheets.length + " 张表 · 约 " + Math.ceil(result.bytes / 1024) +
      " KiB 数据 · " + result.batches + " 批 · 预计 " + result.calls + " 次 API 请求（含汇总）。每步校验失败最多重试一次，最多 " + result.max_calls + " 次，重试可能计费。预览 10 分钟内有效。</p>" +
      result.sensitive.map(line=>"<p>"+esc(line)+"</p>").join("") +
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
    '<header><h3>模型观察（未核实）</h3><div class="analysis-lead">' + esc(lead) + '</div></header>' +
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
    confirmed: true, ticket: previewTicket, mapping:currentMapping()};
  const source = cloudLabel();
  clearPreview();
  const status = $("#whole-status");
  const controls = ["#whole-preview", "#whole-question", "#add", "#whole-settings", "#cloud-settings", "#resume-open",
    "#map-apply", "#run", "#agent-settings"].map($).filter(Boolean).concat([...document.querySelectorAll(".explore-more")]);
  controls.forEach(control => { control.disabled = true; });
  $("#whole-result").hidden = true;
  status.textContent = "正在分批请求云端模型，请保留本页。较大的工作簿可能需要几分钟。";
  try {
    const reply = await api("/api/cloud/analyze", payload);
    if (imported.path !== payload.path) return;
    $("#whole-source").textContent = payload.question + "\n" + source + " · 预计 " + reply.planned_calls + " 次，实际请求 " + reply.calls + " 次（含重试 " + reply.retries + " 次） · 结果仅在本页显示";
    $("#whole-context").open = false;
    renderCloudAnswer(reply);
    $("#whole-result").hidden = false;
    status.textContent = "分析已完成，实际请求 " + reply.calls + " 次，含重试 " + reply.retries + " 次。" +
      (reply.batches > 1 ? "跨批去重和精确金额请在本机复核。" : "");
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
  if (!rows.length) return '<p class="issue">缺少计算规则原文。</p>';
  return '<details><summary>查看计算规则原文</summary>' + rows.map(([title, item]) =>
    '<div class="proof"><strong>' + esc(title) + "</strong><p>" + esc(item.text) + "</p><small>" +
    esc(item.cell) + "</small></div>").join("") + "</details>";
}

function promptDetails(prompt) {
  if (!prompt) return "";
  return '<details class="codex-prompt"><summary>兜底方式 · 生成标准值的 Codex 提示词</summary><p>仅在标准值必须来自工作台无法访问的外部系统时使用。</p><pre>' + esc(prompt) +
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

function splitStates(value) {
  return [...new Set(value.split(/[「」“”、,，;；/／\s]+/).filter(Boolean))].sort();
}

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

function qualityPanel(q, importing = false) {
  if (!q) return "";
  const counts = obj => Object.entries(obj).map(([label,n]) => esc(label) + " " + (n ?? "未映射")).join("　");
  const statuses = Object.entries(q.statuses);
  const dates = Object.entries(q.dates), numbers = Object.entries(q.numbers);
  const units = Object.values(q.units).flatMap(v => Object.entries(v).map(([k,u]) => k + " " + u));
  const samples = Object.entries(q.checks).map(([title, check]) =>
    check.count ? "<details><summary>" + esc(title) + " · " + check.count + "</summary>" +
      (check.samples.length ? issueTable(check.samples, false, true) : "<p>请核对文件指纹。</p>") + "</details>" :
      "<p>" + esc(title) + " · 0</p>").join("");
  return '<details class="report-extra quality"' + (importing ? " open" : "") + "><summary>" +
    (importing ? "导入概览" : "源表质量检查") + " · 明细期间 " + q.months.length + " 个月 · " + statuses.length + " 个订单状态</summary>" +
    (q.date_formats || []).map(d => '<p' + (d.order ? "" : ' class="issue"') + '>' +
      esc(d.label + (d.affected?.length ? " · 影响 " + d.affected.join("、") : "")) + '</p>').join("") +
    (q.warnings || []).map(w => '<p class="issue">' + esc(w) + '</p>').join("") +
    (q.files?.length ? '<details><summary>源文件清单 · ' + q.files.length + ' 份</summary>' +
      q.files.map(f => '<p><strong>' + esc(f.name) + '</strong> · ' + f.size + ' 字节 · ' + esc(localTime(f.imported)) +
        '</p><p class="source-digest">SHA-256 · ' + esc(f.sha256) + '</p>' +
        (f.sheets.length ? table(["工作表","用途","行数","时间范围","检查限制"], f.sheets.map(s =>
          cells([s.name,plain(s.role),s.rows,s.dates,s.coverage]))) : "<p>未映射工作表</p>")).join("") + '</details>' : "") +
    (q.repeat ? '<p class="issue">与上次导入的文件指纹相同，请核对是否重复导入。</p>' : "") +
    (q.digest ? "<p>本次导入指纹 · " + esc(q.digest.slice(0,16)) + "…" + esc(q.comparison || "") + "</p>" : "") +
    (statuses.length ? "<p>订单状态　" + counts(q.statuses) + "</p>" : "") +
    (q.paid ? '<p class="paid-counts"><strong>已支付明细（已支付 / paid）</strong>　' + counts(q.paid) + "</p>" : "") +
    '<p class="mapping-note">以下统计含所有状态和排除前的行，仅供排查。未来日期按 ' + esc(q.as_of) + " 判断。</p>" +
    (dates.length ? table(["日期字段", "起止日期", "月份数", "缺失月份"], dates.map(([field,d]) =>
      cells([field,d.first + " 至 " + d.last,d.months,d.gaps.join("、") || "无"]))) : "") +
    (numbers.length ? "<details><summary>金额和数量分布</summary><p>分位数取扫描范围内的有效值，最多取前 5 万行。其余统计覆盖全部已读取的有效数值。</p>" +
      table(["字段", "数值行数", "最小", "最大", "负值", "零值", "P25 / P50 / P75", "分位样本数"], numbers.map(([field,n]) =>
        cells([field,n.n,n.min,n.max,n.negative,n.zero,n.quartiles.join(" / "),n.sample]))) + "</details>" : "") +
    "<p>表头单位　" + esc(units.join("、") || "未标明") + "　" + (counts(q.currencies) || "未读取到币种或金额单位列") + "</p>" +
    "<p>可核对的订单属性　" + esc(q.dimensions.join("、") || "无") + "</p>" +
    "<p>缺列或缺表，未检查　" + esc([["空单价","单价"],["孤儿明细","孤儿明细"],["孤儿退款","孤儿退款"],
      ["同一订单多客户","多客户"],["同一订单多国家","多国家"],["同一订单多币种","多币种"]]
      .filter(([key])=>!q.checks[key]).map(([,title])=>title).join("、") || "无") + "</p>" +
    (Object.keys(q.special_codes || {}).length ? "<details><summary>特殊编码明细</summary>" +
      table(["编码","建议分类","总行数","已支付"], Object.entries(q.special_codes).map(([code, [kind,n,paid]]) =>
        cells([code,kind,n,q.paid ? paid : null]))) + "</details>" : "") +
    (Object.keys(q.examples || {}).length ? "<details><summary>查看状态、特殊编码和单位样例</summary>" +
      issueTable(Object.values(q.examples), false, true) + "</details>" : "") +
    "<details><summary>质量检查与样例行</summary><p>每项最多展示 5 行。多值按订单数计，重复行按已读取的明细列比对，月份缺口展示缺口后的记录。</p>" +
    (samples || "<p>已识别列未发现上述问题。</p>") + "</details>" +
    (importing && q.codeSheet ? itemControls(q) : "") + "</details>";
}

function itemControls(q) {
  const options = ["运费","调整","费用"];
  // Workbook profiling already classifies exact matches and unusual prefixes.
  const flagged = Object.entries(q.codes).filter(([,stats]) => stats[0] !== "商品");
  const examples = flagged.sort((a,b)=>b[1][1]-a[1][1]).slice(0,5).map(([code])=>code);
  return '<details id="item-controls"><summary>非商品代码与纳入规则 · ' +
    (flagged.length ? esc(examples.join("、")) + " 等 " + flagged.length + " 项待核实" : "未发现已知代码或异常前缀") +
    '</summary><p>仅突出清单中的代码和匹配异常前缀的编码。默认全部纳入，排除设置只对本次运行生效。</p>' +
    ["gmv","units"].map(key => '<div class="month-list"><strong>' + (key === "gmv" ? "GMV" : "销量") +
      ' 排除</strong>' + options.map(name => '<label class="check"><input type="checkbox" data-exclude="' + key +
      '" value="' + name + '">' + name + "</label>").join("") + "</div>").join("") +
    '<p>GMV 从订单商品金额扣除排除行的行金额。请先确认这些金额已经包含在商品金额内，且币种和单位相同。订单表运费仍按原计算规则处理。</p>' +
    '<label>自定义分类（每行填编码、空格和类别，最多 100 行）<textarea id="code-classes" rows="2" placeholder="POST 运费&#10;M 调整&#10;DOT 商品"></textarea></label>' +
    '<label>查找全部编码<input type="search" id="code-search"></label><div id="code-list"></div>' +
    '<details id="other-codes"><summary>其他编码 · 默认按商品处理</summary><div></div></details></details>';
}

function bindCodes(q) {
  const search = $("#code-search");
  if (!search) return;
  const codes = Object.entries(q.codes).sort((a,b) => b[1][1]-a[1][1]);
  function render(list) {
    if (!list.length) return "";
    return table(["编码", "建议分类", "总行数", "已支付", "首行位置"], list.map(([code,[kind,n,paid,row]]) =>
      cells([code,kind,n,q.paid ? paid : null,(Array.isArray(row) ? row[0] + " · 第 " + row[1] : q.codeSheet + " · 第 " + row) + " 行"])));
  }
  const other = $("#other-codes");
  function draw() {
    const term = search.value.trim().toUpperCase();
    const list = codes.filter(([code])=>code.toUpperCase().includes(term));
    const rest = list.filter(([,stats])=>stats[0] === "商品");
    $("#code-list").innerHTML = list.length ? render(list.filter(([,stats])=>stats[0] !== "商品")) : "<p>没有匹配的编码。</p>";
    other.hidden = !rest.length;
    other.open = !!term && !!rest.length;
    other.querySelector("div").replaceChildren();
    // Use the existing table pager. Avoid mounting the full catalogue until requested.
    other.ontoggle = () => {
      const root = other.querySelector("div");
      if (other.open && !root.childElementCount) root.innerHTML = render(rest);
    };
    other.ontoggle();
  }
  search.oninput = draw;
  draw();
}

function itemPolicy() {
  const policy = {classes:Object.create(null), gmv:[], units:[]};
  for (const input of document.querySelectorAll("[data-exclude]:checked")) policy[input.dataset.exclude].push(input.value);
  for (const line of ($("#code-classes")?.value || "").split(/\r?\n/)) {
    if (!line.trim()) continue;
    const match = line.trim().match(/^(.+?)\s+(商品|运费|调整|费用)$/);
    if (!match) throw new Error("请按「编码 类别」逐行填写，类别可选商品、运费、调整或费用。");
    policy.classes[match[1]] = match[2];
  }
  return policy;
}

// Import lists saved metrics, but only the previous report identifies confirmed fields and dates.
async function previousConfirmations(data) {
  const pending = new Set(data.uploaded ? Object.keys(data.rules).filter(k => !data.readiness[k]?.source) : data.saved);
  const dates = {};
  if (!pending.size) return dates;
  const same = (a,b) => JSON.stringify(a) === JSON.stringify(b);
  for (const entry of await api("/api/history")) {
    if (!pending.size) break;
    if (entry.name !== data.name) continue;
    const prior = await loadReport(entry.id);
    // Uploads get new temporary paths. Require identical file content and mapped data.
    const identical = data.uploaded && data.quality.digest && prior.quality?.digest === data.quality.digest &&
      data.source_hash === prior.source_hash && data.reports_hash === prior.reports_hash;
    if (!identical && prior.workbook_key !== data.workbook_key) continue;
    for (const key of pending) {
      const metric = prior.metrics[key];
      if (!metric?.rows?.length || !same(metric.evidence, data.evidence[key])) continue;
      pending.delete(key);
      if (prior.strict_evidence || prior.state_mapping?.mapping || !same(prior.rules[key], data.rules[key])) continue;
      if (!data.saved.includes(key) && !identical) continue;
      dates[key] = {};
      for (const gap of prior.gaps || []) {
        if (gap.metric === key && same(gap.value, data.rules[key][gap.field]))
          dates[key][gap.field] = new Date(entry.created).toLocaleDateString("zh-CN");
      }
    }
  }
  return dates;
}

function clearConfirmation(box) {
  if (!box) return;
  box.checked = false;
  delete box.dataset.reused;
  box.closest("label").querySelector("small")?.remove();
}

function showInput(data, useModel, dates) {
  if (!data || !Array.isArray(data.sheets) || !Array.isArray(data.months) ||
      !data.rules || typeof data.path !== "string" || (!data.mapping_changed?.length && typeof data.version !== "string")) {
    throw new Error("看板服务没有返回可用的导入结果。请用「启动看板」重新打开后再试。");
  }
  if (data.metrics) setMetricList(data.metrics);
  const supportsMapping = Array.isArray(data.roles) && Array.isArray(data.catalog) && Boolean(data.layout);
  const supportsProfile = Array.isArray(data.sheet_names) && data.sheet_names.length > 0;
  const sheetRows = data.sheets.map((sheet) => cells([plain(sheet.role), sheet.name, sheet.rows]));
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
  $("#whole-book").hidden = Boolean(data.preview_digest);
  $("#batch-results").replaceChildren();
  $("#batch-note").hidden = !data.batch?.length;
  if (data.batch?.length) $("#batch-note").textContent = "共 " + (data.batch.length+1) +
    " 份文件，当前显示首份。使用相同计算规则逐份计算，后续文件独立识别映射并确认期间和排除行。";
  explorationRun = null;
  $("#explore-source").hidden = true;
  $("#whole-book").open = false;
  $("#whole-result").hidden = true;
  $("#whole-answer").textContent = $("#whole-source").textContent = "";
  $("#whole-question").value = $("#whole-question").defaultValue;
  lastPath = data.uploaded ? "" : data.path;
  $("#empty").hidden = true;
  workspaceState(false);
  $("#input-section").hidden = false;
  $("#rules-section").hidden = false;
  $("#results").hidden = true;
  $("#input-section").innerHTML = $("#import-form .steps").outerHTML +
    '<div class="section-title"><div><h2 class="file-name">' + esc(data.name) +
    "</h2><p>" + (supportsProfile ? data.sheet_names.length + " 张工作表 · " : "") + data.sheets.length +
    (supportsMapping ? " 张已映射 · " : " 张输入表 · ") +
    (data.months.length ? esc(data.months.at(0)) + " 至 " + esc(data.months.at(-1)) : "尚未识别期间") +
    '</p></div><button id="whole-jump" type="button">AI 数据探索</button></div>';
  $("#advanced-mapping").innerHTML = '<details><summary>查看已读入的表</summary>' +
    table(["用途", "工作表", "数据行数"], sheetRows) +
    "</details>" + qualityPanel(data.quality, true) + (supportsProfile ? profilePanel(data, !canReconcile) : "") +
    (supportsMapping ? mappingForm(data) : '<p class="mapping-note">' +
      "当前服务使用旧版导入接口，可继续对账。使用「启动看板」重新打开即可使用工作表与列映射。</p>");
  $("#whole-jump").hidden = Boolean(data.preview_digest);
  $("#whole-jump").onclick = openExploration;
  $("#state-map").value = "";
  $("#status-panel").hidden = !data.layout["03"]?.fields?.["订单状态"];
  $("#raw-status").textContent = Object.entries(data.quality.statuses).map(([s,n]) => s + " × " + n).join("　");
  if (supportsMapping) bindMapping(data);
  const unknown = data.quality.checks["未知或空状态"]?.count || 0;
  const missingReport = Object.values(readiness).filter(r => !r.source && r.report).length;
  const mapping = $("#sheet-mapping");
  // Missing optional tables (for example sessions without a conversion metric) need no action.
  const problems = new Set([...Object.keys(data.format_risks || {}),
    ...Object.entries(data.recognition || {}).filter(([,v]) => v.status === "歧义" || v.conflicts.length).map(([k])=>k)]);
  const count = problems.size + (data.mapping_changed?.length || 0) + missingReport + Number(!canReconcile && !missingReport);
  if (mapping) {
    mapping.open = count > 0;
    if (count) mapping.querySelector("summary").textContent += " · " + count + " 项需核对";
  }
  $("#status-panel").open = unknown > 0;
  $("#status-panel summary").textContent = "订单状态映射" + (unknown ? " · " + unknown + " 行状态未知或为空" : "（可选）");
  $("#timing").open = $("#baseline-options").open = $("#review-hints").checked = false;
  const attention = count + Number(unknown > 0) + (data.quality.warnings?.length || 0);
  $("#advanced").open = attention > 0;
  $("#advanced > summary").textContent = "高级设置" + (attention ? " · " + attention + " 项需核对" : " · 映射、业务时点、标准值、SQL 与排除行");
  if ($("#advanced-mapping .quality")) $("#advanced-mapping .quality").open = !!data.quality.warnings?.length ||
    data.quality.date_formats?.some(d => !d.order);
  if (supportsProfile) bindProfile(data);
  bindCodes(data.quality);
  if ($("#item-controls")) $("#item-controls").oninput = event => {
    if (event.target.id !== "code-search") $("#baseline-summary").textContent = "";
  };
  $("#baseline-type").value = "history";
  $("#standard").value = $("#standard").dataset.choice = "exact";
  $("#half-widths").innerHTML = Object.entries(activeLabels).map(([key,name]) =>
    '<label>' + esc(name) + ' · 区间半宽<input type="text" inputmode="decimal" data-width="' + esc(key) + '"></label>').join("");
  $("#strict-evidence").checked = false;
  $("#timing").querySelectorAll("[data-time]").forEach(i => { i.value = ""; });
  const period = data.period;
  const available = period.available || period.suggested;
  $("#period-panel").innerHTML = "<strong>本次稽核期间 · " + esc(period.source) + "</strong>" +
    '<details id="period-detail"' + (period.detail_only.length || period.report_only.length ? " open" : "") + '><summary>查看各指标和报表覆盖的月份</summary>' +
    [["明细", period.detail], ["报表", period.report], ["仅明细有", period.detail_only], ["仅报表有", period.report_only]]
      .map(([title, list]) => "<p>" + title + "　" + esc(list.join("、") || "无") + "</p>").join("") +
    '</details><div class="month-list">' + available.map(month =>
      '<label class="check"><input type="checkbox" data-month value="' + esc(month) + '" checked>' + esc(month) + "</label>").join("") +
    '</div><label class="check"><input type="checkbox" id="period-ok">已确认所选月份，范围外的明细月份不参与重算</label>';
  $("#period-panel").onchange = event => { if (event.target.matches("[data-month]")) $("#period-ok").checked = false; };
  renderBaselinePickers(data);
  syncBaseline();
  $("#rules-note").textContent = data.draft_warning || (data.saved?.length || Object.keys(dates).length
    ? "已载入历史规则，修改取值后需重新确认。"
    : "核对候选规则后，勾选本次运行的指标。字段旁可查看原文依据，未明确的内容请手动确认。");
  $("#rule-list").innerHTML = Object.entries(activeLabels).map(([metric, label]) =>
    '<article class="rule" data-metric="' + metric + '"><div class="rule-head"><label class="check"><input type="checkbox" class="approved"' +
    (readiness[metric]?.source ? " disabled" : data.saved?.includes(metric) || dates[metric] ? " checked" : "") +
    ">确认 " + esc(label) + (activeDefinitions[metric].approved_sql ? " · 特殊指标（SQL 定义）" : "") + (data.metric_units[metric].unit ? "（" + esc(data.metric_units[metric].unit) + "）" : "") + "</label></div>" +
    (metric === "gmv" && data.metric_units[metric].unit_source === "指标配置" ?
      '<label>本次金额单位<select id="gmv-unit">' + option("", "沿用配置 · " + data.metric_units[metric].unit) +
      ["元","GBP","USD","EUR","HKD","JPY"].map(u => option(u,u)).join("") + "</select></label>" : "") +
    (data.metric_units[metric].unit_conflict ? '<p class="issue">单位存在冲突，请核实。工作台不做换算。</p>' : "") +
    (readiness[metric]?.source || readiness[metric]?.report
      ? '<p class="mapping-note">' + esc(plain(readiness[metric].source || readiness[metric].report)) + "</p>" : "") +
    '<div class="rule-options"><details class="rule-settings"><summary>查看或修改计算规则</summary><div class="rule-fields">' + activeDefinitions[metric].rule_fields.map((key) =>
      ruleField(key, data.rules[metric]?.[key], data.extracted?.[metric]?.[key],
        data.saved?.includes(metric) ? "历史确认值" : useModel && !data.draft_warning ? "模型建议值" : "默认值")).join("") +
    '</div></details><details><summary>' + esc(label) + ' · 允许误差与重要性</summary><p>相对允许误差填比例，如 0.01 表示 1%。绝对允许误差和重要性按原值填写，转化率用小数。</p><div class="rule-fields">' +
    Object.entries({absolute:"绝对允许误差", relative:"相对允许误差", materiality:"多大差额算重要"}).map(([key,title]) =>
      '<label>' + esc(label) + ' · ' + title + '<input type="text" inputmode="decimal" data-limit="' + key +
      '" value="' + esc(data.thresholds[metric][key]) + '"></label>').join("") +
    "</div></details></div>" + activeDefinitions[metric].rule_fields.filter(k =>
      data.key_fields.includes(k)).map(k =>
        '<label class="check field-check"><input type="checkbox" data-confirm="' + esc(k) + '">无明确文档依据，确认' +
        esc(fields[k].label.split("（")[0]) + '为 <b></b></label>').join("") + detail("查看已审核的本地基准 SQL", activeDefinitions[metric].approved_sql) + documentProof(data.evidence?.[metric]) + "</article>").join("");
  $("#rule-list").querySelectorAll("[data-field]").forEach((control) => {
    const row = control.closest(".rule");
    const box = row.querySelector('[data-confirm="' + control.dataset.field + '"]');
    function updateEvidence() {
      if (!box) return;
      const evidence = data.extracted[row.dataset.metric][control.dataset.field];
      const value = fields[control.dataset.field].type === "list" ?
        splitStates(control.value) : control.value.trim() || null;
      box.disabled = evidence.state === "已识别" && JSON.stringify(value) === JSON.stringify(evidence.value);
      box.closest("label").hidden = box.disabled || $("#strict-evidence").checked;
    }
    updateEvidence();
    if (box) {
      const date = dates[row.dataset.metric]?.[control.dataset.field];
      if (date && !box.disabled) {
        box.checked = true;
        box.dataset.reused = "1";
        box.closest("label").insertAdjacentHTML("beforeend", "<small>沿用上次确认（" + esc(date) + "）</small>");
      }
      box.onchange = () => { if (!box.checked) clearConfirmation(box); };
    }
    control.addEventListener("input", () => {
      updateEvidence();
      control.dataset.edited = "1";
      if (!box || box.disabled) row.querySelector(".approved").checked = false;
      clearConfirmation(box);
      const hint = control.closest("label").querySelector("[data-unparsed]");
      if (hint) hint.textContent = hint.textContent.split("，")[0] + (control.value ? "，已手动修改" : "，待确认");
    });
  });
  const unavailable = document.createElement("details");
  for (const row of $("#rule-list").querySelectorAll(".rule")) {
    const head = row.querySelector(".rule-head"), settings = row.querySelector(".rule-settings");
    const filter = activeDefinitions[row.dataset.metric].calculation?.filter;
    const states = row.querySelector('[data-field="states"]');
    if (filter === "numerator" && states)
      states.closest("label").querySelector("span").firstChild.textContent = "分子状态（分母包含所有状态）";
    for (const label of row.querySelectorAll(".field-check")) {
      const field = label.querySelector("input").dataset.confirm;
      const control = row.querySelector('[data-field="' + field + '"]');
      const value = label.querySelector("b");
      function showValue() {
        value.textContent = control.selectedOptions?.[0]?.textContent || control.value || "待填写";
      }
      showValue();
      control.addEventListener("input", showValue);
      head.append(label);
    }
    row.querySelector(".rule-options").append(...row.querySelectorAll(":scope > details"));
    if (row.querySelector(".approved").disabled) unavailable.append(row);
    if (row.querySelector("[data-field]:invalid") || [...row.querySelectorAll("[data-field]")].some(i=>!i.value))
      settings.open = true;
  }
  if (unavailable.childElementCount) {
    unavailable.insertAdjacentHTML("afterbegin", "<summary>缺少数据，暂不可选 · " + unavailable.childElementCount + " 项指标</summary>");
    $("#rule-list").append(unavailable);
  }
  function checkStates(changed) {
    const key = value => value.normalize("NFKC").trim().toLowerCase();
    const mapping = new Map($("#state-map").value.split(/\r?\n/).map(line => line.split("="))
      .filter(parts => parts.length === 2 && parts[1].trim()).map(([a,b]) => [key(a),b.trim()]));
    const counts = new Map();
    for (const [raw, n] of Object.entries(data.quality.statuses)) {
      const state = mapping.get(key(raw)) || raw;
      counts.set(state, (counts.get(state) || 0) + n);
    }
    for (const input of $("#rule-list").querySelectorAll('[data-field="states"]')) {
      if (changed && input !== changed) continue;
      const row = input.closest(".rule");
      let warning = row.querySelector(".state-warning");
      if (!warning) {
        warning = document.createElement("p");
        warning.className = "issue state-warning";
        warning.setAttribute("role","alert");
        row.querySelector(".rule-head").after(warning);
      }
      const states = splitStates(input.value);
      const missing = states.filter(state => !counts.has(state));
      warning.hidden = !missing.length;
      warning.replaceChildren();
      if (!missing.length) continue;
      const actual = [...counts].map(([s,n]) => s + "（" + n + " 行）").join("，") || "无记录";
      const message = "状态 " + missing.join("、") + " 在明细中不存在，明细实际状态为：" + actual + "。" +
        (mapping.size ? "已按状态映射统计。" : "") + (missing.length === states.length ? "当前条件将筛空订单。" : "");
      warning.innerHTML = '<span>' + esc(message) + '</span><label class="check">' +
        '<input type="checkbox" data-confirm-missing>我确认，仍按以上状态运行</label>';
    }
  }
  checkStates();
  $("#rule-list").oninput = e => { if (e.target.matches('[data-field="states"]')) checkStates(e.target); };
  $("#state-map").oninput = () => {
    checkStates();
    for (const field of $("#rule-list").querySelectorAll('[data-field="states"]')) {
      const row = field.closest(".rule");
      const check = row.querySelector('[data-confirm="states"]');
      if (!check || check.disabled) row.querySelector(".approved").checked = false;
      clearConfirmation(check);
    }
  };
  if ($("#gmv-unit")) $("#gmv-unit").onchange = () => {
    $("#gmv-unit").closest(".rule").querySelector(".approved").checked = false;
  };
  $("#period-detail").insertAdjacentHTML("beforeend", '<div id="metric-periods"></div>');
  let suggestedMonths;
  function showPeriods(timeChanged = false) {
    const chosen = rulesFromForm(), months = new Set();
    const entries = Object.entries(chosen).map(([metric,rule]) => {
      const field = rule.time_field || (activeDefinitions[metric].calculation?.source === "sessions" ? "会话时间" : "");
      const dates = data.quality.dates[field]?.values || [];
      const report = activeDefinitions[metric].grain === "品类" ? [] : period.report;
      if (field) [...dates,...report].forEach(m=>months.add(m));
      else period.suggested.forEach(m=>months.add(m));
      if (!field) return "";
      const missing = dates.filter(m=>!report.includes(m));
      const extra = report.filter(m=>!dates.includes(m));
      return "<p>" + esc(activeLabels[metric] + " · " + field + "　" + (dates.join("、") || "无") +
        (activeDefinitions[metric].grain === "品类" ? " · 品类报表没有月份列" : " · 仅明细 " + (missing.join("、") || "无") + " · 仅报表 " + (extra.join("、") || "无"))) + "</p>";
    });
    $("#metric-periods").innerHTML = entries.join("");
    if (!Object.keys(chosen).length) period.suggested.forEach(m => months.add(m));
    const suggested = available.filter(m => months.has(m)).join(",");
    // 切换同一期间的指标时保留手选月份，不重复要求确认。
    if (suggested !== suggestedMonths) {
      $("#period-panel").querySelectorAll("[data-month]").forEach(el=>{ el.checked = months.has(el.value); });
      $("#period-ok").checked = false;
      suggestedMonths = suggested;
    }
    if (timeChanged) $("#period-ok").checked = false;
  }
  $("#rule-list").onchange = e => {
    if (e.target.matches(".approved,[data-field=time_field]")) showPeriods(e.target.matches("[data-field=time_field]"));
  };
  showPeriods();
  $("#sql-schema").textContent = Object.entries({...data.schema, audit_periods: {month: "TEXT"}})
    .map(([key, cols]) => key + " (" + Object.keys(cols).join(", ") + ")").join("\n");
  $("#business-inputs").innerHTML = Object.entries(activeLabels).map(([key, name]) =>
    '<label>' + esc(name) + '<textarea spellcheck="false" data-business="' + key +
    '" rows="3" maxlength="15000" placeholder="SELECT … AS bucket, … AS value FROM … GROUP BY bucket"></textarea></label>').join("");
  $("#business-panel").open = false;
  updateProgress();
}

function updateProgress() {
  const selected = [...document.querySelectorAll(".approved:checked")];
  const pending = selected.reduce((n, el) => n + el.closest(".rule").querySelectorAll("[data-confirm]:enabled:not(:checked)").length, 0);
  const waiting = imported.mapping_changed?.length ? "请先核对映射" : !selected.length ? "请选择指标" : !$("#period-ok").checked || !selectedMonths().length ? "请确认月份" :
    selected.some(el => el.closest(".rule").querySelector("[data-confirm-missing]:not(:checked)")) ? "请核对不存在的状态" :
    pending && !$("#strict-evidence").checked ? "还有 " + pending + " 项待确认" : "";
  $("#input-section .steps [aria-current]")?.removeAttribute("aria-current");
  $("#input-section .steps li:nth-child(" + (waiting ? 2 : 3) + ")").setAttribute("aria-current","step");
  $("#run-ready").textContent = "③ 运行 · " + (waiting || selected.length + " 项指标 · " + selectedMonths().length + " 个月");
}
$("#rules-section").addEventListener("change", updateProgress);
$("#rule-list").addEventListener("input", event => {
  if (event.target.matches("[data-field]")) updateProgress();
});

function reveal(control) {
  for (let parent = control.closest("details"); parent; parent = parent.parentElement.closest("details")) parent.open = true;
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

function recognition(data, role) {
  const item = data.recognition[role.id];
  const parts = [item.status];
  if (item.reason) parts.push(item.reason);
  if (item.candidates) parts.push(item.candidates.map(c => c.sheet + " 第 " + c.header + " 行").join("、"));
  if (item.missing) parts.push((item.sheet ? "最接近 " + item.sheet + " 第 " + item.header + " 行" : "无接近表头") +
    "，缺少 " + item.missing.join("、"));
  for (const entry of item.conflicts) for (const [field, choice] of Object.entries(entry.fields))
    parts.push(entry.sheet + " 第 " + entry.header + " 行 · " + field + " 冲突，候选列 " +
      choice.columns.map(c => c.index + " " + c.name).join("、"));
  for (const [field, unit] of Object.entries(data.units[role.id] || {})) parts.push(field + " 单位 " + unit);
  return '<p class="recognition">' + esc(plain(parts.join(" · "))) + "</p>";
}

function mappingForm(data) {
  const attention = Object.keys(data.format_risks || {}).length || data.mapping_changed?.length || Object.values(data.recognition).some(r => r.status === "歧义" || r.conflicts.length);
  return (data.plan_status ? '<p class="issue">' + esc(plain(data.plan_status)) + "</p>" : "") + '<details id="sheet-mapping"' + (data.sheets.length && !attention ? "" : " open") +
    '><summary>工作表与列映射</summary><p>同一角色可追加多张分片，共用表头行和列映射。内容相同的分片只计一次。</p>' +
    '<div class="mapping-list">' + data.roles.map((role) => {
      const selection = data.layout[role.id];
      return '<section class="mapping-role" data-role="' + role.id + '"><div class="mapping-top">' +
        '<label>' + esc(plain(role.label)) + '<select class="map-sheet">' + option("", "未选择") +
        data.catalog.map((sheet) => option(sheet.name, sheet.name, sheet.name === selection?.sheet)).join("") +
        '</select></label><label>表头行<input class="map-header" type="number" min="1" max="1048576" step="1"></label></div>' +
        (data.catalog.length > 1 ? '<details class="shards"><summary>追加同角色分片</summary>' +
          data.catalog.map(s => '<label class="check"><input type="checkbox" data-shard value="' + esc(s.name) +
            '"' + (selection?.shards?.includes(s.name) ? " checked" : "") + '>' + esc(s.name) + '</label>').join("") +
          '</details>' : "") + recognition(data, role) +
        Object.values(data.format_risks?.[role.id] || {}).map(r => '<p class="issue">' +
          esc(r.cell + " · " + r.field + " 原值 " + r.raw + " 有歧义，请指定" + (r.option === "decimal" ? "小数点" : "日期顺序") + "后应用映射。") + "</p>").join("") +
        (role.id === "09" ? "" : '<div class="rule-fields"><label>文本数字<select class="map-decimal">' +
          option("", "按默认配置") + option("dot","小数点为 .（1,234.56）",selection?.decimal==="dot") +
          option("comma","小数点为 ,（1.234,56）",selection?.decimal==="comma") +
          '</select></label>' + (data.quality.date_formats || []).filter(d => d.role === role.id).map(d => {
            const order = selection?.date_orders?.[d.field] || selection?.date_order;
            return '<label>' + esc(d.field) + ' · 斜杠日期<select class="map-date" data-date="' + esc(d.field) + '">' +
              option("", d.order ? "自动推断" : "待确认，未解析") + option("dmy","D/M 日/月/年",order==="dmy") +
              option("mdy","M/D 月/日/年",order==="mdy") + "</select></label>";
          }).join("") + "</div>") + '<details class="map-fields"><summary>列映射</summary><div class="rule-fields"></div></details></section>';
    }).join("") + '</div><div class="actions"><label class="check"><input type="checkbox" id="save-plan">保存供换月复用</label><button type="button" id="map-apply">确认并应用映射</button></div>' +
    '<p class="form-error" id="map-error" role="alert"></p></details>';
}

function keyHeader(value) {
  return String(value ?? "").normalize("NFKC").trim().toLowerCase()
    .replace(/\(\s*(?:gbp|usd|eur|cny|hkd|jpy|元|万元|单|件|笔|个|%|英镑|美元|欧元|人民币)\s*\)$/, "").replace(/[\s_-]+/g, "");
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
    function syncShards() {
      let count = 0;
      for (const box of section.querySelectorAll("[data-shard]")) {
        box.disabled = !sheet.value || box.value === sheet.value;
        if (box.disabled) box.checked = false;
        if (box.checked) count++;
      }
      const summary = section.querySelector(".shards summary");
      if (summary) summary.textContent = "追加同角色分片" + (count ? " · 已选 " + count + " 张" : "");
    }
    section.querySelector(".shards")?.addEventListener("change", syncShards);
    function drawHeaders(preset) {
      syncShards();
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
      const decimal = section.querySelector(".map-decimal")?.value;
      const date_orders = Object.fromEntries([...section.querySelectorAll(".map-date")]
        .filter(el => el.value && fields[el.dataset.date]).map(el => [el.dataset.date, el.value]));
      const shards = [...section.querySelectorAll("[data-shard]:checked")].map(box=>box.value);
      mapping[section.dataset.role] = sheet ? {sheet, header, fields, ...(shards.length ? {shards}:{}), ...(decimal ? {decimal}:{}), ...(Object.keys(date_orders).length ? {date_orders}:{})} : null;
    }
    const useModel = imported.model;
    const originalCloud = cloudConfig;
    button.disabled = true;
    error.textContent = "";
    try {
      const response = await api("/api/import", {path: imported.path, document: imported.document, model: useModel, mapping,
        preview_digest: imported.preview_digest, save_mapping: $("#save-plan").checked,
        ...(useModel && cloudConfig ? {cloud: cloudConfig} : {})});
      if (useModel && originalCloud !== cloudConfig) throw new Error("模型设置已变化，请重新导入。");
      showInput({...response, batch:imported.batch}, useModel, await previousConfirmations(response).catch(() => ({})));
      reveal($("#sheet-mapping"));
    } catch (problem) {
      error.textContent = problem.message;
    } finally {
      button.disabled = false;
    }
  });
}

function ruleValues(row) {
  const values = {};
  for (const input of row.querySelectorAll("[data-field]")) {
    const key = input.dataset.field;
    const value = input.value.trim();
    if (fields[key].type === "boolean") values[key] = value === "" ? null : value === "true";
    else if (fields[key].type === "list") values[key] = splitStates(value);
    else values[key] = value || null;
  }
  return values;
}

function rulesFromForm() {
  const rules = {};
  for (const row of $("#rule-list").querySelectorAll(".rule")) {
    if (row.querySelector(".approved").checked) rules[row.dataset.metric] = ruleValues(row);
  }
  return rules;
}

function detail(label, sql) {
  return sql ? "<details><summary>" + esc(label) + "</summary><pre>" + esc(sql) + "</pre></details>" : "";
}

function agentPanel() {
  return '<details class="report-extra" id="agent-panel">' +
    '<summary>AI 偏差诊断</summary><div id="agent-controls" class="agent-actions">' +
    '<div id="cloud-config" class="cloud-config"><strong id="agent-target"></strong>' +
    '<button type="button" id="agent-settings">设置全局模型</button></div>' +
    '<button type="button" class="primary" id="agent-start">开始诊断</button></div>' +
    '<p id="agent-destination" class="agent-status"></p>' +
    '<details id="agent-advanced"><summary>高级选项 · 临时切换诊断工具</summary>' +
    '<label>仅本次诊断<select id="agent-provider"></select></label>' +
    '<p>提交后恢复跟随全局模型。其他 AI 功能不受影响。</p></details>' +
    '<div id="agent-prior"></div><div id="agent-output" class="agent-status" aria-live="polite"></div>' +
    '<details id="agent-transfer"><summary>手动传递任务</summary><button type="button" id="agent-task">下载复核任务</button>' +
    '<label for="agent-json">将 Agent 的 JSON 结果粘贴到这里</label>' +
    '<textarea id="agent-json" spellcheck="false"></textarea><button type="button" id="agent-import">整合到当前报告</button>' +
    '<p id="agent-error" class="form-error" role="alert"></p></details></details>';
}

function syncAgentOptions() {
  const control = $("#agent-provider");
  if (!control) return;
  const local = agents.filter(agent => agent.id !== "cloud");
  const selected = local.find(agent => agent.id === control.value);
  control.innerHTML = option("cloud", cloudConfig ? "跟随全局模型 · " + cloudConfig.model : "跟随全局模型（未启用）") +
    local.map(agent => option(agent.id, agent.label)).join("");
  control.value = selected?.id || "cloud";
  $("#agent-advanced").hidden = !local.length;
  $("#agent-target").textContent = selected ? "本次使用 · " + selected.label : cloudLabel();
  $("#agent-settings").hidden = Boolean(selected);
  $("#agent-settings").textContent = cloudConfig ? "切换全局模型" : "设置全局模型";
  $("#agent-start").disabled = control.disabled || (!selected && !cloudConfig);
  $("#agent-destination").textContent = "预计请求 1 次，校验失败最多重试 1 次，云端可能额外计费。只发送重要或算不了分组的偏差样例、指标汇总和证据摘要。不会发送整本 Excel、明细行、判定备注或业务 SQL 原文。";
}

function bindAgent(id) {
  clearTimeout(agentPoll);
  const start = $("#agent-start"), output = $("#agent-output"), error = $("#agent-error");
  const provider = $("#agent-provider");
  $("#agent-settings").onclick = openCloud;
  syncAgentOptions();
  provider.addEventListener("change", syncAgentOptions);
  function render(state) {
    if (report?.id !== id || !output.isConnected) return;
    clearTimeout(agentPoll);
    $("#accepted-review").innerHTML = acceptedReview(state);
    provider.disabled = state.status === "running";
    syncAgentOptions();
    start.textContent = provider.disabled ? "诊断中…" : state.status === "done" ? "重新诊断" : "开始诊断";
    $("#agent-prior").innerHTML = Object.values(state.previous_decisions || {}).map((d) =>
      '<p class="mapping-note">' + esc(labels[d.metric]) + " · 上次对该指标结论的处理是" +
      esc(d.decision) + "（#" + esc(d.run_id) + "，仅供参考）</p>").join("");
    const usage = state.calls ? " · 实际请求 " + state.calls + " 次（含重试 " + state.retries + " 次）" : "";
    if (state.status === "running") {
      output.textContent = (state.source || "Agent") + " 正在后台整理原因，可以继续使用看板。";
      agentPoll = setTimeout(refresh, 1700);
    } else if (state.status === "done") {
      output.innerHTML = '<p>模型原文（未核实） · ' + esc(state.source + usage) + '</p>' +
        state.items.map((item, index) => '<article class="agent-result" data-index="' + index +
        '" data-rejected="' + (item.review?.decision === "驳回") + '"><strong>' + esc(labels[item.metric]) +
        '</strong>' + (item.confidence ? ' <span class="agent-confidence">置信度　' + esc(item.confidence) + '</span>' : '') +
        '<p class="agent-assessment">' + esc(item.assessment) + '</p><p><strong>优先核对</strong>　' + esc(item.next_check) +
        '</p><details class="agent-evidence"><summary>查看证据（' + item.evidence_ids.length + '）</summary><ul>' +
        item.evidence_ids.map(key => '<li>' + esc(key) +
          (state.evidence_states?.[key] ? " · " + esc(state.evidence_states[key]) : "") + '</li>').join("") + '</ul></details>' +
        (item.review ? '<p><strong>' + (item.review.decision === "驳回" ? "已驳回" :
          "人工复核后 · " + esc(item.review.decision)) + "</strong> " + esc(item.review.final_assessment) + "</p>" : "") +
        '<button type="button" class="explore-more">深入分析原始数据 →</button>' +
        '<div class="decision-editor"><label hidden>修改后的结论<textarea rows="3" maxlength="1000"></textarea></label>' +
        '<input aria-label="复核备注" placeholder="复核备注（可选，仅本机保存）" maxlength="1000" value="' +
        esc(item.review?.note) + '"><div class="agent-actions">' +
        ["采纳", "修改后采纳", "驳回"].map((action) => '<button type="button" data-decision="' + action + '">' +
          action + "</button>").join("") + '</div><p class="form-error" role="alert"></p></div></article>').join("");
      output.onclick = async (event) => {
        const button = event.target.closest("[data-decision], .explore-more");
        if (!button) return;
        const article = button.closest(".agent-result");
        const item = state.items[Number(article.dataset.index)];
        if (button.matches(".explore-more")) {
          exploreMetric(item);
          return;
        }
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
      output.textContent = state.error + usage;
    } else {
      output.textContent = "诊断完成后可逐项核对证据、采纳或驳回，也可带着问题深入分析原始数据。";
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
    start.disabled = provider.disabled = true;
    try {
      const state = await api("/api/agent/run", job);
      if (!output.isConnected) return;
      provider.value = "cloud";
      $("#agent-advanced").open = false;
      render(state);
    } catch (problem) {
      if (!output.isConnected) return;
      provider.disabled = false;
      syncAgentOptions();
      output.textContent = problem.message;
    }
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

function issueTable(items, choosing = false, sample = false) {
  const headers = ["级别", "工作表", "单元格", "字段", "原值", "问题", "建议动作", choosing ? "选择排除" : "已排除"];
  if (sample) headers.pop();
  return table(headers, items.map((i, index) => {
    const examples = i.examples || [i];
    const sheets = [...new Set(examples.map(x => x.sheet))];
    const positions = examples.map(x => (sheets.length > 1 ? x.sheet + "!" : "") + x.cell);
    const grouped = i.count > 1;
    const statusWarning = !sample && i.severity === "警告" && i.field === "订单状态";
    const problem = plain(i.problem) + (statusWarning ? " · 影响 " + (i.count || 1) + " 行" : "");
    const location = grouped && sheets.length === 1 ? "示例行 " + examples.map(x => x.row).join("、") : positions.join("、");
    const row = cells([plain(i.severity), sheets.join("、"), location,
      i.field, i.raw ?? "（空）", problem, plain(i.action)]);
    if (sample) return row;
    const choice = choosing ? examples.map((x,n) => '<label><input type="checkbox" aria-label="排除 ' +
      esc(x.sheet + "!" + x.cell) + '" data-issue="' + index + '" data-example="' + n + '">' +
      (grouped ? esc(positions[n]) : "") + "</label>").join(" ") :
      grouped ? i.isolated_count + " 行" : i.isolated ? "是" : "否";
    return row.slice(0, -5) + "<td>" + choice + "</td></tr>";
  }));
}

function issueCountNote(total, displayed, shown) {
  const grouped = displayed < total ? "原始问题 " + total + " 项，状态警告按类型和状态值合并后共 " + displayed + " 项，每组最多列 3 个示例。" : "";
  const limited = displayed > shown ? "仅展示前 " + shown + " 项。" : "";
  return grouped || limited ? "<p>" + grouped + limited + "完整逐行记录见筛查 Excel。</p>" : "";
}

async function confirmIssues(payload, consent = {}) {
  const {path, mapping, document: note, version, mode, rules, months, confirmed_fields, strict_evidence} = payload;
  const {issues,group_rows,group_row_ids,total,issues_display_total,baseline_cached} = await api("/api/issues", {confirmed_missing_states:payload.confirmed_missing_states, standard:payload.standard, thresholds:payload.thresholds, baseline_profile_id:payload.baseline_profile_id, timing:payload.timing, preview_digest:payload.preview_digest, state_mapping:payload.state_mapping, gmv_unit:payload.gmv_unit, item_policy:payload.item_policy, path, mapping, document: note, version, mode, rules, months, confirmed_fields, strict_evidence});
  if (payload.baseline_profile_id) {
    payload.baseline_cache_only = baseline_cached;
    if (!baseline_cached && !consent.approved) {
      if (!confirm("将使用 " + cloudLabel() + " 检查尚未缓存的指标计算规则，每份文件调用一次。发送字段结构、计算规则、期间、行数、指纹及适用的分类规则或自定义 SQL。明细留在本机，调用可能计费。继续？")) return false;
      consent.approved = true;
    }
    $("#run").textContent = baseline_cached ? "沿用检查结果，本机校验中…" : "检查计算规则可复现性中…";
  }
  if (!issues.length) return true;
  // Inspect every group, including those outside the first 200 preview rows.
  if (mode === "excel" && !$("#review-hints").checked && Object.keys(group_rows).length &&
      Object.keys(group_rows).every(key=>key.startsWith("提示 · "))) return true;
  const dialog = $("#issue-dialog"), selected = new Set(), rowCounts = new Map();
  dialog.querySelector("h2").textContent = "核对行级问题 · " + payload.path.split(/[\\/]/).pop();
  const names = Object.keys(group_rows);
  $("#issue-options").innerHTML = names.map((key, j) =>
    '<label class="check"><input type="checkbox" data-group="' + j + '">' +
    esc(plain(key)) + "（" + group_rows[key] + " 行）</label>").join("");
  $("#issue-table").innerHTML = issueCountNote(total, issues_display_total ?? total, issues.length) +
    (issues_display_total || total > issues.length ? "<p>逐行勾选只排除所选单元格所在行。整类排除覆盖该条件下所有状态及行。</p>" : "") + issueTable(issues, true);
  const button = $("#isolate");
  button.disabled = true;
  button.textContent = "排除这些行并继续";
  dialog.onchange = ({target}) => {
    const item = issues[target.dataset.issue];
    const i = item?.examples?.[target.dataset.example] || item;
    const key = i ? i.condition + " · " + i.cell : names[target.dataset.group];
    if (target.checked) selected.add(key);
    else selected.delete(key);
    // Update only the toggled rows. Another checked condition may still cover the same row.
    for (const id of i ? [i.row_id] : group_row_ids[key]) {
      const count = (rowCounts.get(id) || 0) + (target.checked ? 1 : -1);
      if (count) rowCounts.set(id, count);
      else rowCounts.delete(id);
    }
    button.disabled = !rowCounts.size;
    button.textContent = "排除 " + rowCounts.size + " 行并继续";
  };
  dialog.returnValue = "stop";
  const action = await new Promise(resolve => {
    dialog.onclose = () => resolve(dialog.returnValue);
    dialog.showModal();
  });
  dialog.onchange = null;
  $("#issue-table").replaceChildren();
  if (action === "map") {
    const mappingPanel = $("#sheet-mapping");
    reveal(mappingPanel);
    mappingPanel.scrollIntoView({block: "start"});
  }
  if (action === "isolate" && selected.size) payload.isolate = [...selected];
  return action === "keep" || action === "isolate";
}

function issueSummary(result, total) {
  if (!result.issues?.length) return "";
  const visible = result.issues.slice(0, 200);
  const s = result.isolation;
  const notice = s.count ? '<p class="issue isolation-notice">已排除 ' + s.count +
    " 行，结果仅代表保留行。条件为" + esc(s.conditions.join("、")) + "。影响字段为" +
    esc(s.fields.join("、")) + "。</p>" : "";
  return notice + '<details class="report-extra"><summary>行级问题 · ' + total +
    " 项" + (s.count ? "" : " · 未排除行") + "</summary>" + issueCountNote(total, result.issues_display_total ?? total, visible.length) + issueTable(visible) + "</details>";
}

function baselineSource(source) {
  if (!source) return "";
  return table(["标准值提供方","版本或日期","备注"], [cells([source.provider,source.version,source.note])]) +
    "<p>标准值指纹 " + esc(source.digest) + "</p>" + Object.values(source.mapping).map(m=>
      "<p>" + esc(m.sheet + " · 表头第 " + m.header + " 行 · " + Object.entries(m.fields).map(([k,n])=>k+" 第 "+n+" 列").join("，")) + "</p>").join("");
}

function baselineSummary(info, names) {
  if (!info) return "";
  return baselineSource(info.provenance) + "<p>" + esc(plain(info.source)) + " · " + esc(info.months?.join("、") || "期间不可验证") + "</p>" +
    (info.version_note ? "<p>" + esc(plain(info.version_note)) + "</p>" : "") +
    table(["指标", info.kind === "cloud" ? "检查计算规则版本" : "标准值计算规则版本", "覆盖分组数", "不可比原因"], Object.entries(info.metrics).map(([key, meta]) =>
      cells([names[key], meta.version?.slice(0,12), meta.coverage, plain(meta.reason) || "—"]))) +
    (info.values ? table(["指标", "分组", info.standard ? standardLabel(info.standard) : info.kind === "cloud" ? "模型值" : "标准值"], Object.entries(info.values).flatMap(([k,values]) =>
      Object.entries(values).map(([bucket,value]) => cells([names[k],bucket,value])))) : "");
}

function localTime(value) {
  return new Date(value).toLocaleString("zh-CN", {hour12: false});
}

$("#try-demo").onclick = async event => {
  const button = event.currentTarget;
  button.disabled = true;
  try {
    showReport(await api("/api/demo", {}));
    await refreshHistory();
  } catch (error) { window.alert(error.message); }
  finally { button.disabled = false; }
};

async function refreshHistory(initial = false) {
  const root = $("#history-list");
  try {
    const history = await api("/api/history");
    $("#history-count").textContent = history.length + " 条";
    root.innerHTML = history.length ? table(["编号", "运行时间", "工作簿", "报表版本", "排除情况", "SQL 来源", "报告"],
      history.map((row) => cells(["#" + row.id, localTime(row.created), row.name, modes[row.mode] || "旧版记录", isolationLabel(row), plain(row.engine)]).replace(
        "</tr>", '<td><button type="button" data-id="' + row.id + '">查看</button></td></tr>'))) : "<p>暂无记录。</p>";
    for (const button of root.querySelectorAll("[data-id]")) {
      button.addEventListener("click", async () => {
        try {
          const selected = await loadReport(button.dataset.id);
          if ($("#history-dialog").open) $("#history-dialog").close();
          showReport(selected);
        } catch (error) {
          root.insertAdjacentHTML("afterbegin", '<p class="form-error" role="alert">' + esc(error.message) + "</p>");
        }
      });
    }
    if (initial && history.length && location.hash !== "#last" && !imported && !report) {
      try {
        const requested = location.hash.match(/^#run-(\d+)$/)?.[1];
        const last = await loadReport(requested || history[0].id);
        if (!imported && !report && location.hash !== "#last") {
          showReport(last, !requested);
          $("#empty").hidden = true;
          if (location.hash) {
            const target = document.getElementById(location.hash.slice(1));
            if (target) { target.scrollIntoView(); highlight(location.hash); }
          }
          if (lastPath) {
            $("#resume-open").title = "上次读入的文件 · " + lastPath.split(/[\\/]/).pop();
            $("#theme").after($("#resume-open"));
          }
        }
      } catch (error) {
        root.insertAdjacentHTML("afterbegin", '<p class="form-error" role="alert">' + esc(error.message) + "</p>");
      }
    }
  } catch (error) {
    root.textContent = error.message;
  }
}

$("#history-cleanup").onclick = async event => {
  const button = event.currentTarget, status = $("#cleanup-status");
  button.disabled = true;
  try {
    const keep = $("#history-keep").valueAsNumber;
    const {count, preview} = await api("/api/history/cleanup", {keep});
    status.textContent = count ? "可清理 " + count + " 条记录。" : "没有可清理的记录。";
    if (!count || !window.confirm("将备份历史库并删除 " + count + " 条旧记录，确认清理？")) return;
    const done = await api("/api/history/cleanup", {keep, preview, confirm:true});
    status.textContent = "已清理 " + done.count + " 条。备份位置 " + done.backup;
    await refreshHistory();
  } catch (error) { status.textContent = error.message; }
  finally { button.disabled = false; }
};

$("#history-expand").onclick = () => {
  $("#history-dialog").showModal();
  $("#history-close").focus();
};
$("#history-close").onclick = () => $("#history-dialog").close();

$("#add").addEventListener("click", () => openImport());
function openImport(context = null) {
  pendingExploration = context;
  $("#import-guide").hidden = Boolean(context || imported);
  $("#model").checked = $("#combine-files").checked = false;
  $("#explore-import").hidden = !context;
  $("#extra-document").hidden = Boolean(context);
  $("#model-option").hidden = Boolean(context) || !(cloudConfig || serverModel);
  if (context) {
    $("#explore-import").textContent = "请重新读入报告 #" + context.run.id + " 的原工作簿「" + context.run.name +
      "」。本次只在本机核对文件并填写问题，不向模型发送数据。";
  }
  $("#import-error").textContent = "";
  $("#doc-file").value = "";
  $("#doc-text").value = "";
  $("#extra-document").open = false;
  resetFiles();
  $("#path").value = lastPath;
  $("#import-dialog").showModal();
  $("#path").focus();
}
$("#import-dialog").onclose = () => { pendingExploration = null; };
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
function selectedMonths() {
  return [...document.querySelectorAll("[data-month]:checked")].map(el => el.value);
}

function syncStandard() {
  const kind = $("#baseline-type").value;
  const enabled = ["external","snapshot"].includes(kind);
  const control = $("#standard");
  if (!enabled && !control.disabled) {
    control.dataset.choice = control.value;
    control.value = "exact";
  } else if (enabled && control.disabled) {
    control.value = control.dataset.choice || "exact";
  }
  control.disabled = !enabled;
  const type = control.value;
  $("#direction-field").hidden = type !== "threshold";
  $("#half-widths").hidden = type !== "interval" || kind !== "snapshot";
  $("#standard-note").hidden = enabled && type === "exact";
  if (!enabled) {
    $("#standard-note").textContent = "选自选标准值文件或冻结快照后可用。";
    return;
  }
  $("#standard-note").textContent = (type === "interval"
    ? kind === "snapshot" ? "以各组冻结报表上的值为中心。请为已选指标填写半宽，转化率用小数。已有区间的快照留空以沿用原边界。"
      : "文件中每项指标提供两列，例如 GMV下限、GMV上限。"
    : "以各组指标列或冻结报表上的值为阈值。") + "按闭合边界判定，不额外放宽允许误差。差额为到最近边界的距离。";
}
$("#standard").onchange = syncStandard;

async function syncBaseline() {
  syncStandard();
  const kind = $("#baseline-type").value;
  $("#baseline-options summary").textContent = "标准值设置与导出 · " + $("#baseline-type").selectedOptions[0].textContent;

  if (kind === "business" && !$("#business-panel").hidden) $("#business-panel").open = true;

  $("#snapshot-field").hidden = kind !== "snapshot";
  $("#baseline-export").hidden = $("#check-note").hidden = $("#cache-note").hidden = kind !== "cloud";
  $("#baseline-preview").textContent = kind === "cloud" ? "预览检查结果" : "预览所选标准值";
  $("#baseline-preview").hidden = kind === "history";
  $("#baseline-summary").textContent = kind === "history" ? "按历史运行逐组匹配，运行后查看来源。" : "";
  if (kind === "snapshot") {
    try {
      const entries = await api("/api/baselines");
      $("#snapshot-id").innerHTML = option("", entries.length ? "请选择快照" : "请先从稽核报告冻结快照") +
        entries.map(i => option(i.id, "#" + i.id + " · " + i.name + " · " + i.months.join("、") +
          " · " + i.confirmed_by + " · " + localTime(i.created) + " " + i.note)).join("");
    } catch (err) { $("#run-error").textContent = err.message; }
  }
}

$("#baseline-type").addEventListener("change", syncBaseline);
$("#rules-section").addEventListener("input", () => { $("#baseline-summary").textContent = ""; });
$("#strict-evidence").onchange = event => {
  document.querySelectorAll(".field-check").forEach(el => { el.hidden = event.target.checked || el.querySelector("input").disabled; });
};
$("#freeze-cancel").onclick = () => $("#freeze-dialog").close();
function openFreeze(result) {
  const dialog = $("#freeze-dialog");
  $("#freeze-form").reset();
  $("#freeze-error").textContent = "";
  $("#freeze-details").textContent = "#" + result.id + " · " + result.name + " · " + result.months.join("、") +
    "。保存当前对账分组和计算规则版本。未完成指标没有标准值。";
  $("#freeze-form").onsubmit = async event => {
    event.preventDefault();
    const button = event.submitter;
    button.disabled = true;
    try {
      const frozen = await api("/api/baselines/freeze", {run_id:result.id, confirmed_by:$("#freeze-by").value, note:$("#freeze-note").value});
      dialog.close();
      $("#freeze").textContent = "已冻结快照 #" + frozen.id;
      if ($("#baseline-type").value === "snapshot") await syncBaseline();
    } catch (err) { $("#freeze-error").textContent = err.message; }
    finally { button.disabled = false; }
  };
  dialog.showModal();
}

let chosenFiles = [], filePreview = null;
function resetFiles(files = []) {
  chosenFiles = [...files];
  filePreview = null;
  $("#file-preview").replaceChildren();
  $("#import-stage").textContent = "";
  $("#import-submit").textContent = "读入数据";
  if (files.length) $("#path").value = "";
  else $("#source-files").value = "";
}
$("#path").oninput = () => resetFiles();
$("#combine-files").onchange = () => resetFiles(chosenFiles);
$("#source-files").onchange = e => resetFiles(e.target.files);
$("#file-drop").ondragover = e => { e.preventDefault(); $("#file-drop").classList.add("dragging"); };
$("#file-drop").ondragleave = () => $("#file-drop").classList.remove("dragging");
$("#file-drop").ondrop = e => {
  e.preventDefault();
  $("#file-drop").classList.remove("dragging");
  $("#source-files").files = e.dataTransfer.files;
  resetFiles(e.dataTransfer.files);
};

async function uploadFile(file) {
  if (file.size > 128 * 1024 ** 2) throw new Error(file.name + " 超过 128 MB，请粘贴本机完整路径或拆分后再选。");
  const response = await trackedRequest("/api/files/upload", {method:"POST", body:file,
    headers:{"Content-Type":"application/octet-stream", "X-Filename":encodeURIComponent(file.name)}});
  const out = await response.json();
  if (!response.ok) throw new Error(file.name + " · " + out.error);
  return out.path;
}

function baselineStandard() {
  return $("#standard").value === "threshold" ? $("#direction").value : $("#standard").value;
}

function baselineOptions(input) {
  const root = input.closest(".baseline-picker"), box = root.querySelector(".baseline-map");
  const baseline_meta = Object.fromEntries([...root.querySelectorAll("[data-meta]")].map(el=>[el.dataset.meta,el.value]));
  if (!box.dataset.digest) return {baseline_meta};
  if (box.dataset.type !== baselineStandard() || box.dataset.path !== input.value.trim())
    throw new Error("文件或标准值类型已更改，请重新读取标准值表头。");
  const baseline_mapping = {};
  for (const section of box.querySelectorAll("[data-report-role]")) {
    const sheet = section.querySelector(".map-sheet").value;
    if (!sheet) continue;
    if (section.dataset.loading) throw new Error("请先核对标准值表头行并等待读取完毕。");
    const header = Number(section.querySelector(".map-header").value);
    const fields = Object.fromEntries([...section.querySelectorAll("[data-column]")].filter(el=>el.value)
      .map(el=>[el.dataset.column,Number(el.value)]));
    baseline_mapping[section.dataset.reportRole] = {sheet,header,fields};
  }
  return {baseline_mapping,baseline_digest:box.dataset.digest,baseline_meta};
}

async function mapBaseline(input, box) {
  const path = input.value.trim(), standard = baselineStandard();
  if (!path) throw new Error("请先选择标准值文件。");
  const data = await api("/api/baselines/mapping",{path,standard});
  if (input.value.trim() !== path || standard !== baselineStandard()) return;
  Object.assign(box.dataset,{digest:data.digest,type:standard,path});
  box.innerHTML = '<p role="status">' + esc(plain(data.message)) + '</p><div class="mapping-list"></div><button type="button">保存标准值映射</button>';
  for (const [role,columns] of Object.entries(data.fields)) {
    const item = data.mapping[role], section = document.createElement("section");
    section.className = "mapping-role";
    section.dataset.reportRole = role;
    section.innerHTML = '<div class="mapping-top"><label>' + (role==="07"?"月度标准值":"品类标准值") +
      '<select class="map-sheet">' + option("", "未选择") + data.catalog.map(s=>option(s.name,s.name,s.name===item?.sheet)).join("") +
      '</select></label><label>表头行<input type="number" class="map-header" min="1" max="1048576"></label></div><div class="rule-fields"></div>';
    box.querySelector(".mapping-list").append(section);
    const sheet = section.querySelector(".map-sheet"), header = section.querySelector(".map-header");
    header.value = item?.header || 1;
    let revision = 0;
    async function draw(preset) {
      const current = ++revision, fields = section.querySelector(".rule-fields");
      fields.replaceChildren();
      section.dataset.loading = "";
      header.disabled = !sheet.value;
      if (!sheet.value) return;
      if (!header.value || !header.validity.valid) {
        section.dataset.loading="invalid";
        box.querySelector("p").textContent="请输入有效的表头行号。";
        return;
      }
      section.dataset.loading = "yes";
      try {
        const row = Number(header.value);
        const head = data.catalog.find(s=>s.name===sheet.value)?.headers[row-1] ||
          (await api("/api/headers",{path,sheet:sheet.value,row})).headers;
        if (current !== revision) return;
        fields.innerHTML = columns.map((col,i)=>'<label>' + esc(col) +
          (standard==="interval" && i && !col.endsWith("上限") ? "下限" : "") +
          '<select data-column="' + esc(col) + '">' + option("", "未映射") +
          head.map((name,n)=>name ? option(n+1,(n+1)+" · "+name,preset?.[col]===n+1) : "").join("") + '</select></label>').join("");
        section.dataset.loading = "";
      } catch (e) { box.querySelector("p").textContent=e.message; }
    }
    sheet.onchange = header.onchange = () => draw();
    await draw(item?.fields);
  }
  box.querySelector("button").onclick = async () => {
    const status = box.querySelector("p");
    try {
      const options = baselineOptions(input);
      const result = await api("/api/baselines/mapping",{path,standard,save:true,digest:data.digest,mapping:options.baseline_mapping});
      status.textContent = result.message;
    } catch (e) { status.textContent = e.message; }
  };
}

function renderBaselinePickers(data) {
  const root = $("#baseline-fields");
  root.replaceChildren();
  const names = [data.name, ...(data.batch || []).map(f=>f.path.split(/[\\/]/).pop())];
  names.forEach((name, index) => {
    const picker = $("#baseline-picker").content.firstElementChild.cloneNode(true);
    const path = picker.querySelector("input[type=text]");
    const file = picker.querySelector("input[type=file]");
    const button = picker.querySelector("button");
    const box = picker.querySelector(".baseline-map");
    picker.querySelector(".map-baseline").onclick = async event => {
      const btn = event.currentTarget;
      btn.disabled = true;
      try { await mapBaseline(path,box); }
      catch(e) { $("#run-error").textContent=e.message; }
      finally { btn.disabled=false; }
    };
    path.id = index ? "baseline-path-" + index : "baseline-path";
    if (names.length > 1) picker.querySelector("span").textContent = name + " · 对应标准值 Excel 路径";
    path.oninput = () => {
      box.replaceChildren();
      delete box.dataset.digest;
      for (const field of picker.querySelectorAll("[data-meta]")) field.value = "";
      $("#baseline-type").value = "external";
      syncBaseline();
      $("#run-error").textContent = "";
    };
    button.onclick = () => file.click();
    file.onchange = async () => {
      const selected = file.files[0];
      if (!selected) return;
      file.value = "";
      path.value = "";
      path.oninput();
      path.disabled = button.disabled = true;
      button.textContent = "读取中…";
      try {
        if (!/\.(xlsx|xlsm|xls|xlsb|xltx|xltm)$/i.test(selected.name)) throw new Error("请选择 Excel 标准值文件。");
        path.value = await uploadFile(selected);
        if (path.isConnected) path.oninput();
      } catch (error) {
        if (path.isConnected) $("#run-error").textContent = "标准值文件读取失败。" + error.message;
      } finally {
        path.disabled = button.disabled = false;
        button.textContent = "选择标准值文件";
      }
    };
    root.append(picker);
  });
}

async function selectedFiles() {
  if (filePreview) return filePreview;
  let path = $("#path").value.trim();
  if (chosenFiles.length) {
    if (chosenFiles.length > 32) throw new Error("一次最多 32 个文件，请按数据集拆分为多批。");
    const paths = [];
    for (const file of chosenFiles) {
      $("#import-stage").textContent = "正在本机暂存文件 " + (paths.length + 1) + " / " + chosenFiles.length;
      paths.push(await uploadFile(file));
    }
    path = paths.join("\n");
  }
  if (!path) throw new Error("请选择文件或粘贴路径。");
  if (!/[\n\r]|\.(?:csv|tsv)"?$/i.test(path)) return {path};
  const paths = path.split(/[\r\n]+/).map(p=>p.trim()).filter(Boolean);
  const independent = paths.length > 1 && !$("#combine-files").checked;
  if (new Set(paths).size !== paths.length) throw new Error("重复选入同一文件，请移除重复路径。");
  if (paths.length > 32) throw new Error("一次最多 32 个文件，请按数据集拆分为多批。");
  const inputs = [], sheets = [];
  const datasets = independent ? paths : [path];
  for (const file of datasets) {
    $("#import-stage").textContent = "正在生成预览 " + (inputs.length + 1) + " / " + datasets.length;
    const preview = await api("/api/files/preview", {path:file});
    inputs.push({path:file, preview_digest:preview.digest});
    for (const sheet of preview.sheets) sheets.push({...sheet, name:independent ? file.split(/[\\/]/).pop() + " · " + sheet.name : sheet.name});
  }
  $("#file-preview").innerHTML = "<p>请核对编码和列分隔。每表最多预览前 5 行、16 列。</p>" +
    sheets.map(sheet => "<strong>" + esc(sheet.name + " · " + sheet.reader) + "</strong>" +
      table(Array.from({length:Math.max(0,...sheet.rows.map(r=>r.length))}, (_,i)=>"列 " + (i+1)),
        sheet.rows.map(cells))).join("");
  filePreview = {...inputs[0], batch:inputs.slice(1)};
  $("#import-stage").textContent = "预览完成 · " + sheets.length + " 张表，" +
    (independent ? inputs.length + " 份独立数据" : "1 份数据") + "。请核对后确认读入。";
  return null;
}

$("#import-form").addEventListener("submit", async (event) => {
  event.preventDefault();
  const button = $("#import-submit");
  const context = pendingExploration;
  const useModel = !context && $("#model").checked;
  $("#import-error").textContent = "";
  button.disabled = true;
  button.textContent = "读入中…";
  try {
    const selection = await selectedFiles();
    if (!selection || !$("#import-dialog").open) return;
    const {batch, ...first} = selection;
    $("#import-stage").textContent = "正在识别工作表、映射字段并读取数据…";
    const data = await api("/api/import", {...first, model: useModel, document: $("#doc-text").value,
      ...(context ? {explore_run: context.run.id} : {}),
      ...(useModel && cloudConfig ? {cloud: cloudConfig} : {})});
    $("#import-stage").textContent = "已读入 " + data.sheets.length + " 张表，正在核对历史确认记录…";
    const dates = await previousConfirmations(data).catch(() => ({}));
    if (!$("#import-dialog").open || pendingExploration !== context) return;
    showInput({...data,batch}, useModel, dates);
    $("#run-error").textContent = "";
    $("#import-dialog").close();
    if (context) {
      workspaceState(false);
      fillExploration(context);
    } else {
      $("#input-section").scrollIntoView({block: "start"});
    }
  } catch (error) {
    const output = $("#import-error");
    $("#import-stage").textContent = "";
    if (filePreview && error.message.includes("重新预览")) { filePreview = null; $("#file-preview").replaceChildren(); }
    if (error.message.includes("应有且仅有一张")) {
      output.textContent = "当前服务仍要求旧模板。请双击项目的「启动看板.cmd」，在新打开的页面添加文件，无需改名。";
    } else {
      output.textContent = error.message;
    }
  } finally {
    button.disabled = false;
    button.textContent = filePreview ? "确认预览并读入" : "读入数据";
  }
});
async function executeBatch(payload, batch, action, baselinePaths) {
  const root = $("#batch-results");
  root.replaceChildren();
  const first = imported, consent = {};
  let latest;
  for (const [index,file] of [null, ...batch].entries()) {
    const line = document.createElement("div");
    root.append(line);
    let name = file ? file.path.split(/[\\/]/).pop() : first.name;
    line.textContent = name + " · 处理中…";
    try {
      let current = payload;
      if (file) {
        const data = await api("/api/import", {...file, document:payload.document});
        name = data.name;
        if (!data.version || !data.months.length) throw new Error("未识别期间或映射有变化，请单独导入核对。");
        if (!confirm(name + " · " + data.months.join("、") + "。确认沿用首份文件已确认的指标计算规则和设置？")) {
          line.textContent = name + " · 已跳过";
          continue;
        }
        const mapping = Object.fromEntries(data.roles.map(r => [r.id, data.layout[r.id] || null]));
        current = {...payload, ...file, version:data.version, months:data.months, mapping, isolate:[], confirmed_missing_states:{}};
        current.field_sources = Object.fromEntries(Object.entries(payload.field_sources).map(([key, sources]) =>
          [key, Object.fromEntries(Object.keys(sources).map(field => [field, "手动填写"]))]));
      }
      current.baseline_path = baselinePaths[index] || null;
      if (current.baseline_path) {
        delete current.baseline_mapping;
        delete current.baseline_digest;
        Object.assign(current,baselineOptions(document.querySelectorAll("#baseline-fields input[type=text]")[index]));
      }
      line.textContent = name + " · 核对行级问题…";
      if (!await confirmIssues(current, consent)) {
        line.textContent = name + " · 已取消，调整映射请单独导入";
        continue;
      }
      line.textContent = name + " · 正在校验…";
      if (action === "export") {
        const out = await api("/api/baselines/export", current);
        line.textContent = name + " · " + out.usage + " · " + out.path;
      } else if (action === "preview") {
        line.innerHTML = "<strong>" + esc(name) + "</strong>" +
          baselineSummary(await api("/api/baselines/preview", current), activeLabels);
      } else {
        latest = await api("/api/run", current);
        const id = latest.id;
        line.textContent = name + " · " + (latest.cloud_origin ? latest.cloud_origin.usage + " · " : "") + plain(latest.conclusion.status) + " ";
        const view = document.createElement("button");
        view.textContent = "查看报告 #" + id;
        view.onclick = async () => showReport(await loadReport(id));
        line.append(view);
      }
    } catch (error) {
      line.className = "form-error";
      line.textContent = name + " · " + error.message;
      if (error.message.includes("操作已取消")) break;
    }
  }
  if (latest) {
    showReport(latest, true);
    await refreshHistory();
  }
}

function confirmThresholds(thresholds, standard) {
  const entries = Object.entries(thresholds);
  // Check the mantissa directly so small decimal inputs are never rounded to zero.
  if (!entries.some(([,limits]) => Object.values(limits).some(v => /[1-9]/.test(v.split(/e/i)[0])))) return true;
  const lines = entries.map(([key,t]) => activeLabels[key] + "：绝对允许误差 " + t.absolute +
    "、相对允许误差 " + t.relative + "、重要性 " + t.materiality);
  const note = standard && standard !== "exact" ? "标准范围和上下限不会因允许误差而放宽。" : "相对允许误差按比例填写，0.01 表示 1%。";
  return window.confirm("请核对各指标的允许误差与重要性\n\n" + lines.join("\n") + "\n\n" + note + "\n确认运行校验？");
}

async function executeAudit(action) {
  if (imported.mapping_changed?.length) {
    $("#run-error").textContent = plain(imported.plan_status);
    reveal($("#sheet-mapping"));
    $("#sheet-mapping").scrollIntoView();
    return;
  }
  const exporting = action === "export", preview = action === "preview";
  if (!$("#top-n").checkValidity()) { reveal($("#top-n")); $("#top-n").reportValidity(); return; }
  const button = $("#run");
  const rules = rulesFromForm();
  const errorBox = $("#run-error");
  const confirmed_missing_states = {};
  const months = selectedMonths(), confirmed_fields = {}, strict_evidence = $("#strict-evidence").checked;
  if (!months.length || !$("#period-ok").checked) {
    errorBox.textContent = "请勾选月份并确认本次稽核期间。";
    $("#period-ok").focus();
    return;
  }
  if (!Object.keys(rules).length) {
    errorBox.textContent = "请至少确认一项指标计算规则。";
    return;
  }
  for (const rule of $("#rule-list").querySelectorAll(".rule")) {
    if (!rule.querySelector(".approved").checked) continue;
    const metric = rule.dataset.metric;
    const checks = [...rule.querySelectorAll("[data-confirm]:not(:disabled)")];
    if (checks.length && strict_evidence) continue;
    const missing = rule.querySelector("[data-confirm-missing]");
    if (missing && !missing.checked) {
      errorBox.textContent = activeLabels[metric] + " · " + rule.querySelector(".state-warning span").textContent +
        "请修改状态或勾选「我确认」后继续。";
      reveal(missing);
      missing.focus();
      return;
    }
    if (missing) confirmed_missing_states[metric] = rules[metric].states;
    confirmed_fields[metric] = {};
    for (const input of checks) {
      const field = input.dataset.confirm;
      if (!input.checked) {
        errorBox.textContent = "请逐项确认" + activeLabels[metric] + "的「" + fields[field].label + "」，或开启缺少依据时不计算。";
        input.focus();
        return;
      }
      confirmed_fields[metric][field] = rules[metric][field];
    }
    const empty = [...rule.querySelectorAll("[data-field]")].find((item) => !item.value.trim());
    if (empty) {
      errorBox.textContent = "请先补全" + activeLabels[rule.dataset.metric] + "的「" + fields[empty.dataset.field].label + "」。";
      reveal(empty);
      empty.focus();
      empty.setCustomValidity(errorBox.textContent);
      empty.reportValidity();
      empty.setCustomValidity("");
      return;
    }
  }
  const baseline_type = $("#baseline-type").value;
  const useBaseline = !exporting && baseline_type === "external";
  const inputs = [...document.querySelectorAll("#baseline-fields input[type=text]")];
  const baselinePaths = useBaseline ? inputs.map(input => input.value.trim()) : [];
  const missingPath = useBaseline && inputs.find(input => !input.value.trim() || input.disabled);
  if (missingPath) {
    errorBox.textContent = missingPath.disabled ? "标准值文件正在读取，请稍候。" : "请为每份数据选择标准值文件或填写本机路径。";
    $("#baseline-options").open = true;
    reveal(missingPath);
    missingPath.focus();
    return;
  }
  const useCloud = exporting || baseline_type === "cloud";
  const batch = imported.batch || [];
  if (batch.length && !useCloud && !useBaseline && baseline_type !== "history") {
    errorBox.textContent = "多份独立文件可选自动历史、计算规则可复现性检查或逐份指定标准值文件。使用其他参照时，请单独导入对应文件。";
    return;
  }
  if (useCloud && !cloudConfig) {
    errorBox.textContent = "计算规则可复现性检查缺少接口配置。请在云端模型设置中配置并启用服务地址、模型 ID 和 API Key。";
    return;
  }
  $("#baseline-export").disabled = $("#baseline-preview").disabled = button.disabled = true;
  $("#add").disabled = true;
  button.textContent = "校验中…";
  errorBox.textContent = "";
  try {
    if (!$("#refund-threshold").checkValidity()) {
      reveal($("#timing"));
      $("#refund-threshold").reportValidity();
      return;
    }
    const timing = Object.fromEntries([...document.querySelectorAll("[data-time]")].map(i => [i.dataset.time, i.value]));
    const payload = {path: imported.path, preview_digest: imported.preview_digest, document: imported.document, version: imported.version,
      model: action === "run" && !useBaseline && imported.model, months, timing, refund_threshold:$("#refund-threshold").valueAsNumber, confirmed_fields, confirmed_missing_states, strict_evidence,
      baseline_type, snapshot_id:Number($("#snapshot-id").value), mode: exporting || (preview && useCloud) ? "source" : "excel",
      rules, baseline_path: baselinePaths[0] || null, top_n: $("#top-n").valueAsNumber};
    if (["external","snapshot"].includes(baseline_type)) {
      payload.standard = baselineStandard();
      if (useBaseline && !batch.length) Object.assign(payload,baselineOptions(inputs[0]));
      if (baseline_type === "snapshot" && payload.standard === "interval")
        payload.half_widths = Object.fromEntries([...document.querySelectorAll("[data-width]")].map(el => [el.dataset.width,el.value]));
    }
    payload.thresholds = {};
    for (const article of document.querySelectorAll("#rule-list .rule")) {
      const key = article.dataset.metric;
      if (!rules[key]) continue;
      payload.thresholds[key] = {};
      for (const input of article.querySelectorAll("[data-limit]")) {
        const value = input.value.trim();
        if (!/^(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d{1,3})?$/i.test(value)) {
          reveal(input);
          input.focus();
          throw new Error(activeLabels[key] + " 的允许误差和多大差额算重要须为非负数。");
        }
        payload.thresholds[key][input.dataset.limit] = value;
      }
    }
    if (useCloud) {
      payload.baseline_profile_id = cloudConfig.profile_id;
      payload.model = false;
    } else if (payload.model && cloudConfig) payload.cloud = cloudConfig;
    if (payload.mode === "excel") {
      payload.report_sql = Object.fromEntries([...document.querySelectorAll("[data-business]")]
        .filter((input) => input.value.trim()).map((input) => [input.dataset.business, input.value]));
      const missing = Object.keys(payload.report_sql).filter((key) => !rules[key]);
      if (missing.length) throw new Error("请先勾选已填写 SQL 的指标，或清空对应查询。涉及 " + missing.map(k => activeLabels[k]).join("、"));
    }
    payload.state_mapping = Object.create(null);
    for (const line of $("#state-map").value.split(/\r?\n/).filter(v=>v.trim())) {
      const pair = line.split("=").map(v=>v.trim());
      if (pair.length !== 2 || !pair[0] || !pair[1] || Object.hasOwn(payload.state_mapping,pair[0])) {
        reveal($("#state-map"));
        throw new Error("请逐行填写不重复的状态映射，例如 1=已支付。");
      }
      payload.state_mapping[pair[0]] = pair[1];
    }
    payload.gmv_unit = rules.gmv ? $("#gmv-unit")?.value : "";
    payload.field_sources = {};
    for (const row of $("#rule-list").querySelectorAll(".rule")) {
      const key = row.dataset.metric;
      if (!rules[key]) continue;
      payload.field_sources[key] = Object.fromEntries([...row.querySelectorAll("[data-field]")].map(input => {
        const field = input.dataset.field;
        const box = row.querySelector('[data-confirm="' + field + '"]');
        const reused = !strict_evidence && box?.checked && box.dataset.reused;
        return [field, reused ? "历史确认" : input.dataset.edited || imported.saved.includes(key) ? "手动填写" :
          imported.model && !imported.draft_warning ? "模型建议" : "默认值"];
      }));
    }
    payload.item_policy = itemPolicy();
    payload.mapping = currentMapping();
    if (action === "run" && !confirmThresholds(payload.thresholds, payload.standard)) return;
    if (batch.length) {
      await executeBatch(payload, batch, action, baselinePaths);
      return;
    }
    if (!await confirmIssues(payload)) return;
    if (exporting) {
      const out = await api("/api/baselines/export", payload);
      $("#baseline-options").open = true;
      $("#baseline-summary").textContent = out.usage + " · 已导出检查结果 · " + out.path;
      return;
    }
    if (preview) {
      $("#baseline-summary").innerHTML = baselineSummary(await api("/api/baselines/preview", payload), activeLabels);
      return;
    }
    showReport(await api("/api/run", payload));
    await refreshHistory();
  } catch (error) {
    errorBox.textContent = error.message;
  } finally {
    $("#baseline-export").disabled = $("#baseline-preview").disabled = button.disabled = false;
    $("#add").disabled = false;
    button.textContent = "运行校验";
  }
}
$("#run").onclick = () => executeAudit("run");
$("#baseline-export").onclick = () => executeAudit("export");
$("#baseline-preview").onclick = () => executeAudit("preview");
function setMetricList(metrics) {
  activeLabels = Object.fromEntries(metrics.map(item => [item.key, item.label]));
  activeDefinitions = Object.fromEntries(metrics.map(item => [item.key, item]));
}

$("#add").disabled = true;
api("/api/config").then(async (config) => {
  fields = config.fields;
  metricExamples = config.examples;
  metricFields = config.metric_fields;
  setMetricList(config.metrics);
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
    $("#resume-note").textContent = "重新读入最新数据。单独补充的计算规则文档需再次提供。";
    $("#resume-open").textContent = "重新读入";
  }
  if ($("#import-dialog").open && !$("#path").value) $("#path").value = lastPath;
  syncAgentOptions();
  refreshHistory(true);
  if (location.hash === "#last" && lastPath && !$("#import-dialog").open) {
    $("#add").click();
    $("#model").checked = false;
    $("#import-form").requestSubmit();
  }
}).catch(() => {
  $("#empty").textContent = "无法读取指标配置，请检查 metrics.json 并重新启动看板。";
});

// Approval reuses the server-side draft. Editing input
// or closing the dialog invalidates even an in-flight generation response.
{
  const dialog = $("#metric-dialog"), form = $("#metric-draft"), review = $("#metric-review");
  const message = $("#metric-message"), generate = $("#metric-generate"), approve = $("#metric-approve");
  const checks = $("#metric-confirmations");
  let version = 0, draft = null, saving = false;
  function resetReview() {
    version++;
    draft = null;
    approve.disabled = true;
    generate.disabled = false;
    review.hidden = true;
    checks.replaceChildren();
    sample.replaceChildren();
    $("#metric-sql").textContent = message.textContent = "";
  }
  const catalog = $("#catalog-dialog"), list = $("#catalog-list"), status = $("#catalog-status");
  const preview = $("#metric-preview"), sample = $("#metric-sample");
  let entries = [], editing = null, special = false, preset = null;

  const setup = $("#metric-config");
  const cfg = name => $("#cfg-" + name);
  let configured = false;

  function inputContext() {
    if (!imported?.version || !selectedMonths().length) throw new Error("请先导入工作簿、确认映射并选择校验月份。");
    return {path:imported.path, version:imported.version, document:imported.document, preview_digest:imported.preview_digest,
      mapping:currentMapping(), months:selectedMonths()};
  }

  function readParts() {
    return [...cfg("parts").querySelectorAll("[data-part]")].map(node => {
      const type = node.querySelector("[data-kind]")?.value || cfg("type").value;
      const value = node.querySelector("[data-value]").value;
      if (type === "distinct") return {type, key:value};
      return {type, field:value, ...(node.querySelector("[data-adjust]")?.checked ? {adjust:true} : {})};
    });
  }

  function definition() {
    const [first,second] = readParts();
    const calculation = preset || {source:cfg("source").value, filter:cfg("filter").value,
      ...(second ? {type:"ratio", numerator:first, denominator:second} : first)};
    return {label:cfg("label").value, column:cfg("column").value, grain:cfg("grain").value,
      unit:cfg("unit").value, precision:Number(cfg("precision").value), calculation, defaults:ruleValues(cfg("rules")),
      tolerance:{absolute:Number(cfg("absolute").value),relative:Number(cfg("relative").value)},
      materiality:Number(cfg("materiality").value)};
  }

  function summarize() {
    const parts = readParts().map(p => p.type === "sum" ? "汇总" + p.field + (p.adjust ? "（按口径调整）" : "") : "计数 " + p.key);
    if (preset?.numerator.event) parts[0] = "截至归属月末有正额退款的有效订单数";
    if (preset) parts[1] = "有效订单数";
    const rules = ruleValues(cfg("rules"));
    cfg("summary").textContent = "定义预览 · 按" + cfg("grain").value + "分组 · " + parts.join(" ÷ ") +
      " · " + cfg("filter").selectedOptions[0].text + " · " + Object.entries(rules).map(([key,val]) =>
        fields[key].label.split("（")[0] + " " + (fields[key].options?.[String(val)] ?? val ?? "待填")).join(" · ");
  }

  function drawParts(parts, rules, filter) {
    const source = cfg("source").value, session = source === "sessions";
    const available = metricFields[source];
    const type = cfg("type"), grain = cfg("grain");
    grain.options[1].disabled = source !== "items";
    if (source !== "items") grain.value = "月份";
    type.options[0].disabled = session;
    if (session && type.value === "sum") type.value = "distinct";
    const ratio = type.value === "ratio";
    cfg("filter").innerHTML = (session ? "" : option("states","筛选全部取数行",filter==="states")) +
      option("all","不筛选",filter==="all") +
      (ratio ? option("numerator",session ? "仅分子筛选成功会话" : "仅分子筛选状态",filter==="numerator") : "");
    cfg("parts").innerHTML = (ratio ? ["分子","分母"] : [""]).map((label,i) => {
      const part = parts[i] || {};
      const kind = session ? "distinct" : ratio ? part.type || (i ? "distinct" : "sum") : type.value;
      const column = part.key || part.field;
      const names = available[kind];
      const field = names.includes(column) ? column : names[0];
      return '<div class="rule-fields" data-part>' + (ratio ? '<label>'+label+'类型<select data-kind>' +
        (session ? "" : option("sum","求和",kind==="sum")) + option("distinct","去重计数",kind==="distinct") + '</select></label>' : "") +
        '<label>'+label+(kind==="sum"?"取数字段":"去重键")+'<select data-value>' +
        names.map(name=>option(name,name,name===field)).join("") + '</select></label>' +
        (field==="商品金额" ? '<label class="check"><input type="checkbox" data-adjust '+(part.adjust?"checked":"")+'>按 GMV 口径调整金额</label>' : "") + '</div>';
    }).join("");
    const keys = session ? ["deduplicate"] : ["time_field","deduplicate"];
    if (cfg("filter").value !== "all") keys.push(...(session ? ["success","all_sessions"] : ["states"]));
    if (readParts().some(p=>p.adjust)) keys.push("deduct_discount","include_shipping","refund_cutoff");
    if (grain.value==="品类") keys.push("category_source");
    cfg("rules").innerHTML = keys.map(key=>ruleField(key,rules[key] ?? "")).join("");
    if (cfg("filter").value==="numerator" && !session)
      cfg("rules").querySelector('[data-field="states"]').closest("label").querySelector("span").firstChild.textContent = "分子状态（用顿号分隔）";
    summarize();
  }

  function defaults(base = "gmv") {
    const source = $("#rule-list .rule[data-metric=" + base + "]");
    const values = source ? ruleValues(source) : {};
    return {time_field:"下单时间",states:[],deduplicate:true,category_source:"items",all_sessions:true,
      ...Object.fromEntries(Object.entries(values).filter(([,v])=>v!=null)),refund_cutoff:values.refund_cutoff || "none",
      deduct_discount:values.deduct_discount ?? false,include_shipping:values.include_shipping ?? false};
  }

  function fillConfig(item = {}) {
    const calc = item.calculation || {type:"sum", source:"orders", filter:"states"};
    for (const key of ["label","column","unit","grain","precision","materiality","type","source","absolute","relative"]) {
      const node = cfg(key);
      node.value = item[key] ?? calc[key] ?? item.tolerance?.[key] ?? (node.options ? node.options[0].value : node.defaultValue);
    }
    const rules = defaults(calc.numerator?.event ? "orders" : "gmv");
    if (!editing && !item.id && cfg("example").value === "aov" && rules.states?.length) item = {...item,defaults:rules};
    preset = calc.dedup_scope === "eligible" ? calc : null;
    if (preset?.numerator.event && !editing && !item.id && rules.states.length)
      item = {...item, defaults:{time_field:rules.time_field,states:rules.states,deduplicate:true}};
    cfg("tip").textContent = preset?.numerator.event ?
      "按订单归属月统计。分子只计月末前（含当日）存在正额退款的有效订单，每单计一次。分母为当月有效订单数。需映射退款记录。" :
      preset ? "有效订单的成交金额 ÷ 有效订单数。开启去重时，先筛选月份和状态，再按月份、订单号及参与计算的金额列去重。" :
      "仅在本机计算。请核对归月、状态、单位和金额调整。比率以小数存储，审批前会校验当前工作簿。";
    drawParts(calc.numerator ? [calc.numerator,calc.denominator] : [calc], {...rules,...item.defaults}, calc.filter);
    lockPreset();
  }

  function lockPreset() {
    for (const node of setup.querySelectorAll("#cfg-source,#cfg-type,#cfg-grain,#cfg-filter,#cfg-parts select,#cfg-parts input"))
      node.disabled = !!preset;
    const dedup = cfg("rules").querySelector('[data-field="deduplicate"]');
    if (dedup) dedup.disabled = !!preset?.numerator.event;
  }

  function selectDefinition(item) {
    resetReview();
    const mode = cfg("example").value;
    special = mode === "repurchase_rate";
    configured = !special && mode !== "sql";
    setup.hidden = setup.disabled = !configured;
    $("#metric-special").hidden = !special;
    $("#metric-model-fields").hidden = configured || special;
    for (const el of $("#metric-model-fields").querySelectorAll("input,select,textarea"))
      el.disabled = configured || special;
    generate.textContent = configured ? "校验并提交草稿" : special ? "生成待审核 SQL" : "发送并起草 SQL";
    if (configured) fillConfig(item || metricExamples[mode] || {});
    if (special) {
      const rule = item?.source_rule || defaults("orders");
      $("#repurchase-rules").innerHTML = ["time_field","states"].map(key=>ruleField(key,rule[key])).join("");
    }
  }
  cfg("example").onchange = () => selectDefinition();
  setup.onchange = event => {
    if (event.target.matches("#cfg-source,#cfg-grain,#cfg-type,#cfg-filter,[data-kind],[data-value],[data-adjust]")) {
      drawParts(readParts(), {...defaults(), ...ruleValues(cfg("rules"))}, cfg("filter").value);
    }
    summarize();
    resetReview();
  };
  setup.oninput = summarize;


  function openEditor(item, resume = false, configMode = !!item?.calculation) {
    catalog.close();
    resetReview();
    form.reset();
    editing = item?.key && item.version ? {key:item.key, version:item.version} : null;
    $("#metric-title").textContent = resume ? "审核指标草稿" : editing ? "修订指标" : "新增指标";
    const calc = item?.calculation;
    cfg("example").value = item?.special || (calc?.dedup_scope === "eligible" ?
      (calc.numerator.event ? "refund_rate" : "aov") : configMode ? "" : "sql");
    cfg("example").disabled = !!editing || resume;
    selectDefinition(item);
    for (const key of ["label", "description", "grain", "column", "owner", "frequency"]) {
      if (item?.[key]) form.elements.namedItem(key).value = item[key];
    }
    dialog.showModal();
    if (resume) showDraft(item);
  }
  function showDraft(result) {
    draft = result;
    $("#metric-review-title").textContent = configured ? "审核指标定义" : "审核 SQL 全文";
    $("#metric-sql-note").hidden = configured;
    $("#metric-sql").textContent = configured ? draft.description : draft.sql;
    for (const [key, text] of Object.entries(draft.checks)) {
      const label = document.createElement("label"), box = document.createElement("input");
      label.className = "check";
      box.type = "checkbox";
      box.name = key;
      label.append(box, text);
      checks.append(label);
    }
    preview.disabled = !imported;
    sample.textContent = imported ? "仅在本机试算，不生成稽核记录。" : "请先导入工作簿，再从指标字典继续审核并试算。";
    if (result.preview) sample.innerHTML = "已核验 " + result.preview.count + " 组 · 最多展示前 10 组" +
      table(["分组","试算值"],result.preview.sample.map(row=>cells(row)));
    message.textContent = result.operation + " · 草稿自生成起保留 30 分钟，尚未写入配置。";
    review.hidden = false;
    review.scrollIntoView({block:"nearest"});
  }
  preview.onclick = async () => {
    if (!draft || !imported) return;
    const id = draft.id;
    preview.disabled = true;
    sample.textContent = "正在本机试算…";
    try {
      const result = await api("/api/metrics/preview", {id, path:imported.path, preview_digest:imported.preview_digest, mapping:currentMapping(),
        version:imported.version, document:imported.document, months: selectedMonths()});
      if (id !== draft?.id) return;
      sample.innerHTML = "试算 " + result.count + " 组 · 最多展示前 10 组，未与报表核对" +
        table(["分组","试算值"], result.sample.map(row=>cells(row)));
    } catch (error) { if (id === draft?.id) sample.textContent = error.message; }
    finally { if (id === draft?.id) preview.disabled = false; }
  };
  function description(item) {
    const rule = item.review ? Object.values(item.review).join(" · ") : item.formula;
    const missing = item.special === "repurchase_rate" && imported && !imported.layout["03"]?.fields.user_id;
    const rows = [["定义",item.description],["计算口径",rule],["粒度",item.grain],["单位",item.unit],
      ["精度",item.precision == null ? "" : "原值小数 "+item.precision+" 位"],["数据来源",item.sources?.join("；")],
      ["负责人",item.owner || "未指定"],["更新频率",item.frequency || "随导入重算"],
      ["版本",item.revision ? "v"+item.revision : "待审核"]];
    return (missing ? '<p class="issue">缺字段不可算 · 当前订单主表未映射用户 ID。</p>' : "") +
      '<dl class="metric-dictionary">'+rows.map(([k,v])=>"<dt>"+k+"</dt><dd>"+esc(v || "未提供")+"</dd>").join("")+"</dl>"+
      (item.sql ? "<pre>" + esc(item.sql) + "</pre>" : item.builtin ? "<small>内置指标只读。实际 SQL 随确认计算规则生成，可在稽核报告中查看。</small>" : "");
  }
  function renderCatalog() {
    const filter = $("#catalog-filter").value, search = $("#catalog-search").value.trim().toLowerCase();
    const action = (type, text, revision="") => '<button type="button" data-action="' + type +
      '" data-revision="' + esc(revision) + '">' + text + '</button>';
    // Keep concurrent revisions accessible under a single metric name.
    const groups = new Map();
    entries.forEach((item,i) => {
      if ((filter && item.status !== filter) || ![item.label,item.column].join(" ").toLowerCase().includes(search)) return;
      const name = (item.label || item.key).trim().toLowerCase();
      if (!groups.has(name)) groups.set(name, []);
      groups.get(name).push(i);
    });
    list.innerHTML = [...groups.values()].map(([i,...drafts]) => {
      const item = entries[i];
      const pending = item.status === "draft", disabled = item.status === "disabled";
      const history = [...(item.history || [])].reverse();
      const controls = item.builtin ? "" : pending ?
        (item.id ? action("resume","继续审核") + action("discard","丢弃草稿") : action("redraft","重新起草")) :
        action("edit","修订计算规则") + action("toggle",disabled ? "重新启用" : "停用");
      return '<details data-entry="' + i + '"><summary><strong>' + esc(item.label || item.key) + '</strong><small>' +
        esc([item.builtin ? "内置" : item.sql ? "特殊指标（SQL 定义）" : "配置指标",item.grain,item.column,pending ? "" : "v"+item.revision]
          .filter(Boolean).join(" · ")) + '</small><span class="badge ' + (pending ? "notice" : disabled ? "warn" : "ok") + '">' +
        (pending ? "待审核" : disabled ? "已停用" : "已启用") + "</span></summary>" + description(item) +
        '<div class="catalog-actions">' + controls + '</div>' +
        drafts.map(index => '<div class="catalog-actions" data-entry="' + index + '">待审核 · ' +
          esc(entries[index].operation) + action("resume","继续审核") + action("discard","丢弃草稿") + '</div>').join("") +
        history.map(prior => '<details><summary>v' + esc(prior.revision || 1) + " · " + esc(prior.label) + " · " +
          esc(prior.operation || "初始版本") + " · " + esc(prior.column) + " · " + esc(prior.updated ? localTime(prior.updated) : "") +
          "</summary>" + description(prior) + action("restore","恢复此计算规则并审核",prior.revision || 1) + "</details>").join("") +
        "</details>";
    }).join("") || "<p>没有符合条件的指标。</p>";
  }
  async function loadCatalog(note="") {
    list.replaceChildren();
    status.textContent = "正在读取本地指标…";
    try {
      const data = await api("/api/metrics");
      entries = [...data.metrics, ...data.drafts];
      renderCatalog();
      status.textContent = note || "共 " + data.metrics.length + " 项 · " + data.drafts.length + " 份草稿 · 展开查看计算规则与版本，草稿仅在本次服务中保留 30 分钟。";
    } catch (error) { status.textContent = error.message; }
  }
  $("#manage-metrics").onclick = () => { catalog.showModal(); loadCatalog(); };
  $("#catalog-filter").onchange = $("#catalog-search").oninput = renderCatalog;
  $("#catalog-close").onclick = () => catalog.close();
  $("#catalog-add").onclick = () => openEditor(null,false,true);
  list.onclick = async event => {
    const button = event.target.closest("button[data-action]");
    if (!button) return;
    const item = entries[button.closest("[data-entry]").dataset.entry];
    const action = button.dataset.action;
    if (action === "edit" || action === "resume") return openEditor(item, action === "resume");
    if (action === "redraft") return openEditor({...item,key:null});
    const identity = {key:item.key, version:item.version};
    button.disabled = true;
    try {
      if (action === "restore") {
        const saved = await api("/api/metrics/restore", {...identity,revision:Number(button.dataset.revision)});
        if (catalog.open) openEditor(saved,true);
      } else if (action === "discard" && confirm("丢弃这份未批准的草稿？")) {
        await api("/api/metrics/discard",{id:item.id});
        await loadCatalog("已丢弃草稿。");
      } else if (action === "toggle" && confirm(button.textContent + "「" + item.label + "」？历史报告会保留。")) {
        await api("/api/metrics/change",{...identity,status:item.status === "disabled" ? "approved" : "disabled"});
        await loadCatalog("已保存并备份。请重新导入工作簿，载入最新指标。");
      }
    } catch (error) { status.textContent = error.message; }
    finally { button.disabled = false; }
  };
  $("#metric-close").onclick = () => dialog.close();
  dialog.oncancel = event => { if (saving) event.preventDefault(); };
  dialog.onclose = resetReview;
  form.oninput = resetReview;
  form.onsubmit = async event => {
    event.preventDefault();
    resetReview();
    const request = version;
    generate.disabled = true;
    message.textContent = configured ? "正在校验字段和各组取数…" : "正在起草并检查 SQL…";
    try {
      const result = await api("/api/metrics/draft", {...Object.fromEntries(new FormData(form)), ...editing,
        ...(configured ? {definition:definition(),input:inputContext()} :
          special ? {special:"repurchase_rate",source_rule:{deduplicate:true,...ruleValues($("#repurchase-rules"))}} :
          cloudConfig ? {cloud: cloudConfig} : {})});
      if (request !== version) return;
      showDraft(result);
    } catch (error) {
      if (request === version) message.textContent = error.message;
    } finally {
      if (request === version) generate.disabled = false;
    }
  };
  checks.onchange = () => {
    approve.disabled = !draft || !!checks.querySelector("input:not(:checked)");
  };
  approve.onclick = async () => {
    if (!draft || saving || approve.disabled) return;
    saving = true;
    const confirmed = Object.fromEntries([...checks.querySelectorAll("input")].map(box => [box.name, box.checked]));
    for (const el of dialog.querySelectorAll("input,button,textarea,select")) el.disabled = true;
    message.textContent = "正在复核并备份配置…";
    try {
      const context = configured || (imported?.version && selectedMonths().length) ? inputContext() : null;
      const column = draft.column, targetRole = draft.grain === "月份" ? "07" : "08";
      const previousColumn = editing && entries.find(entry=>entry.key===editing.key && !entry.id)?.column;
      const result = await api("/api/metrics/approve", {id: draft.id, confirmed, ...(configured ? {input:context} : {})});
      form.reset();
      resetReview();
      editing = null;
      selectDefinition();
      $("#metric-title").textContent = "新增指标";
      message.textContent = "已批准 v" + result.revision + (result.status === "disabled" ? "，仍为停用状态" : "") +
        "。备份位于 " + result.backup + "。请重新导入工作簿。";
      if (context) {
        try {
          const mapping = {...context.mapping};
          // Preserve manual mappings and add the new column only for a unique header match.
          for (const role of ["07","08"]) {
            const item = mapping[role];
            if (!item) { delete mapping[role]; continue; }
            const headers = imported.catalog.find(sheet=>sheet.name===item.sheet)?.headers[item.header-1] || [];
            const columns = {...item.fields};
            if (previousColumn && previousColumn !== column) delete columns[previousColumn];
            const found = headers.flatMap((name,index)=>String(name).trim()===column ? [index+1] : []);
            if (found.length===1 && !Object.values(columns).includes(found[0]) && targetRole===role)
              columns[column] = found[0];
            mapping[role] = {...item,fields:columns};
          }
          const data = await api("/api/import", {path:context.path,document:context.document,
            preview_digest:context.preview_digest,mapping});
          showInput({...data,batch:imported.batch}, false, await previousConfirmations(data).catch(()=>({})));
          message.textContent = "已批准 v" + result.revision + (result.status==="disabled" ? "，仍为停用状态。" :
            "，已更新指标列表。请重新核对报表映射、期间和勾选项。");
        } catch (error) {
          message.textContent = "已批准，重新读入失败。请手动导入。" + error.message;
        }
      }
    } catch (error) {
      message.textContent = error.message;
    } finally {
      saving = false;
      for (const el of dialog.querySelectorAll("input,button,textarea,select")) el.disabled = false;
      setup.disabled = !configured;
      for (const control of $("#metric-model-fields").querySelectorAll("input,select,textarea"))
        control.disabled = configured || special;
      cfg("example").disabled = !!editing || !!draft?.id;
      if (configured) lockPreset();
      checks.onchange();
    }
  };
}

// Workspace navigation and local presentation preferences.
const symbols = {
  grid: "M3 3h7v7H3zM14 3h7v7h-7zM3 14h7v7H3zM14 14h7v7h-7z",
  file: "M5 3h9l5 5v13H5zM14 3v6h5M9 13h6m-6 4h6",
  tune: "M3 6h5m4 0h9M3 18h10m4 0h4M8 4h4v4H8zM13 16h4v4h-4z",
  clock: "M3 11a9 9 0 1 1 2 7M3 5v6h6m3-4v6l4 2",
  chart: "M3 3v18h18M7 16l4-5 3 2 6-8",
  rows: "M3 4h18v16H3zM3 9h18M3 14h18M9 9v11",
  target: "M20 12a8 8 0 1 1-8-8m4 8a4 4 0 1 1-4-4m0 4 9-9m-4 0v4h4",
  chat: "M4 4h16v13H9l-5 4zM8 9h8m-8 4h5",
  plus: "M12 5v14M5 12h14", cloud: "M6 18a5 5 0 1 1 1-10 6 6 0 0 1 11 2 4 4 0 1 1 0 8z",
  device: "M3 4h18v13H3zM12 17v4m-5 0h10",
  moon: "M20 14A9 9 0 0 1 10 3a9 9 0 1 0 10 11Z",
};
for (const icon of document.querySelectorAll(".icon")) {
  icon.innerHTML = `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="${symbols[icon.classList[1].split("-")[0]]}"/></svg>`;
}
function theme(mode) {
  document.documentElement.dataset.theme = mode;
  $("#theme span").textContent = mode === "dark" ? "浅色" : "深色";
}
try { theme(localStorage.getItem("audit-theme") || "light"); } catch { theme("light"); }
$("#theme").onclick = () => {
  theme(document.documentElement.dataset.theme === "dark" ? "light" : "dark");
  try { localStorage.setItem("audit-theme", document.documentElement.dataset.theme); } catch {}
};
function highlight(hash) {
  for (const link of document.querySelectorAll("nav a")) {
    if (link.hash === hash) link.setAttribute("aria-current", "location");
    else link.removeAttribute("aria-current");
  }
}
const guide = $("#guide-dialog");
function openGuide() {
  $("#guide-dashboard").hidden = !report;
  guide.showModal();
  guide.querySelector(".guide-body").scrollTop = 0;
}
$("#guide-open").onclick = openGuide;
$("#guide-demo").onclick = () => {
  guide.close();
  $("#try-demo").click();
};
$("#guide-dashboard").onclick = () => {
  guide.close();
  $('nav a[href="#metric-dashboard"]').click();
};
for (const link of document.querySelectorAll('nav a[href^="#"]')) link.onclick = event => {
  event.preventDefault();
  const dashboard = link.hash === "#metric-dashboard";
  if (dashboard && !report) return openGuide();
  workspaceState(dashboard || link.hash === "#results");
  const target = $(link.hash);
  if (dashboard) {
    target.open = true;
    highlight(link.hash);
  }
  target.scrollIntoView({block:"start"});
};
function workspaceState(showing) {
  $("#results").hidden = !showing;
  $("#input-section").hidden = $("#rules-section").hidden = showing || !imported;
  $("#whole-book").hidden = showing || !imported || Boolean(imported.preview_digest);
  $('nav a[href="#input-section"]').hidden = !imported;
  $('nav a[href="#results"]').hidden = !report;
  $("#screen-name").textContent = showing ? "当前报告" : "本次配置";
  highlight(showing ? "#results" : "#input-section");
}

// Only the active page is mounted. Exports and print rebuild complete tables.
const PAGE = 40;
function pager(page, count) {
  if (count <= PAGE) return "";
  const pages = Math.ceil(count/PAGE);
  return `<div class="pager"><button type="button" data-page="${page-1}" ${page ? "" : "disabled"}>上一页</button>
    <span>第 ${page+1} / ${pages} 页 · 共 ${count} 行</span>
    <button type="button" data-page="${page+1}" ${page+1 < pages ? "" : "disabled"}>下一页</button></div>`;
}
const paged = new WeakMap();
function prepareTable(table) {
  if (!table.tBodies[0] || table.matches(".ready") || table.closest(".compare-matrix")) return;
  table.classList.add("ready");
  const headers = [...table.tHead.rows[0].cells].map(cell => cell.textContent);
  const body = table.tBodies[0];
  const all = [...body.rows];
  for (const row of all) {
    if (row.cells.length !== headers.length) continue;
    row.classList.add("record");
    [...row.cells].forEach((cell,i) => {
      cell.dataset.caption = headers[i].replace(/[↓↑]/g,"").trim();
      if (/^(标准值|当前)(按规则算出的值|报表上的值|差值)$|^(非空行（含表头）|数据行数|空值|可读取的公式|报表|按规则算出的值)$|按绝对值降序/.test(headers[i])) {
        cell.classList.add("number");
        table.tHead.rows[0].cells[i].classList.add("number");
      }
      if (headers[i] === "状态" && !cell.children.length) cell.innerHTML = badge(cell.textContent);
      if (headers[i] === "业务 SQL" && ["未提供","未完成","有差异","结果一致"].includes(cell.textContent) && !cell.children.length) {
        const [state, ...suffix] = cell.textContent.split(" · ");
        cell.innerHTML = badge(state) + (suffix.length ? " · " + esc(suffix.join(" · ")) : "");
      }
    });
  }
  if (headers.length >= 7) table.classList.add("wide-table");
  if (!table.isConnected || all.length <= PAGE || (table.closest("#audit-rows") && !table.closest(".group-proof"))) return;
  const controls = document.createElement("div");
  table.after(controls);
  const info = {all, page:0, draw(page) {
    info.page = page;
    body.replaceChildren(...all.slice(page*PAGE, (page+1)*PAGE));
    controls.innerHTML = pager(page,all.length);
  }};
  paged.set(table, info);
  controls.onclick = e => {
    const target = e.target.closest("[data-page]");
    if (!target) return;
    e.stopPropagation();
    info.draw(+target.dataset.page);
    table.scrollIntoView({block:"nearest"});
  };
  info.draw(0);
}
function layoutTables(root) {
  if (root.matches?.("table")) prepareTable(root);
  root.querySelectorAll?.("table").forEach(prepareTable);
}
new MutationObserver(list => {
  for (const change of list) for (const node of change.addedNodes) if (node.nodeType === 1) layoutTables(node);
}).observe(document.querySelector("main"), {childList:true,subtree:true});
let afterPrint = [];
window.addEventListener("beforeprint", () => {
  const body = $("#audit-rows");
  if (body && !$("#results").hidden) {
    body.printRows();
    layoutTables(body);
    afterPrint.push(body.restoreRows);
  }
  for (const table of document.querySelectorAll("table")) {
    const info = paged.get(table);
    if (info) {
      table.tBodies[0].replaceChildren(...info.all);
      afterPrint.push(() => info.draw(info.page));
    }
  }
  for (const el of document.querySelectorAll("#results details:not([open])")) {
    el.open = true;
    afterPrint.push(() => { el.open = false; });
  }
});
window.addEventListener("afterprint", () => {
  afterPrint.forEach(fn=>fn());
  afterPrint = [];
});
