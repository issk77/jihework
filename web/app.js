"use strict";

const $ = (selector) => document.querySelector(selector);
let labels, fields, definitions, activeLabels, activeDefinitions;
const modes = {
  excel: "Excel 业务方报表", simulation_base: "内置模拟报表 · 基线",
  simulation_changed: "内置模拟报表 · 变更版", custom_base: "自选 Excel 基线",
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
  const global = $("#global-model");
  global.disabled = false;
  global.querySelector("span").textContent = config ? "当前模型 · " + config.model : "设置全局模型";
  global.title = $("#cloud-settings").title = cloudLabel();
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

$("#global-model").onclick = $("#cloud-settings").onclick = $("#whole-settings").onclick = openCloud;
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
  highlight("#whole-book");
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
    "请核对「" + labels[metric] + "」的原始数据。以下为「" + modes[report.mode] + "」的稽核结果，差额为报表值减重算值。",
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
      ...(explorationRun ? {explore_run: explorationRun, mapping: currentMapping()} : {})});
    if (version !== previewVersion) return;
    previewTicket = result.ticket;
    $("#whole-manifest").innerHTML = "<strong>" + esc(result.file) + " → " + esc(result.model) + " · " +
      esc(result.endpoint) + "</strong><p>" + result.sheets.length + " 张表 · 约 " + Math.ceil(result.bytes / 1024) +
      " KiB 数据 · " + result.batches + " 批 · 预计 " + result.calls + " 次 API 请求（含汇总）。每步校验失败最多重试一次，最多 " + result.max_calls + " 次，重试可能计费。预览 10 分钟内有效。</p>" +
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
  const controls = ["#whole-preview", "#whole-question", "#add", "#whole-settings", "#cloud-settings", "#global-model", "#resume-open",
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
  if (!rows.length) return '<p class="issue">缺少口径原文。</p>';
  return '<details><summary>查看口径原文</summary>' + rows.map(([title, item]) =>
    '<div class="proof"><strong>' + esc(title) + "</strong><p>" + esc(item.text) + "</p><small>" +
    esc(item.cell) + "</small></div>").join("") + "</details>";
}

function promptDetails(prompt) {
  if (!prompt) return "";
  return '<details class="codex-prompt"><summary>兜底方式 · 生成基线的 Codex 提示词</summary><p>仅在基线必须来自工作台无法访问的外部系统时使用。</p><pre>' + esc(prompt) +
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
    (q.repeat ? '<p class="issue">与上次导入的文件指纹相同，请核对是否重复导入。</p>' : "") +
    (q.digest ? "<p>文件 SHA-256 · " + esc(q.digest.slice(0,16)) + "…" + esc(q.comparison || "") + "</p>" : "") +
    (statuses.length ? "<p>订单状态　" + counts(q.statuses) + "</p>" : "") +
    (q.paid ? '<p class="paid-counts"><strong>已支付明细（已支付 / paid）</strong>　' + counts(q.paid) + "</p>" : "") +
    '<p class="mapping-note">以下统计含所有状态和隔离前的行，仅供排查。未来日期按 ' + esc(q.as_of) + " 判断。</p>" +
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
  return '<details id="item-controls"><summary>非商品代码与纳入口径 · ' + Object.keys(q.codes).length +
    ' 个非纯数字编码</summary><p>非纯数字编码可能是正常商品。以下分类待核实，默认全部纳入。仅对本次运行生效，重新导入后需重新选择。</p>' +
    ["gmv","units"].map(key => '<div class="month-list"><strong>' + (key === "gmv" ? "GMV" : "销量") +
      ' 排除</strong>' + options.map(name => '<label class="check"><input type="checkbox" data-exclude="' + key +
      '" value="' + name + '">' + name + "</label>").join("") + "</div>").join("") +
    '<p>GMV 从订单商品金额扣除排除行的行金额。请先确认这些金额已经包含在商品金额内，且币种和单位相同。订单表运费仍按原口径处理。</p>' +
    '<label>自定义分类（每行填编码、空格和类别，最多 100 行）<textarea id="code-classes" rows="2" placeholder="POST 运费&#10;M 调整&#10;DOT 商品"></textarea></label>' +
    '<label>查找编码<input type="search" id="code-search"></label><div id="code-list"></div></details>';
}

function bindCodes(q) {
  const search = $("#code-search");
  if (!search) return;
  const codes = Object.entries(q.codes).sort((a,b) => Number(a[1][0] === "商品") - Number(b[1][0] === "商品") || b[1][1]-a[1][1]);
  let page = 0;
  function draw() {
    const term = search.value.toUpperCase();
    const list = term ? codes.filter(([code]) => code.toUpperCase().includes(term)) : codes;
    const start = page*25;
    $("#code-list").innerHTML = table(["编码", "建议分类", "总行数", "已支付", "首行位置"], list.slice(start,start+25)
      .map(([k,[kind,n,paid,row]]) => cells([k,kind,n,q.paid ? paid : null,q.codeSheet + " · 第 " + row + " 行"]))) +
      '<button type="button" id="codes-prev"' + (page ? "" : " disabled") + ">上一页</button> " +
      (page+1) + " / " + Math.max(1,Math.ceil(list.length/25)) + ' <button type="button" id="codes-next"' +
      (start+25 < list.length ? "" : " disabled") + ">下一页</button>";
    $("#codes-prev").onclick = () => { page--; draw(); };
    $("#codes-next").onclick = () => { page++; draw(); };
  }
  search.oninput = () => { page = 0; draw(); };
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

function showInput(data, useModel) {
  if (!data || !Array.isArray(data.sheets) || !Array.isArray(data.months) ||
      !data.rules || typeof data.path !== "string" || (!data.mapping_changed?.length && typeof data.version !== "string")) {
    throw new Error("看板服务没有返回可用的导入结果。请用「启动看板」重新打开后再试。");
  }
  if (data.metrics) setMetricList(data.metrics);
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
  $("#whole-book").hidden = Boolean(data.preview_digest);
  $("#mode").options[0].textContent = data.preview_digest ? "业务方报表（已映射文件）" : "Excel 业务方报表";
  explorationRun = null;
  $("#explore-source").hidden = true;
  $("#whole-book").open = !canReconcile;
  $("#whole-result").hidden = true;
  $("#whole-answer").textContent = $("#whole-source").textContent = "";
  $("#whole-question").value = $("#whole-question").defaultValue;
  lastPath = data.uploaded ? "" : data.path;
  $("#empty").hidden = true;
  workspaceState(false);
  $("#input-section").hidden = false;
  $("#rules-section").hidden = false;
  $("#results").hidden = true;
  $("#input-section").innerHTML =
    '<div class="section-title"><div><h2 class="file-name">' + esc(data.name) +
    "</h2><p>" + (supportsProfile ? data.sheet_names.length + " 张工作表 · " : "") + data.sheets.length +
    (supportsMapping ? " 张已映射 · " : " 张输入表 · ") +
    (data.months.length ? esc(data.months.at(0)) + " 至 " + esc(data.months.at(-1)) : "尚未识别期间") +
    '</p></div><button id="whole-jump" type="button">AI 数据探索</button></div><details><summary>查看已读入的表</summary>' +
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
  if (supportsProfile) bindProfile(data);
  bindCodes(data.quality);
  if ($("#item-controls")) $("#item-controls").oninput = event => {
    if (event.target.id !== "code-search") $("#baseline-summary").textContent = "";
  };
  $("#baseline-type").value = "history";
  $("#strict-evidence").checked = false;
  $("#timing").querySelectorAll("input").forEach(i => { i.value = ""; });
  const period = data.period;
  $("#period-panel").innerHTML = "<strong>本次稽核期间 · " + esc(period.source) + "</strong>" +
    [["明细", period.detail], ["报表", period.report], ["仅明细有", period.detail_only], ["仅报表有", period.report_only]]
      .map(([title, list]) => "<p>" + title + "　" + esc(list.join("、") || "无") + "</p>").join("") +
    '<div class="month-list">' + period.suggested.map(month =>
      '<label class="check"><input type="checkbox" data-month value="' + esc(month) + '" checked>' + esc(month) + "</label>").join("") +
    '</div><label class="check"><input type="checkbox" id="period-ok">已确认所选月份，范围外的明细月份不参与重算</label>';
  $("#period-panel").onchange = event => { if (event.target.matches("[data-month]")) $("#period-ok").checked = false; };
  $("#baseline-path").value = "";
  syncBaseline();
  $("#rules-note").textContent = data.draft_warning || (data.saved?.length
    ? "已载入同一版文档确认过的口径。修改字段后可重新确认。"
    : "核对候选规则后，勾选本次运行的指标。字段旁可查看原文依据，未明确的内容请手动确认。");
  $("#rule-list").innerHTML = Object.entries(activeLabels).map(([metric, label]) =>
    '<article class="rule" data-metric="' + metric + '"><label class="check"><input type="checkbox" class="approved"' +
    (readiness[metric]?.source ? " disabled" : data.saved?.includes(metric) ? " checked" : "") +
    ">确认 " + esc(label) + (data.metric_units[metric].unit ? "（" + esc(data.metric_units[metric].unit) + "）" : "") + "</label>" +
    (metric === "gmv" && data.metric_units[metric].unit_source === "指标配置" ?
      '<label>本次金额单位<select id="gmv-unit">' + option("", "沿用配置 · " + data.metric_units[metric].unit) +
      ["元","GBP","USD","EUR","HKD","JPY"].map(u => option(u,u)).join("") + "</select></label>" : "") +
    (data.metric_units[metric].unit_conflict ? '<p class="issue">单位存在冲突，请核实。工作台不做换算。</p>' : "") +
    (readiness[metric]?.source || readiness[metric]?.report
      ? '<p class="mapping-note">' + esc(readiness[metric].source || readiness[metric].report) + "</p>" : "") +
    '<div class="rule-fields">' + activeDefinitions[metric].rule_fields.map((key) =>
      ruleField(key, data.rules[metric]?.[key], data.extracted?.[metric]?.[key],
        data.saved?.includes(metric) ? "历史确认值" : useModel && !data.draft_warning ? "模型建议值" : "默认值")).join("") +
    "</div>" + activeDefinitions[metric].rule_fields.filter(k =>
      data.key_fields.includes(k)).map(k =>
        '<label class="check field-check"><input type="checkbox" data-confirm="' + esc(k) + '">无明确文档依据，确认「' +
        esc(fields[k].label) + '」的本次取值</label>').join("") + detail("查看已审核的本地基准 SQL", activeDefinitions[metric].approved_sql) + documentProof(data.evidence?.[metric]) + "</article>").join("");
  $("#rule-list").querySelectorAll("[data-field]").forEach((control) => {
    const row = control.closest(".rule");
    const box = row.querySelector('[data-confirm="' + control.dataset.field + '"]');
    function updateEvidence() {
      if (!box) return;
      const evidence = data.extracted[row.dataset.metric][control.dataset.field];
      const value = fields[control.dataset.field].type === "list" ?
        control.value.split(/[、,，]/).map(v=>v.trim()).filter(Boolean) : control.value.trim() || null;
      box.disabled = evidence.state === "已识别" && JSON.stringify(value) === JSON.stringify(evidence.value);
      box.closest("label").hidden = box.disabled || $("#strict-evidence").checked;
    }
    updateEvidence();
    control.addEventListener("input", () => {
      updateEvidence();
      control.dataset.edited = "1";
      control.closest(".rule").querySelector(".approved").checked = false;
      const check = control.closest(".rule").querySelector('[data-confirm="' + control.dataset.field + '"]');
      if (check) check.checked = false;
      const hint = control.closest("label").querySelector("[data-unparsed]");
      if (hint) hint.textContent = hint.textContent.split("，")[0] + (control.value ? "，已手动修改" : "，待确认");
    });
  });
  $("#state-map").oninput = () => {
    for (const field of $("#rule-list").querySelectorAll('[data-field="states"]')) {
      const row = field.closest(".rule");
      row.querySelector(".approved").checked = false;
      const check = row.querySelector('[data-confirm="states"]');
      if (check) check.checked = false;
    }
  };
  if ($("#gmv-unit")) $("#gmv-unit").onchange = () => {
    $("#gmv-unit").closest(".rule").querySelector(".approved").checked = false;
  };
  $("#period-panel").insertAdjacentHTML("beforeend", '<div id="metric-periods"></div>');
  function showPeriods() {
    const chosen = rulesFromForm(), months = new Set();
    const entries = Object.entries(chosen).map(([metric,rule]) => {
      const field = rule.time_field || (metric === "conversion" ? "会话时间" : "");
      const dates = data.quality.dates[field]?.values || [];
      const report = metric === "units" ? [] : period.report;
      if (field) [...dates,...report].forEach(m=>months.add(m));
      else period.suggested.forEach(m=>months.add(m));
      if (!field) return "";
      const missing = dates.filter(m=>!report.includes(m));
      const extra = report.filter(m=>!dates.includes(m));
      return "<p>" + esc(activeLabels[metric] + " · " + field + "　" + (dates.join("、") || "无") +
        (metric === "units" ? " · 品类报表没有月份列" : " · 仅明细 " + (missing.join("、") || "无") + " · 仅报表 " + (extra.join("、") || "无"))) + "</p>";
    });
    $("#metric-periods").innerHTML = entries.join("");
    $("#period-panel").querySelectorAll("[data-month]").forEach(el=>{ el.checked = !months.size || months.has(el.value); });
    $("#period-ok").checked = false;
  }
  $("#rule-list").onchange = e => {
    if (e.target.matches(".approved,[data-field=time_field]")) showPeriods();
  };
  showPeriods();
  $("#sql-schema").textContent = Object.entries({...data.schema, audit_periods: {month: "TEXT"}})
    .map(([key, cols]) => key + " (" + Object.keys(cols).join(", ") + ")").join("\n");
  $("#business-inputs").innerHTML = Object.entries(activeLabels).map(([key, name]) =>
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
  return '<p class="recognition">' + esc(parts.join(" · ")) + "</p>";
}

function mappingForm(data) {
  const attention = Object.keys(data.format_risks || {}).length || data.mapping_changed?.length || Object.values(data.recognition).some(r => r.status === "歧义" || r.conflicts.length);
  return (data.plan_status ? '<p class="issue">' + esc(data.plan_status) + "</p>" : "") + '<details id="sheet-mapping"' + (data.sheets.length && !attention ? "" : " open") +
    '><summary>工作表与列映射</summary><p>可选择任意表名。选择表头行后，展开列映射可指定实际列。</p>' +
    '<div class="mapping-list">' + data.roles.map((role) => {
      const selection = data.layout[role.id];
      return '<section class="mapping-role" data-role="' + role.id + '"><div class="mapping-top">' +
        '<label>' + esc(role.label) + '<select class="map-sheet">' + option("", "未选择") +
        data.catalog.map((sheet) => option(sheet.name, sheet.name, sheet.name === selection?.sheet)).join("") +
        '</select></label><label>表头行<input class="map-header" type="number" min="1" max="1048576" step="1"></label></div>' +
        recognition(data, role) +
        Object.values(data.format_risks?.[role.id] || {}).map(r => '<p class="issue">' +
          esc(r.cell + " · " + r.field + " 原值 " + r.raw + " 有歧义，请指定" + (r.option === "decimal" ? "小数点" : "日期顺序") + "后应用映射。") + "</p>").join("") +
        (role.id === "09" ? "" : '<div class="rule-fields"><label>文本数字<select class="map-decimal">' +
          option("", "按默认配置") + option("dot","小数点为 .（1,234.56）",selection?.decimal==="dot") +
          option("comma","小数点为 ,（1.234,56）",selection?.decimal==="comma") +
          '</select></label><label>斜杠日期<select class="map-date">' + option("","按默认配置") +
          option("dmy","日/月/年",selection?.date_order==="dmy") + option("mdy","月/日/年",selection?.date_order==="mdy") +
          "</select></label></div>") + '<details class="map-fields"><summary>列映射</summary><div class="rule-fields"></div></details></section>';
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
      const decimal = section.querySelector(".map-decimal")?.value;
      const date_order = section.querySelector(".map-date")?.value;
      mapping[section.dataset.role] = sheet ? {sheet, header, fields, ...(decimal ? {decimal}:{}), ...(date_order ? {date_order}:{})} : null;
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
  return Object.entries(labels).flatMap(([metric]) => (result.metrics[metric]?.rows || [])
    .map((row) => ({...row, metric, severity: row.severity ??
      (row.status === "通过" ? "正常" : row.status === "数值偏差" ? "重要" : "阻断")})))
    .sort((a, b) => magnitude(b) - magnitude(a));
}

function drilldownRow(row, index) {
  if (!row.drilldown) return "";
  return '<tr class="drill-row"><td colspan="9"><details class="drilldown" data-drill="' + index +
    '"><summary>' + esc(row.drilldown.measure) + ' · ' + row.drilldown.items.length + ' 条明细</summary></details></td></tr>';
}

function drilldownContents(row) {
  const detail = row.drilldown;
  if (!detail) return "";
  const label = row.metric === "conversion" ? "会话 ID" : "订单 ID";
  const entries = detail.items.map((item) => cells([item.id,
    item.value.toLocaleString("zh-CN", {maximumFractionDigits: row.metric === "conversion" ? 10 : 6})]));
  return "<p>" + esc(detail.note) + "</p>" +
    (entries.length ? table([label, detail.measure + "（按绝对值降序）"], entries) : "");
}

function previousJudgment(row) {
  const old = row.previous_judgment;
  return old ? "上次 #" + old.run_id + " · " + old.verdict + " " + old.note + "（仅供参考）" : "";
}

function judgmentCell(row, index, editable) {
  const value = row.judgment?.verdict;
  return '<td class="judgment">' + (editable
    ? '<button type="button" data-judge="' + index + '">' + (value ? badge(value) : "标注") + "</button>"
    : (value ? badge(value) : "—")) + "<small>" + esc(row.judgment?.note) + "</small><small>" +
    esc(previousJudgment(row)) + "</small></td>";
}

function detailTable(rows, showDetails = true, offset = 0, order = "descending") {
  if (!rows.length) return "<p>没有符合条件的分组。</p>";
  return table(["指标", "分组", "报表值", "重算值", "偏差", "状态", "级别", "报表单元格", "人工判定"], rows.map((row, index) => {
    const number = (value) => value !== null && value !== "" && Number.isFinite(+value)
      ? Number(value).toLocaleString("zh-CN", {minimumFractionDigits: definitions[row.metric].precision, maximumFractionDigits: definitions[row.metric].precision})
      : value ?? "—";
    return '<tr><td>' + esc(labels[row.metric]) + (definitions[row.metric].unit ? "（" + esc(row.metric === "conversion" && definitions[row.metric].unit === "%" ? "小数" : definitions[row.metric].unit) + "）" : "") + "</td><td>" + esc(row.bucket) + "</td>" +
      [row.reported, row.expected, row.difference].map((value, col) => '<td class="number">' + (col === 2 && value > 0 ? "+" : "") + esc(number(value)) + "</td>").join("") +
      '<td class="' + (row.status === "通过" ? "fine" : "issue") + '">' + badge(row.status) +
      "</td><td>" + badge(row.severity) + "</td><td>" + esc(row.cells.join("、") || "—") + "</td>" +
      judgmentCell(row, index+offset, showDetails) + "</tr>" +
      (row.unit_warning ? '<tr><td colspan="9" class="issue">' + esc(row.unit_warning) + "</td></tr>" : "") +
      (showDetails ? drilldownRow(row, index+offset) : "");
  })).replace('<th scope="col">偏差</th>', showDetails ?
    '<th scope="col" aria-sort="' + order + '"><button type="button" class="sort-delta" title="按差额绝对值排序">偏差 ' +
      (order === "descending" ? "↓" : "↑") + '</button></th>' : '<th scope="col">偏差</th>');
}

function renderMetricEvidence(metric, result) {
  const spec = definitions[metric];
  const version = spec.legacy ? "旧版记录未保存完整指标配置，名称和格式按可用信息还原。" :
    spec.version ? "口径版本 " + spec.version.slice(0,12) + " · 绝对容差 " + spec.tolerance.absolute +
      " · 相对容差 " + spec.tolerance.relative + " · 重要性阈值 " + spec.materiality : "";
  return '<article class="evidence-item"><h4>' + esc(labels[metric]) + "</h4>" +
    (version ? "<small>" + esc(version) + "</small>" : "") +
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
  let visible = [], page = 0, order = "descending";
  const body = $("#audit-rows");
  function draw() {
    const start = page * PAGE;
    body.innerHTML = detailTable(visible.slice(start,start+PAGE), true, start, order) + pager(page,visible.length);
  }
  body.addEventListener("toggle", event => {
    const el = event.target;
    if (!el.matches(".drilldown[open]") || el.children.length > 1) return;
    el.insertAdjacentHTML("beforeend",drilldownContents(visible[Number(el.dataset.drill)]));
  },true);
  function reset() { page = 0; refresh(); }
  let exporting = false;
  const exportButton = $("#export-excel");
  $("#audit-rows").addEventListener("click", (event) => {
    if (event.target.closest(".sort-delta")) {
      order = order === "descending" ? "ascending" : "descending";
      reset();
      body.querySelector(".sort-delta").focus({preventScroll:true});
      return;
    }
    const next = event.target.closest("[data-page]");
    if (next && !next.closest(".drilldown")) {
      page = Number(next.dataset.page);
      draw();
      $("#audit-detail-heading").focus({preventScroll:true});
      $("#audit-detail-heading").scrollIntoView({block:"start"});
      return;
    }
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
        const original = run.metrics[row.metric].rows.find(item => item.bucket === row.bucket);
        original.judgment = row.judgment = saved;
        if (saved.verdict === "已修复") {
          original.retest = row.retest = {original:run.id, run_id:null, status:"待复验"};
        } else if (row.retest?.original === run.id) {
          delete original.retest;
          delete row.retest;
        }
        dialog.close();
        if (run === report) {
          const scroll = body.querySelector(".table-scroll")?.scrollTop || 0;
          refresh();
          updateSummary(rows,causes,run);
          if ($("#todo-view")) $("#todo-view").innerHTML = todoView(run,rows);
          const current = body.querySelector(".table-scroll");
          if (current) current.scrollTop = scroll;
          body.querySelector('[data-judge="' + button.dataset.judge + '"]')?.focus({preventScroll:true});
        }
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
    visible = order === "ascending" ? matches.sort((a,b) =>
      (a.difference == null ? Infinity : Math.abs(a.difference)) - (b.difference == null ? Infinity : Math.abs(b.difference))) : matches;
    draw();
    exportButton.disabled = exporting || visible.length === 0;
  }
  $("#todo-view")?.addEventListener("click", event => {
    const button = event.target.closest("[data-todo]");
    if (!button) return;
    const row = rows[Number(button.dataset.todo)];
    metric.value = row.metric;
    status.value = severity.value = search.value = "";
    selectedCause = {metric:row.metric, buckets:new Set([row.bucket]), title:"待办定位 · " + row.bucket};
    reset();
    $("#audit-detail-heading").focus();
  });
  metric.addEventListener("change", () => { selectedCause = null; reset(); });
  status.addEventListener("change", reset);
  severity.addEventListener("change", () => {
    if (severity.value === "正常" && status.value === "issues") status.value = "";
    reset();
  });
  search.addEventListener("input", reset);
  $("#clear-filters").addEventListener("click", () => {
    metric.value = "";
    status.value = "";
    severity.value = "";
    search.value = "";
    selectedCause = null;
    reset();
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
      reset();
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
  body.printRows = () => { body.innerHTML = detailTable(rows, false); };
  body.restoreRows = draw;
}

function agentPanel() {
  return '<details class="report-extra" id="agent-panel" open>' +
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
  $("#agent-destination").textContent = "预计请求 1 次，校验失败最多重试 1 次，云端可能额外计费。只发送重要或阻断分组的偏差样例、指标汇总和证据摘要。不会发送整本 Excel、下钻明细、判定备注或业务 SQL 原文。";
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
      output.innerHTML = '<p>本次诊断来源 · ' + esc(state.source + usage) + '</p>' +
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

function issueTable(items, choosing = false, sample = false) {
  const headers = ["级别", "工作表", "单元格", "字段", "原值", "问题", "建议动作", choosing ? "选择隔离" : "已隔离"];
  if (sample) headers.pop();
  return table(headers, items.map((i, index) => {
    const row = cells([i.severity, i.sheet, i.cell, i.field, i.raw ?? "（空）", i.problem, i.action]);
    if (sample) return row;
    const choice = choosing ? '<input type="checkbox" aria-label="隔离 ' + esc(i.sheet + "!" + i.cell) +
      '" data-issue="' + index + '">' : i.isolated ? "是" : "否";
    return row.slice(0, -5) + "<td>" + choice + "</td></tr>";
  }));
}

async function confirmIssues(payload) {
  const {path, mapping, document: note, version, mode, rules, months, confirmed_fields, strict_evidence} = payload;
  const {issues,groups,total} = await api("/api/issues", {preview_digest:payload.preview_digest, state_mapping:payload.state_mapping, gmv_unit:payload.gmv_unit, item_policy:payload.item_policy, path, mapping, document: note, version, mode, rules, months, confirmed_fields, strict_evidence});
  if (!issues.length) return true;
  const dialog = $("#issue-dialog"), selected = new Set();
  const names = Object.keys(groups);
  $("#issue-options").innerHTML = names.map((key, j) =>
    '<label class="check"><input type="checkbox" data-group="' + j + '">' +
    esc(key) + "（" + groups[key] + " 行）</label>").join("");
  $("#issue-table").innerHTML = (total > issues.length ? "<p>共 " + total + " 项，展示前 " + issues.length +
    " 项。整类隔离影响所有同类问题。</p>" : "") + issueTable(issues, true);
  const button = $("#isolate");
  button.disabled = true;
  button.textContent = "隔离所选行并继续";
  dialog.onchange = ({target}) => {
    const i = issues[target.dataset.issue];
    const key = i ? i.condition + " · " + i.cell : names[target.dataset.group];
    if (target.checked) selected.add(key);
    else selected.delete(key);
    const count = new Set(issues.filter(r => selected.has(r.condition) || selected.has(r.condition + " · " + r.cell))
      .map(r => r.sheet + "!" + r.row)).size;
    button.disabled = !count;
    button.textContent = total > issues.length ? "隔离所选行或整类并继续" : "隔离 " + count + " 行并继续";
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
    mappingPanel.open = true;
    mappingPanel.scrollIntoView({block: "start"});
  }
  if (action === "isolate" && selected.size) payload.isolate = [...selected];
  return action === "keep" || action === "isolate";
}

function issueSummary(result) {
  if (!result.issues?.length) return "";
  const s = result.isolation;
  const notice = s.count ? '<p class="issue isolation-notice">已隔离 ' + s.count +
    " 行，结果仅代表保留行。条件为" + esc(s.conditions.join("、")) + "。影响字段为" +
    esc(s.fields.join("、")) + "。</p>" : "";
  return notice + '<details class="report-extra"><summary>行级问题 · ' + result.issues.length +
    " 项" + (s.count ? "" : " · 未隔离") + "</summary>" + (result.issues.length > 200 ? "<p>仅展示前 200 项，完整清单见筛查 Excel。</p>" : "") + issueTable(result.issues.slice(0,200)) + "</details>";
}

function baselineSummary(info, names) {
  if (!info) return "";
  return "<p>" + esc(info.source) + " · " + esc(info.months?.join("、") || "期间不可验证") + "</p>" +
    (info.version_note ? "<p>" + esc(info.version_note) + "</p>" : "") +
    table(["指标", "基线口径版本", "覆盖分组数", "不可比原因"], Object.entries(info.metrics).map(([key, meta]) =>
      cells([names[key], meta.version?.slice(0,12), meta.coverage, meta.reason || "—"])));
}

function runContext(result) {
  const p = result.period, gaps = result.gaps || [];
  const times = result.timing || {};
  const groupRows = Object.entries(result.group_baselines || {}).flatMap(([metric, groups]) =>
    Object.entries(groups).map(([bucket, item]) => cells([labels[metric], bucket, item.source, item.version?.slice(0,12),
      item.reported, item.reason || "可比"])));
  const trials = Object.entries(result.metrics).flatMap(([metric, m]) => (m.trials || []).map(t =>
    cells([labels[metric], t.title, t.skipped ? "未试算" : t.state, t.matched.join("、") || "—",
      t.regressions?.length, Object.entries(t.residuals || {}).map(([b,n])=>b + " " + (n ?? "缺组")).join("、"),
      t.skipped || Object.entries(t.reductions).map(([bucket,n]) => bucket + " " + n).join("、") || "无可比差额"])));
  const state = result.state_mapping;
  return (result.unverifiable || []).map(g=>'<p class="issue">无法复验 · <a href="#run-' + g.original + '">原报告 #' +
    g.original + "</a> · " + esc(labels[g.metric] + " · " + g.bucket + " · " + g.reason) + "</p>").join("") +
    Object.entries(result.formats || {}).map(([k,opts])=>"<p>" + esc(k + " 表 · " +
      [opts.decimal==="comma"?"逗号小数":opts.decimal?"点号小数":"",opts.date_order==="mdy"?"月日年":opts.date_order?"日月年":""].filter(Boolean).join(" · ")) + "</p>").join("") +
    (state?.mapping ? '<details class="report-extra"><summary>订单状态映射 · ' + esc(state.version.slice(0,12)) + "</summary>" +
      table(["原值","规范值"],Object.entries(state.mapping).map(cells)) +
      table(["映射前","行数"],Object.entries(state.before).map(cells)) +
      table(["映射后","行数"],Object.entries(state.after).map(cells)) + "</details>" : "") +
    Object.entries(p?.metrics || {}).map(([k,v])=>"<p>" + esc(labels[k] + " · " + v.field + " · 明细月份 " + v.detail.join("、")) + "</p>").join("") +
    (p ? "<p>" + esc(p.source) + " · 排除明细月份 " + esc(p.excluded?.join("、") || "无") +
      " · 排除报表月份 " + esc(p.excluded_report?.join("、") || "无") + "</p>" : "") +
    (gaps.length ? '<p class="issue evidence-notice">本次有 ' + gaps.length + " 项口径无文档依据，" +
      (result.strict_evidence ? "相关指标已阻断。" : "已逐项确认。通过仅代表与本次确认的口径一致。") + "</p>" +
      table(["指标", "字段", "本次取值", "来源", "文档状态"], gaps.map(g =>
        cells([labels[g.metric], g.label, fields[g.field]?.options?.[String(g.value)] ?? (Array.isArray(g.value) ? g.value.join("、") : g.value), g.source, g.state]))) : "") +
    '<details class="report-extra"><summary>单位与业务时点</summary>' +
    table(["指标","单位","依据"], Object.values(definitions).map(d=>cells([d.label,d.unit,d.unit_source]))) +
    table(["数据快照","退款截止","状态时点","时区"], [cells([times.snapshot,times.refund,times.status,times.timezone])]) +
    '</details><details class="report-extra"' + (result.baseline_info || result.uncompared.length ? " open" : "") +
    '><summary>逐组基线与可比性</summary>' + baselineSummary(result.baseline_info, labels) +
    table(["指标","分组","来源","基线版本","基线报表值","可比性"], groupRows) + "</details>" +
    (trials.length ? '<details class="report-extra"><summary>候选试算 · 每个指标至多 12 条</summary>' +
      "<p>可复现仅指命中分组的数值一致，实际取数逻辑待核实。差额缩小量为负表示差距扩大。</p>" +
      table(["指标","候选","证据","命中分组","原通过组转差数","剩余差额","各组绝对差额缩小量或未试算原因"], trials) + "</details>" : "");
}

function conclusionCard(result, rows) {
  const c = result.conclusion;
  if (!c) return "";
  const list = lines => lines.map(line => "<p>" + esc(line) + "</p>").join("");
  return '<section class="report-section" id="audit-conclusion"><h3>稽核结论</h3><strong>' + esc(c.summary) +
    "</strong>" + list([c.period, c.scope, ...c.blocked, ...c.policies]) +
    (c.top.length ? '<p class="mapping-note">' + esc(c.ranking) + "</p>" +
      table(["指标", "分组", "差额", "归因状态", "依据"], c.top.map(cells)) : "") +
    "<p><strong>建议动作　</strong>" + esc(c.action) + "</p><p><strong>复验条件　</strong>" + esc(c.retest) +
    '</p><div id="todo-view">' + todoView(result,rows) + "</div></section>";
}

function todoView(result,rows) {
  const link = id => '<a target="_blank" rel="noopener" href="' + location.origin + '/#run-' + Number(id) + '">报告 #' + Number(id) + "</a>";
  const priority = ["阻断","重要","提示","正常"];
  const pending = [], closed = [];
  for (const [key,label] of Object.entries(labels)) {
    const m = result.metrics[key];
    if (m && !m.rows?.length) pending.push(cells(["阻断",label,"—",m.blocked || "无可比分组","—","—"])
      .replace("</tr>", "<td>" + link(result.id) + "</td></tr>"));
  }
  const ordered = rows.map((r,i) => [r,i]).filter(([r]) => r.status !== "通过" || r.retest)
    .sort(([a],[b]) => priority.indexOf(a.severity)-priority.indexOf(b.severity));
  for (const [r,i] of ordered) {
    const v = r.judgment || r.previous_judgment, t = r.retest;
    const ids = new Set([t?.original || v?.run_id || result.id, t?.run_id || result.id]);
    const decision = v ? (r.judgment ? "" : "前次 · ") + v.verdict + " " + v.note : "待标注";
    const done = t?.status === "已复验" || (!t && r.judgment?.verdict === "误报");
    (done ? closed : pending).push(cells([r.severity,labels[r.metric],r.bucket,r.status,decision,t?.status || "—"])
      .replace("</tr>", "<td>" + [...ids].map(link).join(" · ") +
        ' <button type="button" data-todo="' + i + '">定位</button></td></tr>'));
  }
  const header = ["级别","指标","分组","状态","人工判断","复验","关联报告"];
  return '<details class="report-extra"' + (pending.length ? " open" : "") + "><summary>待处理异常 · " + pending.length +
    "</summary>" + (pending.length ? table(header,pending) : "<p>暂无待处理异常。</p>") + "</details>" +
    (closed.length ? '<details class="report-extra" open><summary>已复验或标记误报 · ' + closed.length +
      "</summary>" + table(header,closed) + "</details>" : "");
}

function showReport(result, initial = false) {
  report = result;
  // A historical definition must never appear in the active import/approval form.
  const snapshot = result.metric_snapshot || Object.values(activeDefinitions);
  definitions = Object.fromEntries(snapshot.map(item => [item.key, item]));
  labels = Object.fromEntries(snapshot.map(item => [item.key, item.label]));
  const root = $("#results");
  const metrics = Object.values(result.metrics);
  const rows = auditRows(result);
  const causes = Object.fromEntries(Object.keys(labels).map((metric) => [metric, result.metrics[metric] ? causeGroups(metric, result.metrics[metric]) : []]));
  const important = rows.filter((row) => row.severity === "重要").length;
  const notices = rows.filter((row) => row.severity === "提示").length;
  const conflicts = metrics.reduce((sum, value) => sum + (value.conflict?.length || 0) +
    (value.document_issues || []).filter((item) => item.field && (item.value != null || item.state === "文档冲突")).length +
    Object.values(value.sql_checks || {}).filter((item) => item.rule?.different).length, 0);
  const issues = metrics.flatMap((value) => value.rows || []).filter((row) => !["通过", "数值偏差"].includes(row.status)).length;
  const partial = result.uncompared.length > 0;
  const driftCount = !result.baseline && !result.baseline_info && !result.drift.length ? "无可比基线" :
    partial && !result.drift.length ? "未完全比较" : result.drift.length;
  const stats = {important, notices, issues};
  const baseline = result.baseline_info?.source || (result.baseline ? "基线 #" + (result.baseline_ids || [result.baseline]).join("、#") +
    (result.baseline_name ? " · " + result.baseline_name : "") :
    result.mode === "custom_base" ? "作为自选基线保存" : "无可比基线");
  const drift = result.drift.length
    ? table(["指标", "分组或变更", "基线编号", "基线状态或指纹", "当前状态或指纹", "基线重算值", "当前重算值", "基线报表值", "当前报表值", "基线差值", "当前差值"],
      result.drift.map((row) => cells([labels[row.metric], row.bucket, row.baseline_id ?? result.baseline,
        row.before, row.after, row.before_expected, row.after_expected,
        row.before_reported, row.after_reported, row.before_delta, row.after_delta])))
    : "<p>" + (!result.baseline && !result.baseline_info ? "找到可比的历史运行后将显示漂移。" :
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
  root.innerHTML = '<div class="section-title report-header"><div><h2>' + (initial ? "最近一次稽核" : "稽核报告") + " · " + esc(result.months?.join("、") || "期间未记录") + '</h2><p>#'  + result.id + " · " +
    esc(result.mode === "excel" && result.dataset ? "业务方报表（已映射文件）" : modes[result.mode]) + " · " + esc(result.engine) + " · " + esc(baseline) + "</p><p>" +
    esc(result.name) + " · " + esc(localTime(result.created)) + "</p></div>" +
    '<div class="report-actions"><button type="button" id="export-computed">导出本次重算基线</button><button type="button" id="freeze">冻结为基线快照</button><a class="md-export" href="/api/markdown/' + result.id +
    '" download>导出 Markdown</a><button type="button" id="download">导出 HTML</button></div></div>' + conclusionCard(result,rows) + issueSummary(result) + qualityPanel(result.quality) + runContext(result) + dashboard(rows, causes, result, stats) + skipped + reviewOverview(result, rows) +
    '<details class="report-extra"' + (result.drift.length ? " open" : "") + '><summary>漂移记录 · ' + driftCount +
    (typeof driftCount === "number" ? " 条" : "") + "</summary>" + drift +
    '</details><details class="report-extra"' + (result.risks.length ? " open" : "") + '><summary>源表风险 · ' + result.risks.length +
    " 类</summary>" + (risks || "<p>已启用的源表风险检查未命中。</p>") + '</details>' +
    '<section class="report-section" id="evidence-section"><h3>原因与排查线索</h3><div id="cause-overview" class="cause-overview">' +
    (causeOverview(causes) || (rows.length ? "<p>已产出的分组没有发现数值偏差。请另行核对文档与代码检查项。</p>" :
      '<p class="issue">没有产出可对账的分组，请先处理未完成的指标。</p>')) +
    '</div></section><section class="report-section"><div class="report-detail-title">' +
    '<h3 id="audit-detail-heading" tabindex="-1">对账明细</h3><button type="button" id="export-excel">导出筛查 Excel</button></div>' +
    (rows.some((row) => row.drilldown) ? '<p class="mapping-note">展开查看明细。试算仅反映候选规则的影响。筛查 Excel 包含所选组的明细 ID，HTML 仅保留分组。</p>' : "") +
    (metrics.some((item) => item.drilldown_limited) ? '<p class="issue">下钻已达运行上限，部分分组未附明细。</p>' : "") +
    filters + '<div class="filter-meta" aria-live="polite"><span id="filter-count"></span><strong id="active-cause"></strong></div>' +
    '<p id="export-status" class="export-status" role="status"></p><div id="audit-rows"></div></section>' + agentPanel() +
    '<details class="report-extra" open><summary>校验 SQL 与口径原文 · ' + Object.keys(result.rules).length + ' 项</summary>' +
    Object.keys(labels).filter(metric => result.rules[metric] && result.metrics[metric]).map((metric) => renderMetricEvidence(metric, result.metrics[metric])).join("") + "</details>" +
    promptDetails(result.prompt);
  root.hidden = false;
  workspaceState(true);
  const overview = root.querySelector(".overview");
  const evidence = $("#evidence-section");
  const pair = document.createElement("div");
  pair.className = "dashboard-grid supporting";
  overview.before(pair);
  pair.append(overview, evidence);
  const checkCount = document.createElement("small");
  checkCount.textContent = " · " + conflicts + " 项口径与代码差异";
  overview.querySelector("h3").append(checkCount);
  if ($("#trend-key")) $("#trend-key").onchange = event => {
    const item = summarise(rows,causes,result).items.find(m => m.key === event.target.value);
    $("#trend-chart").innerHTML = trend(item);
  };
  bindFilters(rows, causes);
  bindAgent(result.id);
  $("#export-computed").onclick = async e => {
    if (!confirm("将按报告 #" + result.id + " 已有的重算结果导出。该文件不能作为独立第三方证据。")) return;
    const button = e.currentTarget;
    button.disabled = true;
    try {
      const out = await api("/api/baselines/export", {run_id:result.id});
      $("#baseline-type").value = "external";
      await syncBaseline();
      $("#baseline-path").value = out.path;
      window.prompt("已导出本次重算基线，可复制文件路径。", out.path);
    } catch (err) { window.alert(err.message); }
    finally { button.disabled = false; }
  };
  $("#freeze").onclick = () => openFreeze(result);
  $("#download").addEventListener("click", downloadReport);
  if (!initial) root.scrollIntoView({block: "start"});
}

async function downloadReport() {
  const opened = report;
  const content = $("#results").cloneNode(true);
  restoreTables(content);
  const cssRequest = fetch("/style.css");
  content.querySelector(".report-actions").remove();
  const choice = content.querySelector("#trend-key");
  if (choice) choice.replaceWith($("#trend-key").selectedOptions[0].textContent);
  content.querySelector("#export-excel").remove();
  content.querySelector("#export-status").remove();
  content.querySelector(".prompt-actions")?.remove();
  content.querySelector("#audit-filters").remove();
  content.querySelector(".filter-meta").remove();
  content.querySelectorAll("[data-cause], [data-todo]").forEach((button) => button.remove());
  const agent = content.querySelector("#agent-panel");
  agent.querySelectorAll('[data-rejected="true"], .decision-editor, #agent-prior').forEach((node) => node.remove());
  if (agent.querySelector(".agent-result")) {
    agent.querySelectorAll("#agent-controls, #agent-destination, #agent-advanced, #agent-transfer, .explore-more")
      .forEach(node => node.remove());
    agent.open = true;
  } else {
    agent.remove();
  }
  content.querySelector("#audit-rows").innerHTML = detailTable(auditRows(opened), false);
  layoutTables(content);
  const css = await (await cssRequest).text();
  const markup = '<!doctype html><html lang="zh-CN" data-theme="' + document.documentElement.dataset.theme + '"><meta charset="utf-8"><meta name="viewport" content="width=device-width">' +
    "<title>稽核报告 #" + opened.id + "</title><style>" + css + "</style><main>" +
    content.outerHTML + "</main></html>";
  downloadText(markup, "text/html;charset=utf-8", "指标稽核报告-" + opened.id + ".html");
}

function localTime(value) {
  return new Date(value).toLocaleString("zh-CN", {hour12: false});
}

$("#cleanup-history").onclick = async () => {
  const keep = $("#keep-history").valueAsNumber, note = $("#cleanup-note");
  if (!$("#keep-history").reportValidity()) return;
  try {
    const {count} = await api("/api/history/cleanup", {keep});
    note.textContent = "可清理 " + count + " 条运行记录。";
    if (!count || !confirm("保留最近 " + keep + " 条及受保护记录，清理更早的其余运行（当前 " + count + " 条）？")) return;
    const done = await api("/api/history/cleanup", {keep, confirm:true});
    note.textContent = "已清理 " + done.count + " 条。" + (done.backup ? "备份位置 " + done.backup : "");
    await refreshHistory();
  } catch (error) { note.textContent = error.message; }
};

async function refreshHistory(initial = false) {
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
    if (initial && history.length && location.hash !== "#last" && !imported && !report) {
      try {
        const requested = location.hash.match(/^#run-(\d+)$/)?.[1];
        const last = await api("/api/history/" + (requested || history[0].id));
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

$("#add").addEventListener("click", () => openImport());
function openImport(context = null) {
  pendingExploration = context;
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

async function syncBaseline() {
  const kind = $("#baseline-type").value;
  $("#business-panel").hidden = $("#mode").value !== "excel";
  if (kind === "business" && !$("#business-panel").hidden) $("#business-panel").open = true;
  $("#baseline-fields").hidden = kind !== "external";
  $("#snapshot-field").hidden = kind !== "snapshot";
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
$("#mode").addEventListener("change", syncBaseline);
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
    "。保存当前对账分组和口径版本。未完成指标没有基线值。";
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
  $("#import-submit").textContent = "读入数据";
  if (files.length) $("#path").value = "";
  else $("#source-files").value = "";
}
$("#path").oninput = () => resetFiles();
$("#source-files").onchange = e => resetFiles(e.target.files);
$("#file-drop").ondragover = e => { e.preventDefault(); $("#file-drop").classList.add("dragging"); };
$("#file-drop").ondragleave = () => $("#file-drop").classList.remove("dragging");
$("#file-drop").ondrop = e => {
  e.preventDefault();
  $("#file-drop").classList.remove("dragging");
  $("#source-files").files = e.dataTransfer.files;
  resetFiles(e.dataTransfer.files);
};

async function selectedFiles() {
  if (filePreview) return filePreview;
  let path = $("#path").value.trim();
  if (chosenFiles.length) {
    const paths = [];
    for (const file of chosenFiles) {
      const response = await fetch("/api/files/upload", {method:"POST", body:file,
        headers:{"Content-Type":"application/octet-stream", "X-Filename":encodeURIComponent(file.name)}});
      const out = await response.json();
      if (!response.ok) throw new Error(out.error);
      paths.push(out.path);
    }
    path = paths.join("\n");
  }
  if (!path) throw new Error("请选择文件或粘贴路径。");
  if (!/[\n\r]|\.(?:csv|tsv)"?$/i.test(path)) return {path};
  const preview = await api("/api/files/preview", {path});
  $("#file-preview").innerHTML = "<p>请核对编码和列分隔。每表最多预览前 5 行、16 列。</p>" +
    preview.sheets.map(sheet => "<strong>" + esc(sheet.name + " · " + sheet.reader) + "</strong>" +
      table(Array.from({length:Math.max(0,...sheet.rows.map(r=>r.length))}, (_,i)=>"列 " + (i+1)),
        sheet.rows.map(cells))).join("");
  filePreview = {path, preview_digest:preview.digest};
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
    const data = await api("/api/import", {...selection, model: useModel, document: $("#doc-text").value,
      ...(context ? {explore_run: context.run.id} : {}),
      ...(useModel && cloudConfig ? {cloud: cloudConfig} : {})});
    if (!$("#import-dialog").open || pendingExploration !== context) return;
    showInput(data, useModel);
    $("#run-error").textContent = "";
    $("#import-dialog").close();
    if (context) {
      $("#results").hidden = false;
      workspaceState(true);
      fillExploration(context);
    } else {
      $("#input-section").scrollIntoView({block: "start"});
    }
  } catch (error) {
    const output = $("#import-error");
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
async function executeAudit(action) {
  if (imported.mapping_changed?.length) {
    $("#run-error").textContent = imported.plan_status;
    $("#sheet-mapping").open = true;
    $("#sheet-mapping").scrollIntoView();
    return;
  }
  const exporting = action === "export", preview = action === "preview";
  if (!$("#top-n").reportValidity()) return;
  const button = $("#run");
  const rules = rulesFromForm();
  const errorBox = $("#run-error");
  const months = selectedMonths(), confirmed_fields = {}, strict_evidence = $("#strict-evidence").checked;
  if (!months.length || !$("#period-ok").checked) {
    errorBox.textContent = "请勾选月份并确认本次稽核期间。";
    $("#period-ok").focus();
    return;
  }
  if (!Object.keys(rules).length) {
    errorBox.textContent = "请至少确认一项指标口径。";
    return;
  }
  for (const rule of $("#rule-list").querySelectorAll(".rule")) {
    if (!rule.querySelector(".approved").checked) continue;
    const metric = rule.dataset.metric;
    const checks = [...rule.querySelectorAll("[data-confirm]:not(:disabled)")];
    if (checks.length && strict_evidence) continue;
    confirmed_fields[metric] = {};
    for (const input of checks) {
      const field = input.dataset.confirm;
      if (!input.checked) {
        errorBox.textContent = "请逐项确认" + activeLabels[metric] + "的「" + fields[field].label + "」，或开启无依据即阻断。";
        input.focus();
        return;
      }
      confirmed_fields[metric][field] = rules[metric][field];
    }
    const empty = [...rule.querySelectorAll("[data-field]")].find((item) => !item.value.trim());
    if (empty) {
      errorBox.textContent = "请先补全" + activeLabels[rule.dataset.metric] + "的「" + fields[empty.dataset.field].label + "」。";
      empty.focus();
      empty.setCustomValidity(errorBox.textContent);
      empty.reportValidity();
      empty.setCustomValidity("");
      return;
    }
  }
  const baseline_type = $("#baseline-type").value;
  const useBaseline = !exporting && baseline_type === "external";
  const baselinePath = useBaseline ? $("#baseline-path").value.trim() : null;
  if (useBaseline && !baselinePath) {
    errorBox.textContent = "请填写自选基线 Excel 的本机路径。";
    $("#baseline-path").focus();
    return;
  }
  if (exporting && !confirm("该基线由本工作台按已确认口径重算生成，不是独立第三方结果。确认导出？")) return;
  $("#baseline-export").disabled = $("#baseline-preview").disabled = button.disabled = true;
  $("#add").disabled = true;
  button.textContent = "校验中…";
  errorBox.textContent = "";
  try {
    const timing = Object.fromEntries([...document.querySelectorAll("[data-time]")].map(i => [i.dataset.time, i.value]));
    const payload = {path: imported.path, preview_digest: imported.preview_digest, document: imported.document, version: imported.version,
      model: action === "run" && imported.model, months, timing, confirmed_fields, strict_evidence,
      baseline_type, snapshot_id:Number($("#snapshot-id").value), mode: exporting ? "simulation_base" : $("#mode").value,
      rules, baseline_path: baselinePath, top_n: $("#top-n").valueAsNumber};
    if (payload.model && cloudConfig) payload.cloud = cloudConfig;
    if (payload.mode === "excel") {
      payload.report_sql = Object.fromEntries([...document.querySelectorAll("[data-business]")]
        .filter((input) => input.value.trim()).map((input) => [input.dataset.business, input.value]));
      const missing = Object.keys(payload.report_sql).filter((key) => !rules[key]);
      if (missing.length) throw new Error("请先勾选已填写 SQL 的指标，或清空对应查询。涉及 " + missing.map(k => activeLabels[k]).join("、"));
    }
    payload.state_mapping = Object.create(null);
    for (const line of $("#state-map").value.split(/\r?\n/).filter(v=>v.trim())) {
      const pair = line.split("=").map(v=>v.trim());
      if (pair.length !== 2 || !pair[0] || !pair[1] || Object.hasOwn(payload.state_mapping,pair[0]))
        throw new Error("请逐行填写不重复的状态映射，例如 1=已支付。");
      payload.state_mapping[pair[0]] = pair[1];
    }
    payload.gmv_unit = rules.gmv ? $("#gmv-unit")?.value : "";
    payload.field_sources = {};
    for (const row of $("#rule-list").querySelectorAll(".rule")) {
      const key = row.dataset.metric;
      if (!rules[key]) continue;
      payload.field_sources[key] = Object.fromEntries([...row.querySelectorAll("[data-field]")].map(input =>
        [input.dataset.field, input.dataset.edited ? "手动填写" : imported.saved.includes(key) ? "历史确认" :
          imported.model && !imported.draft_warning ? "模型建议" : "默认值"]));
    }
    payload.item_policy = itemPolicy();
    payload.mapping = currentMapping();
    if (!await confirmIssues(payload)) return;
    if (exporting) {
      const out = await api("/api/baselines/export", payload);
      $("#baseline-type").value = "external";
      await syncBaseline();
      $("#baseline-path").value = out.path;
      $("#baseline-summary").textContent = "已导出并选中本工作台重算基线。";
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
    $("#resume-note").textContent = "重新读入最新数据。单独补充的口径文档需再次提供。";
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

// Approval sends only the opaque draft ID and explicit checks. Editing input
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
  let entries = [], editing = null;

  function openEditor(item, resume = false) {
    catalog.close();
    resetReview();
    form.reset();
    editing = item?.key && item.version ? {key:item.key, version:item.version} : null;
    $("#metric-title").textContent = resume ? "审核指标草稿" : editing ? "修订指标" : "新增指标";
    for (const key of ["label", "description", "grain", "column"]) {
      if (item?.[key]) form.elements.namedItem(key).value = item[key];
    }
    dialog.showModal();
    if (resume) showDraft(item);
  }
  function showDraft(result) {
    draft = result;
    $("#metric-sql").textContent = draft.sql;
    for (const [key, text] of Object.entries(draft.checks)) {
      const label = document.createElement("label"), box = document.createElement("input");
      label.className = "check";
      box.type = "checkbox";
      box.name = key;
      label.append(box, text);
      checks.append(label);
    }
    preview.disabled = !imported;
    sample.textContent = imported ? "仅在本机试算，不生成稽核记录。" : "请先导入工作簿，再从指标管理继续审核并试算。";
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
    const fields = item.rule_fields?.map(key => fieldsLabel(key)).join("、");
    return "<p>" + esc(item.description || fields || "未填写口径描述") + "</p>" +
      (item.sql ? "<pre>" + esc(item.sql) + "</pre>" : item.builtin ? "<small>内置指标只读。实际 SQL 随确认口径生成，可在稽核报告中查看。</small>" : "");
  }
  function fieldsLabel(key) { return fields[key]?.label || key; }
  function renderCatalog() {
    const filter = $("#catalog-filter").value, search = $("#catalog-search").value.trim().toLowerCase();
    const action = (type, text, revision="") => '<button type="button" data-action="' + type +
      '" data-revision="' + esc(revision) + '">' + text + '</button>';
    list.innerHTML = entries.map((item,i) => {
      if ((filter && item.status !== filter) || ![item.label,item.column].join(" ").toLowerCase().includes(search)) return "";
      const pending = item.status === "draft", disabled = item.status === "disabled";
      const history = [...(item.history || [])].reverse();
      const controls = item.builtin ? "" : pending ?
        (item.id ? action("resume","继续审核") + action("discard","丢弃草稿") : action("redraft","重新起草")) :
        action("edit","修订口径") + action("toggle",disabled ? "重新启用" : "停用");
      return '<details data-entry="' + i + '"><summary><strong>' + esc(item.label || item.key) + '</strong><small>' +
        esc([item.builtin ? "内置" : item.operation || "自定义",item.grain,item.column,pending ? "" : "v"+item.revision]
          .filter(Boolean).join(" · ")) + '</small><span class="badge ' + (pending ? "notice" : disabled ? "warn" : "ok") + '">' +
        (pending ? "待审核" : disabled ? "已停用" : "已启用") + "</span></summary>" + description(item) +
        '<div class="catalog-actions">' + controls + '</div>' +
        history.map(prior => '<details><summary>v' + esc(prior.revision || 1) + " · " + esc(prior.label) + " · " +
          esc(prior.operation || "初始版本") + " · " + esc(prior.column) + " · " + esc(prior.updated ? localTime(prior.updated) : "") +
          "</summary>" + description(prior) + action("restore","恢复此口径并审核",prior.revision || 1) + "</details>").join("") +
        "</details>";
    }).join("") || "<p>没有符合条件的指标。</p>";
  }
  async function loadCatalog(note="") {
    list.replaceChildren();
    status.textContent = "正在读取本地指标…";
    try {
      const data = await api("/api/metrics");
      entries = [...data.drafts, ...data.metrics];
      renderCatalog();
      status.textContent = note || "共 " + entries.length + " 项 · 展开查看口径与版本，草稿仅在本次服务中保留 30 分钟。";
    } catch (error) { status.textContent = error.message; }
  }
  $("#manage-metrics").onclick = () => { catalog.showModal(); loadCatalog(); };
  $("#catalog-filter").onchange = $("#catalog-search").oninput = renderCatalog;
  $("#catalog-close").onclick = () => catalog.close();
  $("#catalog-add").onclick = $("#new-metric").onclick = () => openEditor(null);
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
    message.textContent = "正在起草并检查 SQL…";
    try {
      const result = await api("/api/metrics/draft", {...Object.fromEntries(new FormData(form)), ...editing,
        ...(cloudConfig ? {cloud: cloudConfig} : {})});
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
      const result = await api("/api/metrics/approve", {id: draft.id, confirmed});
      form.reset();
      resetReview();
      editing = null;
      $("#metric-title").textContent = "新增指标";
      message.textContent = "已批准 v" + result.revision + (result.status === "disabled" ? "，仍为停用状态" : "") +
        "。备份位于 " + result.backup + "。请重新导入工作簿。";
    } catch (error) {
      message.textContent = error.message;
    } finally {
      saving = false;
      for (const el of dialog.querySelectorAll("input,button,textarea,select")) el.disabled = false;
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
for (const link of document.querySelectorAll("nav a")) link.onclick = () => {
  highlight(link.hash);
  if (link.hash === "#whole-book") $("#whole-book").open = true;
  if (link.hash === "#agent-panel") $("#agent-panel").open = true;
  if (link.hash === "#history") $("#history-details").open = true;
};
function workspaceState(showing) {
  for (const el of document.querySelectorAll(".report-nav, #progress-card")) el.hidden = !showing;
  for (const id of ["input-section", "rules-section", "whole-book"]) $('nav a[href="#' + id + '"]').hidden = !imported || (id === "whole-book" && Boolean(imported.preview_digest));
  $("#screen-name").textContent = showing ? "报告总览" : "数据与映射";
  highlight(showing ? "#results" : "#input-section");
}

const evidenceKinds = ["已确认", "可复现", "源表证据", "排查线索", "待定位"];
const tones = ["ok", "info", "notice", "warn", "block"];
function badge(value) {
  const tone = {"正常":"ok","通过":"ok","结果一致":"ok","未提供":"info","有差异":"warn","已修复":"ok","已确认原因":"ok","重要":"warn","提示":"notice",
    "数值偏差":"warn","待查":"notice","误报":"info","已识别":"ok","未识别":"notice","文档冲突":"block"}[value] || "block";
  return `<span class="badge ${tone}">${esc(value)}</span>`;
}
function fmt(n, digits = 2) {
  return Number(n).toLocaleString("zh-CN", {maximumFractionDigits: digits});
}
function measure(metric, value, delta = false) {
  if (value == null || !Number.isFinite(+value)) return "—";
  const storedUnit = definitions[metric].unit;
  const percent = metric === "conversion" && storedUnit === "%";
  const unit = percent ? (delta ? " 个百分点" : "%") :
    (storedUnit ? " " + esc(storedUnit) : "");
  return (delta && value > 0 ? "+" : "") +
    fmt(percent ? value * 100 : value, percent ? 4 : definitions[metric].precision) + unit;
}
function meter(pct, tone = "info") {
  return `<svg class="meter ${tone}" viewBox="0 0 100 6" preserveAspectRatio="none" aria-hidden="true">
    <rect width="100" height="6"/><rect width="${Math.min(100, Math.max(0, pct))}" height="6"/></svg>`;
}
function summarise(rows, causes, result) {
  const chosen = Object.keys(labels).filter(key => result.rules[key]);
  const items = chosen.map(key => {
    const groups = rows.filter(r => r.metric === key);
    const valid = groups.filter(r => r.difference != null && Number.isFinite(+r.difference));
    const base = valid.reduce((n,r) => n + Math.abs(r.expected), 0);
    const total = valid.reduce((n,r) => n + Math.abs(r.difference), 0);
    const monthly = key !== "units" && groups.length && groups.every(r => /^\d{4}-\d{2}$/.test(r.bucket));
    const series = monthly ? groups.slice().sort((a,b) => a.bucket.localeCompare(b.bucket)) : [];
    return {key, groups, series, peak:valid[0], rate:base ? 100 * total / base : null};
  });
  const assigned = new Map();
  const counts = Array(evidenceKinds.length).fill(0);
  evidenceKinds.forEach((kind, i) => {
    for (const item of items) for (const group of causes[item.key]) {
      if (group.kind !== kind) continue;
      for (const b of group.buckets) {
        const id = item.key + ":" + b;
        if (!assigned.has(id)) assigned.set(id, i);
      }
    }
  });
  for (const r of rows) if (r.status !== "通过") {
    const index = r.judgment?.verdict === "已确认原因" ? 0 : assigned.get(r.metric + ":" + r.bucket) ?? 4;
    counts[index]++;
  }
  return {items, counts};
}
function conclusion(rows, causes, items) {
  const important = rows.filter(r => r.severity === "重要");
  const todo = important.filter(r => !r.judgment?.verdict).length;
  const target = items.filter(item => item.groups.some(r => r.severity === "重要"))
    .sort((a,b) => (b.rate ?? -1) - (a.rate ?? -1))[0];
  const peak = target?.groups.find(r => r.severity === "重要") || rows.find(r => Number(r.difference));
  const confirmed = rows.find(r => r.metric === peak?.metric && r.bucket === peak?.bucket && r.judgment?.verdict === "已确认原因")
    || rows.find(r => r.judgment?.verdict === "已确认原因");
  const reason = Object.entries(causes).flatMap(([key,list]) => list.filter(c => c.kind === "已确认")
    .map(c => labels[key] + " · " + c.title));
  const blocked = rows.filter(r => r.severity === "阻断").length;
  const missed = items.filter(m => !m.groups.length).length;
  const first = peak ? `${labels[peak.metric]} · ${peak.bucket} 报表${peak.difference > 0 ? "偏高" : "偏低"} ${measure(peak.metric, Math.abs(peak.difference),true).replace("+","")}` :
    !rows.length ? "没有可对账的分组" : "可比组未发现数值偏差";
  const why = confirmed ? (confirmed.metric !== peak?.metric ? "另有确认 · " : "") + labels[confirmed.metric] + " · " + confirmed.bucket + " 已人工确认" +
    (confirmed.judgment.note ? "，" + [...confirmed.judgment.note].slice(0, 32).join("") + (confirmed.judgment.note.length > 32 ? "…" : "") : "，未填原因") :
    reason[0] || "暂无已确认原因";
  const done = important.length - todo;
  $("#progress-card").innerHTML = `<strong>重要分组标注</strong><b>${done} / ${important.length}</b>${meter(important.length ? done / important.length * 100 : 0)}
    <small>${todo ? "还有 " + todo + " 组待标注" : "暂无待标注的重要分组"}</small>`;
  return `<h3>偏差与标注进度</h3><strong>${esc(first)}</strong><p>${esc(why)}</p>
    <p>${todo} 组重要偏差待标注${blocked ? " · " + blocked + " 组阻断" : ""}${missed ? " · " + missed + " 项未完成" : ""}</p>`;
}
function distribution(counts) {
  const total = counts.reduce((a,b) => a+b,0);
  let x = 0;
  const bars = counts.map((n,i) => {
    const w = total ? n/total*100 : 0;
    x += w;
    return `<rect class="${tones[i]}" x="${x-w}" width="${w}" height="10"/>`;
  });
  return `<div class="chart-title"><h3>证据状态分布</h3><small>异常 ${total} 组 · 已去重</small></div>
    <svg class="stack" viewBox="0 0 100 10" preserveAspectRatio="none" aria-hidden="true">${bars.join("")}</svg>
    ${counts.map((n,i) => `<div class="distribution ${tones[i]}"><span>${evidenceKinds[i]}</span><b>${n} 组</b><small>${total ? fmt(100*n/total,1) : 0}%</small></div>`).join("")}`;
}
function deviations(items) {
  const max = Math.max(100,...items.map(m => m.rate || 0));
  return `<div class="chart-title"><h3>偏差幅度</h3><small>绝对差额占比 · 最大单组差额</small></div>` +
    items.map(({key, peak, rate}) => `<div class="deviation">
      <span>${esc(labels[key])}</span>${meter(rate == null ? 0 : 100*rate/max)}
      <b>${rate == null ? "—" : fmt(rate,2) + "%"}</b><span>${measure(key,peak?.difference,true)}</span></div>`).join("") +
    `<small>可比组 |差额| 合计 ÷ |重算值| 合计 · ${max > 100 ? "满格 " + fmt(max) + "%" : "分母为零时不计算"}</small>`;
}

function plot(item, mini = false) {
  const {series, key} = item;
  const valid = value => value != null && Number.isFinite(+value);
  const values = series.flatMap(r => [r.reported, r.expected]).filter(valid).map(Number);
  if (!values.length || series.length < 2) return "";
  const lo = Math.min(...values), hi = Math.max(...values);
  const w = mini ? 98 : 620, h = mini ? 36 : 186;
  const l = mini ? 2 : 79, top = mini ? 3 : 15, bottom = mini ? 33 : 150;
  const x = i => l + i * (w-l-(mini ? 2 : 32)) / (series.length-1);
  const y = n => top + (bottom-top)*(hi === lo ? .5 : (hi-n)/(hi-lo));
  let grid = "", area = "", points = "", lines = "";
  if (!mini) for (let i = 0; i <= (hi === lo ? 0 : 3); i++) {
    const n = hi - (hi-lo)*i/3;
    const tick = key === "conversion" ? fmt(n*100,2) + "%" :
      Math.abs(n) >= 10000 ? fmt(n/10000,2) + "万" : fmt(n,2);
    grid += `<path d="M${l} ${y(n)}H${w-26}"/><text x="${l-10}" y="${y(n)+4}" text-anchor="end">${tick}</text>`;
  }
  const connected = i => i > 0 && Date.parse(series[i].bucket+"-01") - Date.parse(series[i-1].bucket+"-01") < 32*86400000;
  series.forEach((r,i) => {
    const prev = series[i-1];
    if (connected(i) && [prev.reported,prev.expected,r.reported,r.expected].every(valid)) {
      area += `M${x(i-1)} ${y(prev.reported)}L${x(i)} ${y(r.reported)}V${y(r.expected)}L${x(i-1)} ${y(prev.expected)}Z`;
    }
    if (!mini && (i === series.length-1 || (i % Math.ceil(series.length/7) === 0 && i < series.length - Math.ceil(series.length/7)))) {
      grid += `<text x="${x(i)}" y="177" text-anchor="middle">${r.bucket.slice(2).replace("-","/")}</text>`;
    }
  });
  for (const prop of ["reported","expected"]) {
    let path = "";
    series.forEach((r,i) => {
      if (!valid(r[prop])) return;
      path += (connected(i) && valid(series[i-1][prop]) ? "L" : "M") + x(i) + " " + y(r[prop]);
      if (!mini && series.length <= 36) points += `<circle class="${prop}" cx="${x(i)}" cy="${y(r[prop])}" r="3.6"><title>${r.bucket} · ${prop === "reported" ? "报表" : "重算"} ${measure(key,r[prop])}</title></circle>`;
    });
    lines += `<path class="${prop}" d="${path}"/>`;
  }
  return `<svg class="${mini ? "spark" : "lineplot"}" viewBox="0 0 ${w} ${h}" ${mini ? 'aria-hidden="true"' : 'role="img" aria-label="月度报表与重算趋势，逐月数值见对账明细"'}>
    <g class="grid">${grid}</g><path class="gap-fill" d="${area}"/>${lines}${points}</svg>`;
}
function trend(item) {
  const last = item.series.at(-1);
  return `<div class="legend"><span>报表值</span><span>重算值</span><small>${last.bucket}　${measure(item.key,last.reported)} / ${measure(item.key,last.expected)}</small></div>` + plot(item);
}
function dashboard(rows, causes, result, stats) {
  const {items, counts} = summarise(rows, causes, result);
  const monthly = items.filter(item => item.series.length > 1 && item.series.some(r => r.reported != null || r.expected != null));
  const cards = items.map(({key, peak, series, groups}, index) => {
    const value = measure(key,peak?.difference,true);
    const caption = !groups.length ? "未完成" : groups.every(row => row.status === "通过")
      ? "全部 " + groups.length + " 组通过" : peak && +peak.difference ? "最大偏差 · " + peak.bucket : "存在不可比分组";
    return `<article class="stat ${["info","ok","warn","notice"][index%4]}"><span>${esc(labels[key])}</span>
      <div class="metric-readout"><strong>${value}</strong></div>${plot({key, series},true)}
      <small>${esc(caption)}</small></article>`;
  });
  return `<div class="stats metric-cards"><article class="stat warn"><span>重要偏差</span><strong>${stats.important} 组</strong>
     <small>提示 ${stats.notices} · 分组异常 ${stats.issues}</small></article>${cards.join("")}</div>
    <div class="dashboard-grid${monthly.length ? "" : " no-trend"}">
      <section class="sheet conclusion">${conclusion(rows,causes,items)}</section>
      <section class="sheet deviations">${deviations(items)}</section>
      ${monthly.length ? `<section class="sheet trends"><div class="chart-title"><h3>月度核对趋势</h3>
      <select id="trend-key" aria-label="趋势指标">${monthly.map(m=>option(m.key,labels[m.key])).join("")}</select></div>
      <div id="trend-chart">${trend(monthly[0])}</div></section>` : ""}
      <section class="sheet evidence-bar">${distribution(counts)}</section>
    </div>`;
}
function updateSummary(rows, causes, result) {
  const {items,counts} = summarise(rows,causes,result);
  $("#results .conclusion").innerHTML = conclusion(rows, causes, items);
  $("#results .evidence-bar").innerHTML = distribution(counts);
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
  if (!table.tBodies[0] || table.matches(".ready")) return;
  table.classList.add("ready");
  const headers = [...table.tHead.rows[0].cells].map(cell => cell.textContent);
  const body = table.tBodies[0];
  const all = [...body.rows];
  for (const row of all) {
    if (row.cells.length !== headers.length) continue;
    row.classList.add("record");
    [...row.cells].forEach((cell,i) => {
      cell.dataset.caption = headers[i].replace(/[↓↑]/g,"").trim();
      if (/^(基线|当前)(重算值|报表值|差值)$|^(非空行（含表头）|数据行数|空值|可读取的公式|报表|确认口径重算)$|按绝对值降序/.test(headers[i])) {
        cell.classList.add("number");
        table.tHead.rows[0].cells[i].classList.add("number");
      }
      if (headers[i] === "状态" && !cell.children.length) cell.innerHTML = badge(cell.textContent);
      if (headers[i] === "业务 SQL" && !cell.children.length) {
        const [state, ...suffix] = cell.textContent.split(" · ");
        cell.innerHTML = badge(state) + (suffix.length ? " · " + esc(suffix.join(" · ")) : "");
      }
    });
  }
  if (headers.length >= 7) table.classList.add("wide-table");
  if (!table.isConnected || all.length <= PAGE || (table.closest("#audit-rows") && !table.closest(".drilldown"))) return;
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
function restoreTables(copy) {
  const cloned = copy.querySelectorAll("table");
  $("#results").querySelectorAll("table").forEach((source,i) => {
    const info = paged.get(source);
    if (info) cloned[i].tBodies[0].replaceChildren(...info.all.map(row=>row.cloneNode(true)));
  });
  copy.querySelectorAll(".pager").forEach(p => p.remove());
}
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
