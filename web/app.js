"use strict";

const $ = (selector) => document.querySelector(selector);
let labels, fields, definitions, activeLabels, activeDefinitions;
const modes = {
  excel: "Excel 业务方报表", custom_base: "自选 Excel 基线",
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
  $("#batch-results").replaceChildren();
  $("#batch-note").hidden = !data.batch?.length;
  if (data.batch?.length) $("#batch-note").textContent = "共 " + (data.batch.length+1) +
    " 份文件，当前显示首份。使用相同口径逐份计算，后续文件独立识别映射并确认期间和隔离行。";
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
  renderBaselinePickers(data);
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
      showInput({...response, batch:imported.batch}, useModel);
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

async function confirmIssues(payload, consent = {}) {
  const {path, mapping, document: note, version, mode, rules, months, confirmed_fields, strict_evidence} = payload;
  const {issues,group_rows,group_row_ids,total,baseline_cached} = await api("/api/issues", {baseline_profile_id:payload.baseline_profile_id, timing:payload.timing, preview_digest:payload.preview_digest, state_mapping:payload.state_mapping, gmv_unit:payload.gmv_unit, item_policy:payload.item_policy, path, mapping, document: note, version, mode, rules, months, confirmed_fields, strict_evidence});
  if (payload.baseline_profile_id) {
    payload.baseline_cache_only = baseline_cached;
    if (!baseline_cached && !consent.approved) {
      if (!confirm("将使用 " + cloudLabel() + " 检查尚未缓存的指标口径，每份文件调用一次。发送字段结构、口径、期间、行数、指纹及适用的分类规则或自定义 SQL。明细留在本机，调用可能计费。继续？")) return false;
      consent.approved = true;
    }
    $("#run").textContent = baseline_cached ? "沿用检查结果，本机校验中…" : "检查口径可复现性中…";
  }
  if (!issues.length) return true;
  const dialog = $("#issue-dialog"), selected = new Set(), rowCounts = new Map();
  dialog.querySelector("h2").textContent = "核对行级问题 · " + payload.path.split(/[\\/]/).pop();
  const names = Object.keys(group_rows);
  $("#issue-options").innerHTML = names.map((key, j) =>
    '<label class="check"><input type="checkbox" data-group="' + j + '">' +
    esc(key) + "（" + group_rows[key] + " 行）</label>").join("");
  $("#issue-table").innerHTML = (total > issues.length ? "<p>共 " + total + " 项，仅展示前 " + issues.length +
    " 项，逐行勾选仅限表内。整类隔离覆盖该条件的全部行。查看完整清单，请先不隔离运行一次，再导出筛查 Excel 查看「行级问题」页。</p>" : "") + issueTable(issues, true);
  const button = $("#isolate");
  button.disabled = true;
  button.textContent = "隔离所选行并继续";
  dialog.onchange = ({target}) => {
    const i = issues[target.dataset.issue];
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
    button.textContent = "隔离 " + rowCounts.size + " 行并继续";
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

function issueSummary(result, total) {
  if (!result.issues?.length) return "";
  const visible = result.issues.slice(0, 200);
  const s = result.isolation;
  const notice = s.count ? '<p class="issue isolation-notice">已隔离 ' + s.count +
    " 行，结果仅代表保留行。条件为" + esc(s.conditions.join("、")) + "。影响字段为" +
    esc(s.fields.join("、")) + "。</p>" : "";
  return notice + '<details class="report-extra"><summary>行级问题 · ' + total +
    " 项" + (s.count ? "" : " · 未隔离") + "</summary>" + (total > visible.length ? "<p>仅展示前 200 项，完整清单见筛查 Excel。</p>" : "") + issueTable(visible) + "</details>";
}

function baselineSummary(info, names) {
  if (!info) return "";
  return "<p>" + esc(info.source) + " · " + esc(info.months?.join("、") || "期间不可验证") + "</p>" +
    (info.version_note ? "<p>" + esc(info.version_note) + "</p>" : "") +
    table(["指标", info.kind === "cloud" ? "检查口径版本" : "基线口径版本", "覆盖分组数", "不可比原因"], Object.entries(info.metrics).map(([key, meta]) =>
      cells([names[key], meta.version?.slice(0,12), meta.coverage, meta.reason || "—"]))) +
    (info.values ? table(["指标", "分组", info.kind === "cloud" ? "模型值" : "基线值"], Object.entries(info.values).flatMap(([k,values]) =>
      Object.entries(values).map(([bucket,value]) => cells([names[k],bucket,value])))) : "");
}

function localTime(value) {
  return new Date(value).toLocaleString("zh-CN", {hour12: false});
}

async function refreshHistory(initial = false) {
  const root = $("#history-list");
  try {
    const history = await api("/api/history");
    $("#history-count").textContent = history.length + " 条";
    root.innerHTML = history.length ? table(["编号", "运行时间", "工作簿", "报表版本", "隔离情况", "SQL 来源", "报告"],
      history.map((row) => cells(["#" + row.id, localTime(row.created), row.name, modes[row.mode] || "旧版记录", isolationLabel(row), row.engine]).replace(
        "</tr>", '<td><button type="button" data-id="' + row.id + '">查看</button></td></tr>'))) : "<p>暂无记录。</p>";
    for (const button of root.querySelectorAll("[data-id]")) {
      button.addEventListener("click", async () => {
        try {
          const selected = await api("/api/history/" + button.dataset.id);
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

$("#history-expand").onclick = () => {
  $("#history-dialog").showModal();
  $("#history-close").focus();
};
$("#history-close").onclick = () => $("#history-dialog").close();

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
  $("#baseline-options summary").textContent = "基线设置与导出 · " + $("#baseline-type").selectedOptions[0].textContent;

  if (kind === "business" && !$("#business-panel").hidden) $("#business-panel").open = true;

  $("#snapshot-field").hidden = kind !== "snapshot";
  $("#baseline-export").hidden = $("#check-note").hidden = $("#cache-note").hidden = kind !== "cloud";
  $("#baseline-preview").textContent = kind === "cloud" ? "预览检查结果" : "预览所选基线";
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
  const response = await fetch("/api/files/upload", {method:"POST", body:file,
    headers:{"Content-Type":"application/octet-stream", "X-Filename":encodeURIComponent(file.name)}});
  const out = await response.json();
  if (!response.ok) throw new Error(file.name + " · " + out.error);
  return out.path;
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
    path.id = index ? "baseline-path-" + index : "baseline-path";
    if (names.length > 1) picker.querySelector("span").textContent = name + " · 对应基线 Excel 路径";
    path.oninput = () => {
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
        if (!/\.(xlsx|xlsm|xls|xlsb|xltx|xltm)$/i.test(selected.name)) throw new Error("请选择 Excel 基线文件。");
        path.value = await uploadFile(selected);
        if (path.isConnected) path.oninput();
      } catch (error) {
        if (path.isConnected) $("#run-error").textContent = "基线文件读取失败。" + error.message;
      } finally {
        path.disabled = button.disabled = false;
        button.textContent = "选择基线文件";
      }
    };
    root.append(picker);
  });
}

async function selectedFiles() {
  if (filePreview) return filePreview;
  let path = $("#path").value.trim();
  if (chosenFiles.length) {
    const paths = [];
    for (const file of chosenFiles) paths.push(await uploadFile(file));
    path = paths.join("\n");
  }
  if (!path) throw new Error("请选择文件或粘贴路径。");
  if (!/[\n\r]|\.(?:csv|tsv)"?$/i.test(path)) return {path};
  const paths = path.split(/[\r\n]+/).map(p=>p.trim()).filter(Boolean);
  const independent = paths.length > 1 && !$("#combine-files").checked;
  if (paths.length > 32 || new Set(paths).size !== paths.length) throw new Error("请提供 1 至 32 个不同的文件。");
  const inputs = [], sheets = [];
  for (const file of independent ? paths : [path]) {
    const preview = await api("/api/files/preview", {path:file});
    inputs.push({path:file, preview_digest:preview.digest});
    for (const sheet of preview.sheets) sheets.push({...sheet, name:independent ? file.split(/[\\/]/).pop() + " · " + sheet.name : sheet.name});
  }
  $("#file-preview").innerHTML = "<p>请核对编码和列分隔。每表最多预览前 5 行、16 列。</p>" +
    sheets.map(sheet => "<strong>" + esc(sheet.name + " · " + sheet.reader) + "</strong>" +
      table(Array.from({length:Math.max(0,...sheet.rows.map(r=>r.length))}, (_,i)=>"列 " + (i+1)),
        sheet.rows.map(cells))).join("");
  filePreview = {...inputs[0], batch:inputs.slice(1)};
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
    const data = await api("/api/import", {...first, model: useModel, document: $("#doc-text").value,
      ...(context ? {explore_run: context.run.id} : {}),
      ...(useModel && cloudConfig ? {cloud: cloudConfig} : {})});
    if (!$("#import-dialog").open || pendingExploration !== context) return;
    showInput({...data,batch}, useModel);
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
        if (!confirm(name + " · " + data.months.join("、") + "。确认沿用首份文件已确认的指标口径和设置？")) {
          line.textContent = name + " · 已跳过";
          continue;
        }
        const mapping = Object.fromEntries(data.roles.map(r => [r.id, data.layout[r.id] || null]));
        current = {...payload, ...file, version:data.version, months:data.months, mapping, isolate:[]};
      }
      current.baseline_path = baselinePaths[index] || null;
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
        line.textContent = name + " · " + (latest.cloud_origin ? latest.cloud_origin.usage + " · " : "") + latest.conclusion.status + " ";
        const view = document.createElement("button");
        view.textContent = "查看报告 #" + id;
        view.onclick = async () => showReport(await api("/api/history/" + id));
        line.append(view);
      }
    } catch (error) {
      line.className = "form-error";
      line.textContent = name + " · " + error.message;
    }
  }
  if (latest) {
    showReport(latest, true);
    await refreshHistory();
  }
}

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
  const inputs = [...document.querySelectorAll("#baseline-fields input[type=text]")];
  const baselinePaths = useBaseline ? inputs.map(input => input.value.trim()) : [];
  const missingPath = useBaseline && inputs.find(input => !input.value.trim() || input.disabled);
  if (missingPath) {
    errorBox.textContent = missingPath.disabled ? "基线文件正在读取，请稍候。" : "请为每份数据选择基线文件或填写本机路径。";
    $("#baseline-options").open = true;
    missingPath.focus();
    return;
  }
  const useCloud = exporting || baseline_type === "cloud";
  const batch = imported.batch || [];
  if (batch.length && !useCloud && !useBaseline && baseline_type !== "history") {
    errorBox.textContent = "多份独立文件可选自动历史、口径可复现性检查或逐份指定基线文件。使用其他参照时，请单独导入对应文件。";
    return;
  }
  if (useCloud && !cloudConfig) {
    errorBox.textContent = "口径可复现性检查缺少接口配置。请在云端模型设置中配置并启用服务地址、模型 ID 和 API Key。";
    return;
  }
  $("#baseline-export").disabled = $("#baseline-preview").disabled = button.disabled = true;
  $("#add").disabled = true;
  button.textContent = "校验中…";
  errorBox.textContent = "";
  try {
    const timing = Object.fromEntries([...document.querySelectorAll("[data-time]")].map(i => [i.dataset.time, i.value]));
    const payload = {path: imported.path, preview_digest: imported.preview_digest, document: imported.document, version: imported.version,
      model: action === "run" && !useBaseline && imported.model, months, timing, confirmed_fields, strict_evidence,
      baseline_type, snapshot_id:Number($("#snapshot-id").value), mode: exporting || (preview && useCloud) ? "source" : "excel",
      rules, baseline_path: baselinePaths[0] || null, top_n: $("#top-n").valueAsNumber};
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
  $("#catalog-add").onclick = () => openEditor(null);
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
for (const link of document.querySelectorAll("nav a")) link.onclick = event => {
  event.preventDefault();
  const showing = link.hash === "#results";
  workspaceState(showing);
  $(link.hash).scrollIntoView({block:"start"});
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
      if (/^(基线|当前)(重算值|报表值|差值)$|^(非空行（含表头）|数据行数|空值|可读取的公式|报表|确认口径重算)$|按绝对值降序/.test(headers[i])) {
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
