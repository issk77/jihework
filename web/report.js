// 报告区渲染：管理层摘要、对账明细筛选、证据下钻、人工标注、对比表和导出确认。
"use strict";

async function confirmReport(run_id, kind, selection) {
  const info = await api("/api/export/preview", {run_id, kind, selection});
  const name = {xlsx:"筛选 Excel",markdown:"Markdown",html:"HTML"}[kind];
  if (report?.id !== run_id || !window.confirm("导出 " + name + " · 报告 #" + run_id + "\n\n" +
      info.lines.map(plain).join("\n") + "\n\n确认生成文件？")) return null;
  return info;
}

function auditRows(result) {
  const evidence = new Map();
  for (const proof of result.proofs) for (const bucket of proof.buckets) {
    const id = JSON.stringify([proof.metric, bucket]);
    if (!evidence.has(id)) evidence.set(id, []);
    evidence.get(id).push(proof);
  }
  const priority = ["阻断","重要","提示","正常"];
  return result.conclusion.metrics.flatMap(({key:metric, reason}, rank) => {
    if (reason) return [{metric, rank, reason, missing:true, bucket:"—", severity:"阻断", status:"未完成", cells:[], proofs:[]}];
    return result.metrics[metric].rows.map(row => {
      const proofs = evidence.get(JSON.stringify([metric, row.bucket])) || [];
      const analysis = result.conclusion.analysis?.[metric]?.[row.bucket];
      return {...row, metric, rank, proofs, analysis, severity:row.severity ||
        (row.status === "通过" ? "正常" : row.status === "数值偏差" ? "重要" : "阻断")};
    });
  }).sort((a,b) => priority.indexOf(a.severity) - priority.indexOf(b.severity) ||
    a.rank - b.rank || Math.abs(b.difference) - Math.abs(a.difference) || a.bucket.localeCompare(b.bucket));
}

function closed(row) {
  return row.retest ? row.retest.status === "已复验" : row.judgment?.verdict === "误报";
}

function retestLinks(row, interactive) {
  if (!row.retest) return "";
  const t = row.retest;
  const links = [t.original,t.run_id].filter(Boolean).map(id => interactive
    ? `<a href="/#run-${Number(id)}" target="_blank" rel="noopener">#${Number(id)}</a>` : "#" + Number(id));
  return `<small>${esc(t.status)}${t.reason ? " · " + esc(plain(t.reason)) : ""} · ${links.join(" → ")}</small>`;
}

function dimensionLabel(metric, name) {
  const rule = report.rules[metric];
  const field = name === "日期" ? rule.time_field || "会话时间" : name;
  const data = matchesReport(imported, report) ? imported : null;
  const source = definitions[metric]?.calculation?.source;
  const roles = name === "品类" ? (rule.category_source === "products" ? ["02"] :
    rule.category_source === "items" ? ["04"] : ["03","04","02"]) :
    source === "sessions" || metric === "conversion" ? ["06"] : source === "items" || metric === "units" ? ["04","03"] : ["03"];
  let column = field;
  for (const role of roles) {
    const mapping = data?.layout[role];
    const index = mapping?.fields[field];
    if (!index) continue;
    const sheet = data.catalog.find(s=>s.name === mapping.sheet);
    column = sheet?.headers[mapping.header-1]?.[index-1] || field;
    break;
  }
  // A category column may carry an explicitly documented business dimension.
  if (name === "品类" && column === "品类") {
    const note = report.metrics.units?.evidence?.["品类"] || data?.evidence?.units?.["品类"];
    const alias = note?.text.match(/品类列实际为([^，。；、\s]+)/u)?.[1];
    if (alias) return name + "（来源列：" + alias + "） · 原表头「" + column + "」，见计算规则文档";
  }
  return name + "（来源列：" + column + "）";
}

function distribution(row) {
  if (row.distribution_error) return '<p class="issue">' + esc(plain(row.distribution_error)) + '</p>';
  const data = row.distribution;
  if (!data) return "";
  const trial = data.trial;
  const order = ["订单状态","会话结果","品类","日期","渠道","门店","国家"];
  const tables = order.filter(name => data.dimensions[name]).map((name, index) => {
    const group = data.dimensions[name];
    const peak = group.largest;
    const summary = peak ? " · 差额绝对值最大　" + esc(peak.label) + " " + measure(row.metric,peak.delta,true) : "";
    const label = dimensionLabel(row.metric,name);
    const headers = [name, "重算贡献", "占比", "行数", ...(trial ? ["候选贡献", "候选行数", "候选减重算"] : [])];
    const entries = group.values.map(v => {
      const share = v.share == null ? "—" : (100*v.share).toFixed(2) + "%";
      return "<tr><td>" + esc(v.label) + "</td><td>" + measure(row.metric,v.value) + "</td><td>" + share +
        "</td><td>" + v.count + "</td>" + (trial ? "<td>" + measure(row.metric,v.candidate) + "</td><td>" +
        v.candidate_count + "</td><td>" + measure(row.metric,v.delta,true) + "</td>" : "") + "</tr>";
    });
    return "<details" + (index ? "" : " open") + "><summary>" + esc(label) + summary + "</summary>" + table(headers,entries) + "</details>";
  });
  return "<h4>维度分解 · 查看各项贡献，不能单凭分布认定原因</h4><p>各维度独立核对，按重算贡献绝对值列前 20 项。合计为零时不计算占比。" +
    (trial ? " 命中候选　" + esc(trial) : "") + "</p>" + tables.join("");
}

function groupAnalysis(row, compact = false) {
  const info = row.analysis;
  if (!info) return "";
  const factors = info.factors;
  const amount = v => measure(row.metric,v,true);
  const dimension = name => name === "日期" ? "时段（按日）" : name;
  let html = "";
  if (factors?.reason) {
    html += "<small>无法拆解量价 · " + esc(factors.reason) + "</small>";
  } else if (factors) {
    html += `<div class="factors"><b>GMV 量价拆解</b>
      <span>量差 ${amount(factors.volume)}</span><span>价差 ${amount(factors.price)}</span>
      <span>交互项 ${amount(factors.interaction)}</span></div>
      <small>客单价 · 重算 ${measure("gmv",factors.expected_price)} / 单，报表 ${measure("gmv",factors.reported_price)} / 单</small>`;
    if (!compact) html += `<p>同月有效订单数 · 重算 ${esc(factors.expected_orders)} 单，报表 ${esc(factors.reported_orders)} 单。
      两侧分别用 GMV 除以订单数，客单价仅在展示时舍入。量差为订单数变化 × 重算客单价，价差为客单价变化 × 重算订单数，
      交互项为两者变化的乘积（含舍入尾差）。仅作数值拆解。</p>`;
  }
  if (info.dimensions) {
    const leaders = info.leaders.map(dimension).join("、");
    html += "<p>试算中单项差额绝对值最大 · <b>" + esc(leaders) + "</b></p>";
    if (!compact) {
      html += table(["维度","最大贡献项","该项差额","维度差额合计"],info.dimensions.map(d=>
        "<tr><td>"+esc(dimension(d.name))+"</td><td>"+esc(d.label)+"</td><td>"+amount(d.delta)+"</td><td>"+amount(d.total)+"</td></tr>"));
      html += "<p>各维度独立核对同一差额，不跨维度求和。候选试算吻合，实际原因仍需核实。</p>";
    }
  } else if (!compact && row.status === "数值偏差" && !row.bounds) {
    html += "<p>缺少能核对差额的候选贡献，不能仅从重算分布判断偏差来源。</p>";
  }
  return html + "<p>" + esc(info.advice) + "</p>";
}

function groupProof(row) {
  const selected = row.selectedTrial || 0;
  const alternatives = row.alternatives || [];
  const current = selected ? alternatives[selected-1] : row;
  const names = alternatives.length ? [report.metrics[row.metric].group_trials[row.bucket][0],
    ...alternatives.map(a => a.trial[0])] : [];
  const picker = names.length ? '<label>查看候选明细<select data-trial>' +
    names.map((name,i) => option(i,name,i===selected)).join("") + '</select></label>' : "";
  const trials = report.metrics[row.metric].trials || [];
  const items = row.proofs.map(p => {
    const trial = trials.find(t => t.title === p.title);
    const impact = trial?.regressions ? `<p>原本对得上、试算后对不上 ${trial.regressions.length} 组 · 剩余差额 ${measure(row.metric,trial.residuals?.[row.bucket],true)}</p>` : "";
    return `<article><strong>${esc(p.state)} · ${esc(plain(p.title))}</strong><p>${esc(plain(p.note))}</p>${impact}${detail("查看 SQL",p.sql)}</article>`;
  });
  return `<div class="group-proof"><p>报表位置　${esc(row.cells.join("、") || "无对应单元格")}</p>
    ${row.reason ? "<p>" + esc(plain(row.reason)) + "</p>" : ""}
    ${items.join("")}${picker}
    ${selected ? "" : groupAnalysis(row) + distribution(row)}
    ${row.analysis ? "" : "<p>" + esc(definitions[row.metric].next_check) + "</p>"}
    ${current.drilldown ? "<h4>" + esc(plain(current.drilldown.measure)) + "</h4>" + drilldownContents({...row, drilldown:current.drilldown}) : picker ? "<p>本候选明细超出展示上限。</p>" : ""}</div>`;
}

function drilldownContents(row) {
  const detail = row.drilldown;
  if (!detail) return "";
  const session = definitions[row.metric]?.calculation?.source === "sessions" || row.metric === "conversion";
  const label = session ? "会话 ID" : "订单 ID";
  const entries = detail.items.map((item) => cells([item.id,
    item.value.toLocaleString("zh-CN", {maximumFractionDigits: session ? 10 : 6})]));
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
    : (value ? badge(value) : "—")) + "<small>" + esc(row.judgment?.note) + "</small>" + retestLinks(row,editable) + "<small>" +
    esc(previousJudgment(row)) + "</small></td>";
}

function detailTable(rows, interactive = true, offset = 0) {
  if (!rows.length) return "<p>没有符合筛选条件的记录。</p>";
  const bounded = rows.some(r => "bounds" in r);
  return table(["指标","分组",bounded ? standardLabel(definitions[rows[0].metric].standard?.type) : "报表上的值","按规则算出的值",bounded ? "边界距离" : "差额","校验状态","级别","证据","人工判定 / 复验"], rows.map((row,i) => {
    const index = i + offset;
    const proof = row.proofs[0]?.state || (row.status === "通过" ? "—" : "待定位");
    const evidence = interactive && !row.missing
      ? `<button class="proof-button" data-proof="${index}" aria-expanded="false">${esc(proof === "—" ? "查看" : proof)}</button>`
      : esc(proof) + (row.cells.length ? "<small>" + esc(row.cells.join("、")) + "</small>" : "");
    const download = interactive && !row.missing
      ? '<button type="button" class="link-button group-export" data-group-export="' + index + '">导出本组全部行</button>' : "";
    return `<tr><td>${esc(labels[row.metric])}</td><td>${esc(row.bucket)}</td>
      ${[row.reported,row.expected,row.difference].map((v,n)=>'<td class="number">'+(n===0 && row.bounds ? esc(row.bounds.label) : measure(row.metric,v,n===2))+'</td>').join("")}
      <td>${badge(row.status)}<small>${esc(plain(row.outcome || (row.status === "通过" && row.reason) || ""))}</small></td><td>${badge(row.severity)}</td><td>${evidence}${download}</td>
      ${row.missing ? "<td>核对配置</td>" : judgmentCell(row,index,interactive)}</tr>
      ${row.unit_warning || row.missing ? '<tr><td colspan="9" class="issue">'+esc(plain(row.unit_warning || row.reason))+'</td></tr>' : ""}`;
  }));
}

function renderMetricEvidence(metric, result) {
  const spec = definitions[metric];
  const version = spec.legacy ? "旧版记录未保存完整指标配置，名称和格式按可用信息还原。" :
    spec.version ? (spec.revision ? "定义 v" + spec.revision + " · " : "") + "计算规则版本 " + spec.version.slice(0,12) + " · 绝对允许误差 " + spec.tolerance.absolute +
      " · 相对允许误差 " + spec.tolerance.relative + " · 多大差额算重要 " + spec.materiality : "";
  const business = result.sql_checks?.business;
  const check = result.cloud_baseline;
  const findings = check?.findings?.length ?
    '<p class="issue">模型 SQL 与本地重算不一致。请核对已确认规则和模型 SQL，差异也可能来自模型实现。</p>' +
    "<p>以下数值来自首次检查，当时排除了 " + check.isolation.count + " 行。</p>" +
    table(["分组", "模型值", "本地按规则算出的值", "差额（模型 − 本地）"], check.findings.map(row =>
      cells([row.bucket, row.reported, row.expected, row.difference]))) +
    "<p>模型 SQL 指纹 <code>" + esc(check.sql_hash) + "</code></p>" : "";
  return '<article class="evidence-item"><h4>' + esc(labels[metric]) + "</h4>" +
    (business?.fingerprint ? "<p>业务 SQL 指纹 " + esc(business.fingerprint) + " · 原文仅存本机</p>" : "") +
    (version ? "<small>" + esc(version) + "</small>" : "") +
    (result.blocked ? '<p class="issue">' + esc(plain(result.blocked)) + "</p>" : "") +
    documentProof(result.evidence) +
    findings + detail("计算规则可复现性检查 · 模型 SQL 全文", check?.sql) + "</article>";
}

function bindFilters(rows) {
  const dashboard = bindDashboard();
  const metric = $("#filter-metric");
  const status = $("#filter-status");
  const severity = $("#filter-severity");
  const search = $("#filter-search");
  const order = $("#filter-order");
  let visible = [], page = 0;
  const body = $("#audit-rows");
  function draw() {
    const start = page * PAGE;
    body.innerHTML = detailTable(visible.slice(start,start+PAGE), true, start) + pager(page,visible.length);
  }
  function reset() { page = 0; refresh(); }
  let exporting = false;
  const exportButton = $("#export-excel");
  const issueCount = report.issues_total ?? report.issues?.length ?? 0;
  const issuesOnly = !report.conclusion.groups && issueCount > 0;
  if (issuesOnly) exportButton.textContent = "导出全部行级问题（" + issueCount + " 项）";
  body.addEventListener("change", event => {
    if (!event.target.matches("[data-trial]")) return;
    const detail = event.target.closest(".drill-row");
    const row = visible[Number(detail.previousElementSibling.querySelector("[data-proof]").dataset.proof)];
    row.selectedTrial = Number(event.target.value);
    detail.cells[0].innerHTML = groupProof(row);
    detail.querySelector("[data-trial]").focus({preventScroll:true});
  });
  $("#audit-rows").addEventListener("click", async (event) => {
    const download = event.target.closest("[data-group-export]");
    if (download) {
      const row = visible[Number(download.dataset.groupExport)], status = $("#export-status");
      if (!window.confirm(labels[row.metric] + " · " + row.bucket +
          " 将导出纳入行与排除行，包含订单号等业务字段。确认在本机 reports 目录生成 Excel？")) return;
      download.disabled = true;
      status.textContent = "正在核对并生成全量行明细…";
      try {
        const out = await api("/api/group-export", {run_id:report.id, metric:row.metric, bucket:row.bucket, candidate:row.selectedTrial || 0, confirm:true});
        status.textContent = "本组纳入 " + out.included + " 行，排除 " + out.excluded + " 行。" + (out.note || "") + "已保存至 " + out.path;
      } catch (error) {
        status.textContent = error.message;
      } finally {
        download.disabled = false;
        status.scrollIntoView({block:"nearest"});
      }
      return;
    }
    const proof = event.target.closest("[data-proof]");
    if (proof) {
      const parent = proof.closest("tr");
      const open = proof.getAttribute("aria-expanded") === "true";
      proof.setAttribute("aria-expanded", String(!open));
      if (open) parent.nextElementSibling.remove();
      else parent.insertAdjacentHTML("afterend", '<tr class="drill-row"><td colspan="9">' +
        groupProof(visible[Number(proof.dataset.proof)]) + '</td></tr>');
      return;
    }
    const next = event.target.closest("[data-page]");
    if (next && !next.closest(".group-proof")) {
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
        await api("/api/verdict", {run_id: run.id, metric: row.metric, bucket: row.bucket,
          verdict: $("#verdict-choice").value, note: $("#verdict-note").value});
        const currentRun = await loadReport(run.id);
        const updated = currentRun.metrics[row.metric].rows.find(item=>item.bucket===row.bucket);
        run.metrics = currentRun.metrics;
        run.conclusion = currentRun.conclusion;
        row.judgment = updated.judgment;
        row.retest = updated.retest;
        dialog.close();
        if (run === report) {
          const scroll = body.querySelector(".table-scroll")?.scrollTop || 0;
          refresh();
          $("#audit-conclusion").outerHTML = conclusionCard(run);
          $("#recommendations").outerHTML = recommendations(run);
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
    const match = row => {
      switch (status.value) {
        case "": return true;
        case "issues": return row.status !== "通过";
        case "pending": return !closed(row) && (row.status !== "通过" || row.retest);
        case "closed": return closed(row);
        case "retest": return !!row.retest;
        default: return row.status === status.value;
      }
    };
    visible = rows.filter(row => (!metric.value || row.metric === metric.value) &&
      (!severity.value || row.severity === severity.value) && match(row) &&
      (!term || [row.bucket,...row.cells].some(v=>v.toLowerCase().includes(term))));
    if (order.value !== "priority") {
      const direction = order.value === "ascending" ? 1 : -1;
      visible.sort((a,b)=>a.rank-b.rank || Number(a.difference==null)-Number(b.difference==null) ||
        direction*(Math.abs(a.difference)-Math.abs(b.difference)));
    }
    const count = visible.filter(row=>!row.missing).length;
    $("#filter-count").textContent = "显示 " + count + " / " + report.conclusion.groups + " 组" +
      (visible.length > count ? "，另有 " + (visible.length-count) + " 项未完成" : "");
    draw();
    dashboard.update(visible);
    exportButton.disabled = exporting || (!count && !issuesOnly);
  }
  function resetFilters(key = "") {
    metric.value = key;
    status.value = severity.value = search.value = "";
    order.value = "priority";
    reset();
  }
  for (const el of [metric,status,order]) el.onchange = reset;
  severity.onchange = () => {
    if (severity.value === "正常" && status.value === "issues") status.value = "";
    reset();
  };
  search.oninput = reset;
  $("#results").onclick = event => {
    const button = event.target.closest("[data-cause]");
    if (!button) return;
    resetFilters(button.dataset.cause);
    search.value = button.dataset.bucket;
    reset();
    const index = visible.findIndex(r=>r.bucket === button.dataset.bucket);
    page = Math.floor(index / PAGE);
    draw();
    $("#group-list").open = true;
    const proof = body.querySelector('[data-proof="' + index + '"]');
    proof.click();
    proof.focus({preventScroll:true});
    proof.closest("tr").scrollIntoView({block:"start"});
  };
  $("#clear-filters").onclick = () => resetFilters();
  for (const button of document.querySelectorAll("[data-focus]")) button.onclick = () => {
    resetFilters(button.dataset.focus);
    $("#group-list").open = true;
    $("#audit-detail-heading").focus();
    $("#group-list").scrollIntoView({block:"start"});
  };
  exportButton.addEventListener("click", async () => {
    const id = report.id;
    const selection = visible.filter(row=>!row.missing).map((row) => [row.metric, row.bucket]);
    const message = $("#export-status");
    exporting = true;
    exportButton.disabled = true;
    message.textContent = "";
    try {
      const consent = await confirmReport(id, "xlsx", selection);
      if (!consent) return;
      const response = await fetch("/api/export", {method: "POST", headers: {"Content-Type": "application/json","X-Audit-Confirmed":consent.stamp},
        body: JSON.stringify({run_id: id, selection})});
      if (!response.ok) throw new Error((await response.json()).error);
      downloadBlob(await response.blob(), "稽核筛查结果-" + id + ".xlsx");
      message.textContent = issuesOnly ? "已导出 " + issueCount + " 项行级问题" : "已导出 " + selection.length + " 组";
    } catch (error) {
      message.textContent = error.message;
    } finally {
      exporting = false;
      exportButton.disabled = !issuesOnly && !visible.some(row=>!row.missing);
    }
  });
  refresh();
  body.printRows = () => { body.innerHTML = detailTable(rows, false); };
  body.restoreRows = draw;
}

function conclusionCard(result, interactive = true) {
  const c = result.conclusion;
  const tone = c.status === "数值通过" ? (c.review_notes?.length ? "warn" : "ok") : c.status === "存在偏差" ? "warn" : "block";
  const stats = [["对得上",c.passed],["对不上",c.deviations],["算不了",c.stopped]];
  return `<section class="report-section verdict ${tone}" id="audit-conclusion">
    <div class="decision"><h2>一、管理层摘要</h2>
      <div class="totals">${stats.map(([name,value])=>`<div><small>${name}</small><b>${value} 组</b></div>`).join("")}</div></div>
    <p>${result.demo ? "示例数据 · " : ""}${result.mode === "excel" ? "" : "非生产核验 · "}共 ${c.groups} 组，对得上占 ${esc(c.rate)}。
      ${c.blocked.length ? "另有 " + c.blocked.length + " 项指标未完成，未计入组数。" : ""}</p>
    ${c.highlights.length ? `<h3>Top 3 偏差</h3><small>${esc(plain(c.ranking))}</small>
      <div class="causes">${c.highlights.map(h=>`<article class="cause">
        <h3>${esc(h.label)} · ${esc(h.bucket)}</h3>
        <strong>${esc(h.direction)} ${esc(h.delta)}</strong>
        <p>可能原因 · ${esc(plain(h.cause))}</p>
        ${h.verdict ? "<small>人工标注 · "+esc(h.verdict)+"</small>" : ""}
        <p>${esc(plain(h.advice))}</p>
        ${interactive ? `<button type="button" class="link-button" data-cause="${esc(h.key)}" data-bucket="${esc(h.bucket)}">查看这组证据 →</button>` : ""}
      </article>`).join("")}</div>` : "<p>无可列示的数值偏差。</p>"}
    <p><b>建议动作</b>　${esc(plain(c.actions[0]))}</p></section>`;
}

function recommendations(result) {
  const c = result.conclusion;
  const limits = [];
  const conflicts = Object.values(result.metrics).filter(m=>m.document_issues?.some(issue=>issue.state !== "未识别") ||
    Object.values(m.sql_checks || {}).some(sql=>sql.error || sql.rule?.different || sql.report?.different));
  if (conflicts.length) limits.push(conflicts.length + " 项指标需核对计算规则或 SQL");
  if (result.mode !== "excel") limits.push("非业务报表来源，未核验生产报表");
  if (c.blocked.length) limits.push(c.blocked.length + " 项指标未完成");
  if (result.isolation?.count) limits.push("排除 " + result.isolation.count + " 行，仅覆盖保留行");
  if (result.gaps?.length) limits.push(result.gaps.length + " 项计算规则无文档依据");
  if (result.mode === "excel" && c.missing_sql.length) limits.push(c.missing_sql.length + " 项指标未核验业务 SQL");
  if (c.awaiting) limits.push(c.awaiting + " 组待复验");
  if (result.unverifiable?.length) limits.push(result.unverifiable.length + " 项无法复验");
  if (result.period?.excluded?.length || result.period?.excluded_report?.length) limits.push("部分月份已排除");
  if (c.policies.length) limits.push("应用了明细排除规则");
  return `<section id="recommendations" class="report-section"><h2>四、建议与局限</h2>
    <ol>${c.actions.map(a=>"<li>"+esc(plain(a))+"</li>").join("")}</ol>
    <p>${esc(plain(c.scope))}</p>
    <p class="limits">${esc(c.snapshot)}</p>
    ${c.refund_warning ? '<p class="issue">'+esc(c.refund_warning)+'</p>' : ""}
    ${(c.review_notes || []).map(note=>'<p class="issue">需核对 · '+esc(plain(note))+'</p>').join("")}
    ${limits.length ? '<p class="limits">'+esc(limits.join("　·　"))+'</p>' : ""}</section>`;
}

function findings(result, interactive) {
  const c = result.conclusion;
  const factors = c.highlights.map(({key, label, bucket})=>{
    const analysis = c.analysis[key][bucket];
    return analysis.factors || analysis.dimensions ? `<h4>${esc(label)} · ${esc(bucket)}</h4>
      ${groupAnalysis({metric:key,analysis},true)}` : "";
  }).join("");
  const hasSQL = Object.values(result.metrics).some(m=>m.sql_checks?.business);
  const items = result.conclusion.metrics.map(m => {
    const name = interactive ? `<button type="button" class="link-button" data-focus="${esc(m.key)}">${esc(m.label)}</button>` : esc(m.label);
    const business = result.metrics[m.key].sql_checks?.business;
    const sql = !business ? "未提供" : business.error ? "未完成" :
      business.rule.different || business.report?.different ? "有差异" : "结果一致";
    return `<tr><td>${name}</td><td>${m.passed}</td><td>${m.deviations}</td>
      <td>${m.reason ? badge("未完成") : m.blocked}</td><td>${esc(m.peak || "—")}</td>
      <td class="number">${esc(m.delta)}</td>${hasSQL ? "<td>"+esc(sql)+"</td>" : ""}</tr>`;
  });
  return `<h2>二、关键发现</h2>${interactive ? dashboardPanel() : ""}<details class="report-extra metric-summary" open>
    <summary>指标结果 · 重要偏差 ${c.important} 组 · 提示 ${c.notices} 组</summary><small>${result.baseline_info?.standard ? "差额 = 距最近边界的距离" : "差额 = 报表上的值 − 按规则算出的值"}</small>
    ${table(["指标","对得上","对不上","算不了","最大偏差组","该组差额",...(hasSQL ? ["业务 SQL"] : [])],items)}
    ${factors}
    ${result.conclusion.blocked.map(reason=>'<p class="issue">'+esc(plain(reason))+'</p>').join("")}</details>`;
}

function filterBar(rows) {
  const statuses = [...new Set(rows.map(r=>r.status))];
  return `<div id="audit-filters" class="audit-filters">
    <label>指标<select id="filter-metric">${option("","全部指标")}${Object.entries(labels).map(([k,v])=>option(k,v)).join("")}</select></label>
    <label>范围<select id="filter-status">${option("","全部分组")}${option("issues","全部异常")}
      ${option("pending","待处理")}${option("closed","已复验或误报")}${option("retest","复验记录")}
      ${statuses.map(v=>option(v,plain(v))).join("")}</select></label>
    <label>级别<select id="filter-severity">${option("","全部级别")}${["阻断","重要","提示","正常"].map(v=>option(v,plain(v))).join("")}</select></label>
    <label>查找分组<input id="filter-search" type="search" placeholder="月份、品类或单元格"></label>
    <label>排序<select id="filter-order">${option("priority","处理优先级")}${option("descending","指标内差额绝对值 ↓")}${option("ascending","指标内差额绝对值 ↑")}</select></label>
    <button type="button" id="clear-filters">重置</button></div>
    <div class="filter-meta"><span id="filter-count"></span><span>点击证据查看位置、线索与可用明细</span></div>
    <p id="export-status" role="status"></p><div id="audit-rows"></div>`;
}

function reviewOverview(result) {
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
  const examples = chosen.flatMap((key) => (result.metrics[key].sql_checks?.business?.examples || [])
    .map((sample) => cells([labels[key], sample.bucket, measure(key,sample.reported), measure(key,sample.sql), measure(key,sample.expected),
      plain(sample.rule_check), plain(sample.report_check)])));
  return '<section class="overview"><h3>文档与 SQL 核验</h3>' +
    (docs.length ? "<details><summary>文档核对 · 未识别 " + missing.length + " 项</summary>" +
      table(["指标", "字段", "状态", "本次取值", "原文依据或待核实项"], docs) + "</details>" +
      (missing.length ? '<p class="mapping-note">未识别字段　' + esc(missing.join("、")) + "</p>" : "") : "") +
    (checks.length ? '<div class="check-list">' + checks.map((c) => '<p><strong>' +
      esc(labels[c.metric]) + " · " + esc(plain(c.category)) + "</strong>" + esc(plain(c.message)) + "</p>").join("") + "</div>" : "") +
    (examples.length ? '<details><summary>查看业务 SQL 差异样例（每项最多 20 组）</summary>' +
      table(["指标", "分组", "报表", "业务 SQL", "按规则算出的值", "SQL 对计算规则", "SQL 对报表"], examples) + "</details>" : "") +
    (changes.length ? '<h3>计算规则变更 · ' + changes.length + ' 项</h3>' +
      table(["指标", "上次运行", "变更前 → 变更后"], changes.map((c) =>
        cells([labels[c.metric], "#" + c.baseline_id, plain(c.description)]))) : "") + "</section>";
}

function runContext(result,interactive) {
  const gaps = result.gaps || [];
  const times = result.timing || {};
  const state = result.state_mapping;
  return (result.unverifiable || []).map(g=>'<p class="issue">无法复验 · ' +
    (interactive ? '<a href="/#run-' + Number(g.original) + '" target="_blank" rel="noopener">原报告 #' + Number(g.original) + "</a>" : "原报告 #" + Number(g.original)) +
    " · " + esc(labels[g.metric] + " · " + g.bucket + " · " + plain(g.reason)) + "</p>").join("") +
    (result.quality?.date_formats || []).map(d => "<p>" + esc(d.label) + "</p>").join("") +
    Object.entries(result.formats || {}).filter(([,opts]) => opts.decimal || opts.date_order).map(([k,opts])=>"<p>" + esc(k + " 表 · " +
      [opts.decimal==="comma"?"逗号小数":opts.decimal?"点号小数":"",opts.date_order==="mdy"?"月日年":opts.date_order?"日月年":""].filter(Boolean).join(" · ")) + "</p>").join("") +
    (state?.mapping ? '<details class="report-extra"><summary>订单状态映射 · ' + esc(state.version.slice(0,12)) + "</summary>" +
      table(["原值","规范值"],Object.entries(state.mapping).map(cells)) +
      table(["映射前","行数"],Object.entries(state.before).map(cells)) +
      table(["映射后","行数"],Object.entries(state.after).map(cells)) + "</details>" : "") +
    (gaps.length ? '<p class="issue evidence-notice">本次有 ' + gaps.length + " 项计算规则无文档依据，" +
      (result.strict_evidence ? "相关指标算不了。" : "已逐项确认，确认来源见下表。") + "</p>" +
      table(["指标", "字段", "本次取值", "取值来源", "确认来源", "文档状态"], gaps.map(g =>
        cells([labels[g.metric], g.label, fields[g.field]?.options?.[String(g.value)] ?? (Array.isArray(g.value) ? g.value.join("、") : g.value),
          g.source, result.strict_evidence ? "未确认" : g.source === "历史确认" ? "沿用历史确认" : "本次确认", g.state]))) : "") +
    '<details class="report-extra"><summary>单位与业务时点</summary>' +
    table(["指标","单位","依据"], Object.values(definitions).map(d=>cells([d.label,d.unit,plain(d.unit_source)]))) +
    table(["数据快照","退款截止","状态时点","时区"], [cells([times.snapshot,times.refund,times.status,times.timezone].map(v=>v || "未提供"))]) +
    "</details>";
}

function baselineTable(result) {
  const groupRows = Object.entries(result.group_baselines || {}).flatMap(([metric, groups]) =>
    Object.entries(groups).map(([bucket, item]) => cells([labels[metric], bucket, plain(item.source), item.version?.slice(0,12),
      item.bounds?.label || measure(metric,item.reported), plain(item.reason) || "可比"])));
  return baselineSource(result.provenance) + baselineSummary(result.baseline_info, labels) +
    table(["指标","分组","来源","标准值版本",standardLabel(result.baseline_info?.standard),"可比性"], groupRows);
}

function trialTable(result) {
  const trials = Object.entries(result.metrics).flatMap(([metric, m]) => (m.trials || []).map(t =>
    cells([labels[metric], plain(t.title), t.skipped ? "未试算" : t.state, t.matched.join("、") || "—",
      t.regressions?.length, Object.entries(t.residuals || {}).map(([b,n])=>b + " " + (n == null ? "缺组" : measure(metric,n,true))).join("、"),
      plain(t.skipped) || Object.entries(t.reductions).map(([bucket,n]) => bucket + " " + measure(metric,n,true)).join("、") || "无可比差额"])));
  return trials.length ? table(["指标","候选","证据","命中分组","试算后新增不符组数","剩余差额","各组绝对差额缩小量或未试算原因"],trials) : "";
}

function historyChanges(result) {
  const partial = result.uncompared.length > 0;
  const drift = result.drift.length
    ? table(["指标", "分组或变更", "标准值编号", "标准值状态或指纹", "当前状态或指纹", "上次按规则算出的值", "当前按规则算出的值", "标准值", "当前报表上的值", "标准值差值", "当前差值"],
      result.drift.map((row) => cells([labels[row.metric], row.bucket, row.baseline_id ?? result.baseline,
        plain(row.before), plain(row.after), measure(row.metric,row.before_expected), measure(row.metric,row.after_expected),
        measure(row.metric,row.before_reported), measure(row.metric,row.after_reported), measure(row.metric,row.before_delta,true), measure(row.metric,row.after_delta,true)])))
    : "<p>" + (!result.baseline && !result.baseline_info ? "找到可比的历史运行后将显示漂移。" :
      partial ? "部分结果缺少可比标准值，已比较的分组没有变化。" : "可对比的校验结果没有变化。") + "</p>";
  const skipped = partial ? '<p class="mapping-note">未进入漂移比较 · ' +
    esc(result.uncompared.map((metric) => {
      const groups = result.uncompared_groups?.[metric];
      return labels[metric] + (groups?.length ? "（" + groups.length + " 组）" : "");
    }).join("、")) + "</p>" : "";
  return skipped + drift;
}

// Export the same self-contained copy handler with the offline HTML.
async function copyReportCode(event) {
  const button = event.target.closest("[data-copy-code]");
  if (!button) return;
  const code = button.parentElement.querySelector("code");
  try {
    await navigator.clipboard.writeText(code.textContent);
    button.textContent = "已复制";
  } catch {
    const range = document.createRange();
    range.selectNodeContents(code);
    const selection = window.getSelection();
    selection.removeAllRanges();
    selection.addRange(range);
    button.textContent = "已选中，请手动复制";
  }
}
document.addEventListener("click", copyReportCode);

function reproductionPanel(result) {
  const block = (label, text) => `<div class="report-code"><button type="button" data-copy-code>复制${label}</button>
    <pre><code>${esc(text)}</code></pre></div>`;
  const replay = result.replay;
  return `<details class="report-extra" id="report-sql"><summary>可复现 SQL</summary>
    <p>只读展示本次保存的查询。指纹使用 audit.fingerprint，对 SQL 的 JSON 字符串按 UTF-8 计算 SHA-256。</p>
    ${result.conclusion.queries.map(q=>`<h4>${esc(q.label)} · ${esc(q.title)}</h4>
      ${q.sql ? "<small>指纹 "+esc(q.fingerprint)+"</small>"+block(" SQL",q.sql) : ""}`).join("")}
    ${replay ? "<h4>清洗与映射脚本</h4>" + (replay.script ? block("脚本",replay.script) : esc(replay.reason)) :
      "<p>确认导出后，报告将附上本次清洗与映射脚本。旧记录缺少来源信息时无法生成脚本。</p>"}</details>`;
}

function reportExtras(result, rows, interactive) {
  const c = result.conclusion;
  const issueCount = result.issues_total ?? result.issues?.length ?? 0;
  const risks = result.risks.map(r => `<p>${esc(plain(r.title))} · ${esc(plain(r.scope || r.count + " 处"))}</p>${detail("定位 SQL",r.sql)}`).join("");
  const series = Object.keys(labels).map(key=>({key,series:rows.filter(r=>r.metric===key && !r.missing)
    .sort((a,b)=>a.bucket.localeCompare(b.bucket))})).filter(m=>m.series.length>1 &&
      m.series.every(r=>/^\d{4}-\d{2}$/.test(r.bucket)) && m.series.some(r=>r.reported!=null || r.expected!=null));
  const trends = series.map(item=>`<h4>${esc(labels[item.key])}</h4>${trend(item)}`).join("");
  const context = `<p>${esc(c.period)}</p>${c.policies.map(p=>"<p>"+esc(p)+"</p>").join("")}
    <p>${esc(plain(c.retest))}</p>${runContext(result,interactive)}`;
  const proofs = table(["指标","证据","涉及分组","说明"],result.proofs.map(p=>
    cells([labels[p.metric],p.state,p.buckets.join("、"),plain(p.title+"。"+p.note)])));
  const trialCount = Object.values(result.metrics).reduce((n,m)=>n+(m.trials?.length || 0),0);
  const diagnostic = (result.diagnostic_tables || []).map(t =>
    `<details class="report-extra"><summary>${esc(plain(t.title))} · ${t.rows.length} 条</summary>
      <p>${esc(plain(t.note))}${t.title === "隔离影响" ? "为对照保留全部行的结果，工作台会额外重算一次，校验耗时会增加。" : ""}</p>${t.rows.length ? table(t.headers.map(plain),t.rows.map(values => cells([...values.slice(0,-1), plain(values.at(-1))]))) : ""}</details>`).join("");
  return reproductionPanel(result) + diagnostic + `<details class="report-extra"><summary>覆盖范围与计算规则依据</summary>${context}
      ${reviewOverview(result)}${Object.keys(labels).map(key=>renderMetricEvidence(key,result.metrics[key])).join("")}</details>
    <details class="report-extra"><summary>数据质量与源表风险 · 行级问题 ${issueCount} 项 · 风险 ${result.risks.length} 类 · 导入警告 ${result.quality?.warnings?.length || 0} 项</summary>
      ${issueSummary(result, issueCount)}${qualityPanel(result.quality)}${risks}</details>
    <details class="report-extra"><summary>标准值与历史变化 · 漂移 ${result.drift.length} 条 · 未完全比较 ${result.uncompared.length} 项指标</summary>
      ${historyChanges(result)}${baselineTable(result)}</details>
    ${result.proofs.length || trialCount ? `<details class="report-extra"><summary>偏差证据与可能原因试算 · ${trialCount} 条候选</summary>
      <p>可复现仅表示数值吻合。更改规则前请核对业务 SQL 和试算后新增不符组数。</p>${trialTable(result)}${result.proofs.length ? proofs : ""}</details>` : ""}
    ${trends ? '<details class="report-extra"><summary>月度核对趋势</summary>'+trends+'</details>' : ""}`;
}

function reportHeading(result, interactive) {
  const months = result.months || [];
  const period = months.length > 2 && months.every((v,i)=>!i ||
    Date.parse(v+"-01")-Date.parse(months[i-1]+"-01")<=32*86400000)
    ? months[0]+" 至 "+months.at(-1) : months.join("、");
  return `<div class="section-title report-header"><div><h2>稽核报告 #${result.id} · ${esc(period || "期间未记录")}</h2>
    <p>${esc(result.baseline_info?.standard ? plain(result.baseline_info.source) + " · " + standardLabel(result.baseline_info.standard) + " · " + plain(result.baseline_info.version_note) :
      result.mode==="excel" ? "业务方报表" : modes[result.mode] || "旧版记录")}</p>
    <p>${esc(result.name)} · ${esc(localTime(result.created))} · ${esc(plain(result.engine))}</p></div>
    ${interactive ? `<div class="report-actions">
      ${result.demo ? '<button id="clear-demo" type="button">清除此示例记录</button>' : ''}
      <details><summary>标准值工具</summary><div><button id="export-computed" ${result.cloud_origin ? "" : "hidden"}>导出检查结果 Excel</button>
      <button id="freeze">冻结为标准值快照</button>${promptDetails(result.prompt)}</div></details>
      <button type="button" class="md-export">导出 Markdown</button>
      <button id="download">导出 HTML</button></div>` : "<p>全量报告 · 不受页面筛选影响</p>"}</div>`;
}

function isolationLabel(run) {
  const count = run.isolation?.count || 0;
  return count ? "排除 " + count + " 行" : "未排除行";
}

function comparisonTable(matrix, choices) {
  const headers = matrix.ids.map((id, i) => {
    const run = choices.get(id), conditions = run.isolation.conditions || [];
    const title = (i === 0 ? "参照 " : "") + "#" + id + " · " + isolationLabel(run);
    if (!conditions.length) return title;
    const short = conditions[0].split(" · ").slice(3).join(" · ");
    return title + " · " + short + (conditions.length > 1 ? " 等 " + conditions.length + " 项" : "");
  });
  function cell(value) {
    if (value.expected === undefined) return '<td class="compare-missing">' + esc(plain(value.status)) + '</td>';
    const change = value.change ? ' <strong>（' + esc(value.change) + '）</strong>' : '';
    const tone = value.gap?.startsWith("缩小") ? "better" : value.gap?.startsWith("扩大") ? "worse" : "";
    const gap = value.gap ? ' <strong class="' + tone + '">（' + esc(value.gap) + '）</strong>' : '';
    const reason = value.reason ? '<small>' + esc(plain(value.reason)) + '，不计算变化</small>' : '';
    return '<td><div>重算 ' + esc(value.expected) + change + '</div><div>' + (value.bounds ? '边界 ' + esc(value.bounds) : '报表 ' + esc(value.reported)) +
      '</div><div>' + (value.bounds ? '边界距离 ' : '偏差 ') + esc(value.difference) + gap + '</div>' + badge(value.status) + reason + '</td>';
  }
  return table(["指标 / 分组", ...headers], matrix.rows.map(row =>
    '<tr><td><b>' + esc(row.label) + '</b><small>' + esc(row.bucket) + '</small></td>' +
    row.values.map(cell).join("") + '</tr>'));
}

async function bindRunComparison(result) {
  const panel = $("#run-compare");
  if (!panel) return;
  const content = panel.querySelector(".compare-content");
  try {
    const history = await api("/api/history");
    const matches = history.filter(r => r.mode === "excel" && r.comparison_key === result.comparison_key);
    const changed = history.some(r => r.mode === "excel" && r.name === result.name && r.comparison_key !== result.comparison_key);
    const notice = changed ? "同名文件的其他版本已排除。" : "";
    panel.querySelector("summary").textContent = "同文件多次对比 · 历史共 " + matches.length + " 次";
    if (matches.length < 2) {
      content.textContent = notice + "更改排除条件后再次运行校验，即可在这里勾选同名且内容一致的文件记录。";
      return;
    }
    const choices = new Map(matches.map(r => [r.id, r]));
    content.innerHTML = notice + '<div class="compare-choices" role="group" aria-label="选择要对比的运行">' +
      matches.map(r => {
        const period = r.months.join("、");
        const conditions = (r.isolation.conditions || []).join("；");
        return '<label><input type="checkbox" value="' + r.id + '"' + (r.id === result.id ? ' checked' : '') +
          '><b>#' + r.id + (r.id === result.id ? ' 当前' : '') + '</b><span>' + esc(localTime(r.created)) +
          '</span><span>' + esc(period) + '</span><span>' + esc(isolationLabel(r)) +
          (conditions ? ' · ' + esc(conditions) : '') + '</span></label>';
      }).join("") + '</div><p role="status"></p><div class="compare-matrix"></div>';
    const summary = content.querySelector("p"), target = content.querySelector(".compare-matrix");
    let request = 0;
    async function update() {
      const current = ++request;
      const run_ids = [...content.querySelectorAll("input:checked")].map(box => Number(box.value));
      target.replaceChildren();
      if (run_ids.length < 2) {
        summary.textContent = "已选 " + run_ids.length + " 次，勾选至少两次即可并排对比。";
        return;
      }
      summary.textContent = "正在对比 " + run_ids.length + " 次运行…";
      try {
        const matrix = await api("/api/history/compare", {run_ids});
        if (request !== current) return;
        summary.textContent = "已选 " + run_ids.length + " 次，以 #" + matrix.ids[0] +
          " 为参照（优先最早的未排除行记录）。期望值按报表减重算比较。区间或阈值显示到最近边界的距离。";
        target.innerHTML = comparisonTable(matrix, choices);
      } catch (error) {
        if (request === current) summary.textContent = error.message;
      }
    }
    content.addEventListener("change", update);
    update();
  } catch (error) {
    panel.querySelector("summary").textContent = "同文件多次对比 · 历史读取失败";
    content.textContent = error.message;
  }
}

function showReport(result, initial = false) {
  $("#metric-dashboard")?.dispose();
  report = result;
  definitions = Object.fromEntries(result.metric_snapshot.map(item=>[item.key,item]));
  labels = Object.fromEntries(result.metric_snapshot.map(item=>[item.key,item.label]));
  $("#empty").hidden = true;
  const root = $("#results"), rows = auditRows(result);
  const limited = Object.values(result.metrics).some(m=>m.drilldown_limited);
  const body = `<summary id="audit-detail-heading" tabindex="0">对账明细</summary><div class="report-detail-title">
    <button id="export-excel" type="button">导出筛选 Excel</button></div>
    ${limited ? '<p class="issue">查看明细行已达上限，部分分组未附明细。</p>' : ""}${filterBar(rows)}`;
  root.innerHTML = reportHeading(result,true) + conclusionCard(result) + findings(result,true) +
    (result.mode === "excel" && result.comparison_key ?
      '<details id="run-compare" class="report-extra"><summary>同文件多次对比</summary><div class="compare-content">正在读取本次记录…</div></details>' : "") +
    '<h2>三、证据明细</h2><details class="report-extra" id="group-list" open>'+body+'</details>' +
    reportExtras(result,rows,true) + recommendations(result) + '<div id="accepted-review"></div>' + agentPanel();
  workspaceState(true);
  bindFilters(rows);
  bindRunComparison(result);
  bindAgent(result.id);
  $("#export-computed").onclick = async e => {
    if (!confirm("将导出报告 #" + result.id + " 的计算规则可复现性检查结果。该文件不能作为独立业务证据。")) return;
    const button = e.currentTarget;
    button.disabled = true;
    try {
      const out = await api("/api/baselines/export", {run_id:result.id});
      window.prompt("已导出检查结果，可复制文件路径。", out.path);
    } catch (err) { window.alert(err.message); }
    finally { button.disabled = false; }
  };
  $("#freeze").onclick = () => openFreeze(result);
  if (result.demo) {
    $("#freeze").hidden = true;
    $("#clear-demo").onclick = async () => {
      try {
        await api("/api/demo/clear",{run_id:result.id});
        if (report === result) {
          report = null;
          $("#metric-dashboard").dispose();
          root.replaceChildren();
          workspaceState(false);
          $("#empty").hidden = !!imported;
        }
        await refreshHistory();
      } catch(error) { window.alert(error.message); }
    };
  }
  $(".md-export").onclick = async event => {
    const button = event.currentTarget;
    button.disabled = true;
    try {
      const consent = await confirmReport(result.id, "markdown");
      if (!consent) return;
      const response = await fetch("/api/markdown/"+result.id,{headers:{"X-Audit-Confirmed":consent.stamp}});
      if (!response.ok) throw new Error((await response.json()).error);
      downloadBlob(await response.blob(),"audit-"+result.id+".md");
    } catch(error) { window.alert(error.message); }
    finally { button.disabled = false; }
  };
  $("#download").addEventListener("click", downloadReport);
  if (!initial) root.scrollIntoView({block: "start"});
}

function acceptedReview(review) {
  const approved = (review.items || []).filter(item=>["采纳","修改后采纳"].includes(item.review?.decision));
  return approved.length ? '<section class="report-section"><h3>AI 建议（人工采纳）</h3>' +
    table(["指标","复核结论"],approved.map(item=>cells([labels[item.metric],item.review.final_assessment])))+"</section>" : "";
}
function readingReport(result, review) {
  const rows = auditRows(result);
  const content = document.createElement("section");
  content.id = "results";
  content.innerHTML = reportHeading(result,false) + conclusionCard(result,false) + findings(result,false) +
    (result.monthly && Object.keys(result.monthly.metrics).length ? '<section class="report-section">'+monthlyTable(result,rows)+'</section>' : "") +
    '<h2>三、证据明细</h2><details class="report-extra" open><summary>全部对账明细</summary>' + detailTable(rows,false) + "</details>" +
    reportExtras(result,rows,false) + recommendations(result) + acceptedReview(review);
  layoutTables(content);
  return content.outerHTML;
}

async function downloadReport() {
  const opened = report, button = $("#download");
  button.disabled = true;
  try {
    const consent = await confirmReport(opened.id, "html");
    if (!consent) return;
    const [response,confirmed] = await Promise.all([fetch("/style.css"),fetch("/api/export", {
      method:"POST", headers:{"Content-Type":"application/json","X-Audit-Confirmed":consent.stamp},
      body:JSON.stringify({run_id:opened.id,kind:"html"})
    })]);
    const data = await confirmed.json();
    if (!confirmed.ok) throw new Error(plain(data.error));
    if (!response.ok) throw new Error("无法读取样式。");
    const css = await response.text();
    if (report !== opened) return;
    const html = `<!doctype html><html lang="zh-CN"><meta charset="utf-8"><meta name="viewport" content="width=device-width">
      <title>稽核报告 #${opened.id}</title><style>${css}</style><main>${readingReport(data.report,data.review)}</main>
      <script>document.addEventListener("click", ${copyReportCode.toString()});</script></html>`;
    downloadText(html, "text/html;charset=utf-8", "指标稽核报告-" + opened.id + ".html");
  } catch (error) {
    window.alert("导出失败，" + error.message);
  } finally { button.disabled = false; }
}

function badge(value) {
  const tone = {"正常":"ok","通过":"ok","结果一致":"ok","未提供":"info","有差异":"warn","已修复":"ok","已确认原因":"ok","重要":"warn","提示":"notice",
    "数值偏差":"warn","待查":"notice","误报":"info","已识别":"ok","未识别":"notice","文档冲突":"block"}[value] || "block";
  return `<span class="badge ${tone}">${esc(plain(value))}</span>`;
}
function fmt(n, digits = 2) {
  return Number(n).toLocaleString("zh-CN", {maximumFractionDigits: digits});
}
function measure(metric, value, delta = false) {
  if (value == null || value === "" || !Number.isFinite(+value)) return value == null ? "—" : esc(value);
  const storedUnit = definitions[metric].unit;
  const percent = storedUnit === "%";
  const unit = percent ? (delta ? " 个百分点" : "%") :
    (storedUnit ? " " + esc(storedUnit) : "");
  const digits = percent ? 4 : definitions[metric].precision;
  const number = (percent ? value * 100 : Number(value)).toLocaleString("zh-CN", {
    minimumFractionDigits:digits, maximumFractionDigits:digits
  });
  return (delta && value > 0 ? "+" : "") + number + unit;
}
function plot(item) {
  const {series, key} = item;
  const valid = value => value != null && Number.isFinite(+value);
  const values = series.flatMap(r => [r.reported, r.expected]).filter(valid).map(Number);
  if (!values.length || series.length < 2) return "";
  const lo = Math.min(...values), hi = Math.max(...values);
  const w = 620;
  const l = 79, top = 15, bottom = 150;
  const x = i => l + i * (w-l-32) / (series.length-1);
  const y = n => top + (bottom-top)*(hi === lo ? .5 : (hi-n)/(hi-lo));
  let grid = "", area = "", points = "", lines = "";
  for (let i = 0; i <= (hi === lo ? 0 : 3); i++) {
    const n = hi - (hi-lo)*i/3;
    const tick = definitions[key].unit === "%" ? fmt(n*100,2) + "%" :
      Math.abs(n) >= 10000 ? fmt(n/10000,2) + "万" : fmt(n,2);
    grid += `<path d="M${l} ${y(n)}H${w-26}"/><text x="${l-10}" y="${y(n)+4}" text-anchor="end">${tick}</text>`;
  }
  const connected = i => i > 0 && Date.parse(series[i].bucket+"-01") - Date.parse(series[i-1].bucket+"-01") < 32*86400000;
  series.forEach((r,i) => {
    const prev = series[i-1];
    if (connected(i) && [prev.reported,prev.expected,r.reported,r.expected].every(valid)) {
      area += `M${x(i-1)} ${y(prev.reported)}L${x(i)} ${y(r.reported)}V${y(r.expected)}L${x(i-1)} ${y(prev.expected)}Z`;
    }
    if ((i === series.length-1 || (i % Math.ceil(series.length/7) === 0 && i < series.length - Math.ceil(series.length/7)))) {
      grid += `<text x="${x(i)}" y="177" text-anchor="middle">${r.bucket.slice(2).replace("-","/")}</text>`;
    }
  });
  for (const prop of ["reported","expected"]) {
    let path = "";
    series.forEach((r,i) => {
      if (!valid(r[prop])) return;
      path += (connected(i) && valid(series[i-1][prop]) ? "L" : "M") + x(i) + " " + y(r[prop]);
      if (series.length <= 36) points += `<circle class="${prop}" cx="${x(i)}" cy="${y(r[prop])}" r="3.6"><title>${r.bucket} · ${prop === "reported" ? "报表" : "重算"} ${measure(key,r[prop])}</title></circle>`;
    });
    lines += `<path class="${prop}" d="${path}"/>`;
  }
  return `<svg class="lineplot" viewBox="0 0 620 186" role="img" aria-label="月度报表与重算趋势，逐月数值见对账明细">
    <g class="grid">${grid}</g><path class="gap-fill" d="${area}"/>${lines}${points}</svg>`;
}
function trend(item) {
  const last = item.series.at(-1);
  return `<div class="legend"><span>报表上的值</span><span>按规则算出的值</span><small>${last.bucket}　${measure(item.key,last.reported)} / ${measure(item.key,last.expected)}</small></div>` + plot(item);
}
