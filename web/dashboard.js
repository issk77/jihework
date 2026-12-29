// 用本地 ECharts 绘制四张图（月度趋势、品类销量结构、偏差瀑布图、口径漂移热力图）及筛选联动。
"use strict";

// Only the current report owns charts. The detail table supplies its full filtered selection.
function dashboardPanel() {
  const panel = (id, title, choose = false) => `<article>
    <div class="chart-heading"><b>${title}</b>${choose ? '<select aria-label="' + title + '指标"></select>' : ""}</div>
    <div class="chart-surface" id="chart-${id}" role="img" aria-label="${title}"></div><p class="chart-note"></p>
  </article>`;
  return `<details class="report-extra" id="metric-dashboard" open><summary>指标看板</summary>
    <div class="dashboard-tools"><span role="status"></span>
      <button type="button" class="link-button">查看全部分组</button></div>
    <div class="dashboard-grid">${panel("trend","月度趋势",true)}${panel("units","品类销量结构")}
      ${panel("waterfall","偏差瀑布图",true)}${panel("heat","口径漂移热力图")}</div>
    <div id="monthly-comparison"></div></details>`;
}

function monthlyTable(run, selection) {
  const monthly = run.monthly;
  if (!monthly) return "";
  const records = selection.filter(r=>monthly.metrics[r.metric]?.[r.bucket])
    .sort((a,b)=>a.rank-b.rank || a.bucket.localeCompare(b.bucket));
  if (!records.length) return "<p>当前筛选没有可展示的月度分组。</p>";
  const lines = records.map(row=>{
    const change = monthly.metrics[row.metric][row.bucket];
    const hint = (change.level ? badge(change.level)+" " : "") + esc(change.signal);
    return "<tr><td>"+esc(labels[row.metric])+"</td><td>"+esc(row.bucket)+"</td><td>"+
      measure(row.metric,row.expected)+"</td><td>"+esc(change.mom)+"</td><td>"+esc(change.yoy)+"</td><td>"+hint+"</td></tr>";
  });
  return "<h3>月度变化与波动提示</h3>" +
    table(["指标","月份","重算值","环比","同比","统计波动"],lines) +
    '<p class="chart-note">'+esc(monthly.method)+"</p>";
}

function bindDashboard() {
  const root = $("#metric-dashboard");
  const charts = new Map();
  let selection = [];
  const finite = v => v != null && String(v).trim() !== "" && Number.isFinite(+v);
  const percent = key => definitions[key].unit === "%";
  const scale = (key, n) => Number(n) * (percent(key) ? 100 : 1);
  const unit = (key, delta) => percent(key) && delta ? "百分点" : definitions[key].unit || "";
  const number = (key,n) => fmt(n, percent(key) ? 4 : definitions[key].precision);
  const compare = (a,b) => a.bucket.localeCompare(b.bucket,"zh-CN");
  function release() {
    charts.forEach(chart => chart.dispose());
    charts.clear();
  }
  function draw() {
    if (!root.open || !root.clientWidth) return;
    $("#monthly-comparison").innerHTML = monthlyTable(report, selection);
    const rows = selection.filter(r => !r.bounds && ["通过","数值偏差"].includes(r.status) &&
      [r.expected,r.reported,r.difference].every(finite));
    const skipped = selection.length - rows.length;
    const status = $("#filter-status").selectedOptions[0].textContent;
    root.querySelector('[role="status"]').textContent = "随对账明细筛选 · " + status + " · 可绘制 " + rows.length + " 组" +
      (skipped ? " · " + skipped + " 组算不了或仅有边界，已略过" : "");
    const dark = document.documentElement.dataset.theme === "dark";
    const ink = dark ? "#c7cedd" : "#495366", line = dark ? "#333a4c" : "#e0e4eb";
    const teal = dark ? "#49c3db" : "#118ca3", purple = dark ? "#9995ff" : "#645fd9";
    const pink = dark ? "#ff81ac" : "#ce426c";
    const category = data => ({type:"category",data, axisTick:{show:false},axisLine:{lineStyle:{color:line}},
      axisLabel:{color:ink,hideOverlap:true,width:84,overflow:"truncate"}});
    const value = {type:"value",axisLabel:{color:ink},splitLine:{lineStyle:{color:line}}};
    const zoom = (n,vertical=false) => n <= (vertical ? 8 : 7) ? [] :
      [{type:"slider", ...(vertical ? {yAxisIndex:0,right:0,width:12} : {xAxisIndex:0,bottom:0,height:14}),
        startValue:0,endValue:vertical ? 7 : 6,showDetail:false,showDataShadow:false,brushSelect:false}];
    function plot(id, options, note) {
      const el = $("#chart-" + id);
      el.hidden = !options || !window.echarts;
      if (!options || !window.echarts) {
        charts.get(el)?.dispose();
        charts.delete(el);
        el.replaceChildren();
        el.nextElementSibling.textContent = !window.echarts ? "本地图表库未加载，请查看对账明细。" :
          !selection.length ? "没有符合筛选条件的分组。" : "当前筛选没有可对比的" + note + "。";
        return;
      }
      const chart = charts.get(el) || echarts.init(el);
      charts.set(el,chart);
      chart.setOption({
        animation:false, color:[teal,purple], textStyle:{color:ink,fontFamily:"Microsoft YaHei, sans-serif"},
        grid:{left:8,right:options.dataZoom?.[0]?.yAxisIndex === 0 ? 26 : 10,
          top:options.legend ? 40 : 16,bottom:options.dataZoom?.[0]?.xAxisIndex === 0 ? 30 : 8,containLabel:true},
        ...options,tooltip:{renderMode:"richText",confine:true,...options.tooltip}
      },true);
      el.nextElementSibling.textContent = note;
    }
    function choose(id,keys) {
      const select = $("#chart-" + id).parentElement.querySelector("select");
      const old = select.value;
      select.hidden = !keys.length;
      select.innerHTML = keys.map(key=>option(key,labels[key],key===old)).join("");
      return select.value;
    }
    const keys = Object.keys(definitions).filter(k=>rows.some(r=>r.metric===k));
    const monthly = choose("trend",keys.filter(k=>definitions[k].grain==="月份" || ["gmv","orders","conversion"].includes(k)));
    for (const [id,key] of [["trend",monthly],["units","units"]]) {
      const trend = id === "trend";
      const data = rows.filter(r=>r.metric===key).sort(trend ? compare : (a,b)=>b.expected-a.expected);
      if (!data.length) {
        plot(id,null,trend ? "月度数据" : "品类销量");
        continue;
      }
      const buckets = category(data.map(r=>r.bucket));
      plot(id,{
        legend:{top:0,textStyle:{color:ink}},tooltip:{trigger:"axis",valueFormatter:v=>number(key,v)+unit(key)},
        xAxis:trend ? buckets : value,yAxis:trend ? value : {...buckets,inverse:true},dataZoom:zoom(data.length,!trend),
        series:["expected","reported"].map((field,i)=>({
          name:i ? "报表值" : "重算值",type:trend ? "line" : "bar",barMaxWidth:16,
          symbol:i ? "diamond" : "circle",symbolSize:i ? 7 : 10,lineStyle:{type:i ? "dashed" : "solid"},
          data:data.map(r=>{
            const value = scale(key,r[field]);
            const change = report.monthly?.metrics[key]?.[r.bucket];
            return trend && !i && change?.level ?
              {value,symbol:"triangle",symbolSize:15,itemStyle:{color:pink},label:{show:true,position:"top",formatter:"提示",color:pink}} : value;
          })
        }))
      }, (trend ? (data.length===1 ? "仅一个月份，显示数据点" : "按月份排列") : "按重算销量从高到低排列") +
        " · 单位 " + unit(key));
    }

    // Draw each interval directly so a signed step can cross zero.
    const key = choose("waterfall",keys);
    const steps = rows.filter(r=>r.metric===key).sort(compare);
    if (steps.length) {
      let sum = 0;
      const data = steps.map((row,i)=>{
        const start = sum, change = scale(key,row.difference);
        sum += change;
        return [i,start,sum,change];
      });
      data.push([steps.length,0,sum,sum]);
      const names = [...steps.map(r=>r.bucket),"合计"];
      plot("waterfall",{
        xAxis:category(names), yAxis:value, dataZoom:zoom(data.length),
        tooltip:{formatter:({value:[i,,end,delta]})=>names[i]+"\n差额 "+number(key,delta)+"\n累计 "+number(key,end)},
        series:[{type:"custom",data,encode:{x:0,y:[1,2]},renderItem:(_,api)=>{
          const [x,y] = api.coord([api.value(0),api.value(1)]);
          const end = api.coord([api.value(0),api.value(2)])[1], span = api.size([1,0])[0], width = span*.56;
          const delta = api.value(3), total = api.value(0)===steps.length;
          const fill = total ? purple : delta>0 ? teal : delta<0 ? pink : ink;
          const children = [{type:"rect",shape:{x:x-width/2,y:Math.min(y,end),width,height:Math.max(1,Math.abs(end-y))},style:{fill}}];
          if (!total) children.push({type:"line",shape:{x1:x+width/2,x2:x+span-width/2,y1:end,y2:end},
            style:{stroke:ink,lineDash:[3,3]}});
          const text = (delta>0 ? "+" : "") + number(key,delta);
          if (Math.abs(end-y)>22 && text.length*7<width) children.push({type:"text",style:{
            text,x,y:(y+end)/2,align:"center",verticalAlign:"middle",fill:dark?"#10121a":"#fff"}});
          return {type:"group",children};
        }}]
      }, "报表减重算 · 青色增加，红色减少 · 合计 " + number(key,sum) + " " + unit(key,true) +
        (percent(key) ? "（各月差额之和，不代表整体比率差）" : ""));
    } else plot("waterfall",null,"差额");

    if (!rows.length) return plot("heat",null,"分组");
    const bucket = r => (definitions[r.metric].grain || "") + " " + r.bucket;
    const names = [...new Set(rows.map(bucket))].sort();
    const index = new Map(names.map((v,i)=>[v,i]));
    const peaks = new Map();
    for (const r of rows) peaks.set(r.metric, Math.max(peaks.get(r.metric)||0,Math.abs(r.difference)));
    const cells = rows.map((r,i)=>{
      const level = r.severity==="重要" ? 2 : r.severity==="提示" ? 1 : 0;
      const strength = Math.abs(r.difference)/(peaks.get(r.metric)||1);
      return [keys.indexOf(r.metric),index.get(bucket(r)),level+strength*.95,i];
    });
    plot("heat",{
      xAxis:category(keys.map(k=>labels[k])),yAxis:{...category(names),inverse:true},dataZoom:zoom(names.length,true),
      visualMap:{show:false,dimension:2,min:0,max:3,inRange:{color:[dark?"#334154":"#e9eef5","#f4d296","#ed9366","#b52b52"]}},
      tooltip:{formatter:({value})=>{
        const r=rows[value[3]];
        return labels[r.metric]+" · "+r.bucket+"\n"+r.severity+" · 差额 "+number(r.metric,scale(r.metric,r.difference))+" "+unit(r.metric,true);
      }},
      series:[{type:"heatmap",data:cells,itemStyle:{borderWidth:2,borderColor:dark?"#191d29":"#fff"},
        label:{show:true,formatter:({value})=>{
          const r=rows[value[3]], delta=scale(r.metric,r.difference);
          if (!delta) return "";
          const text=(delta>0?"+":"")+number(r.metric,delta);
          return "{" + (value[2]>2.45 ? "light" : "dark") + "|" + text + "}";
        },rich:{light:{color:"#fff"},dark:{color:"#171b27"}}},labelLayout:{hideOverlap:true}}]
    },"本次差额绝对值按正常、提示、重要分级，同指标同级越深差额越大。留白为无可比数据，历史变化另见历史对比。");
  }
  const resize = new ResizeObserver(()=>requestAnimationFrame(()=>{
    if (!root.isConnected || !root.open || !root.clientWidth) return;
    if (!charts.size) draw();
    else charts.forEach(chart=>chart.resize());
  }));
  resize.observe(root);
  root.ontoggle = () => root.open ? draw() : release();
  root.onchange = draw;
  root.querySelector("button").onclick = () => $("#clear-filters").click();
  const theme = new MutationObserver(draw);
  theme.observe(document.documentElement,{attributes:true,attributeFilter:["data-theme"]});
  root.dispose = () => { resize.disconnect(); theme.disconnect(); release(); };
  return {update(rows) { selection=rows; draw(); }};
}
