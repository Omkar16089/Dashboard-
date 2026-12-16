const $ = (id) => document.getElementById(id);
const state = {workbook:null, fileName:"", headers:[], rows:[], filtered:[], types:{}, charts:{main:null,donut:null}, activeSheet:""};
const COLORS = ["#6759e8","#20b89a","#f3a64a","#4e8edb","#e4779b","#8b79d9","#55b6c7","#a6bd54","#ef8060","#70829e"];

function toast(message){const el=$("toast");el.textContent=message;el.classList.add("show");clearTimeout(toast.timer);toast.timer=setTimeout(()=>el.classList.remove("show"),3000)}
function safeText(value){return value===null||value===undefined?"":String(value)}
function isBlank(v){return v===null||v===undefined||String(v).trim()===""}
function cleanRows(rows, headers){return rows.filter(row=>headers.some(h=>!isBlank(row[h])))}
function detectType(values){
  const vals=values.filter(v=>!isBlank(v)); if(!vals.length)return "Empty";
  const numeric=vals.filter(v=>typeof v==="number"||(typeof v==="string"&&v.trim()!==""&&Number.isFinite(Number(v)))).length;
  const dates=vals.filter(v=>v instanceof Date||(typeof v==="string"&& !Number.isNaN(Date.parse(v)) && /[-/]/.test(v))).length;
  if(numeric/vals.length>=.8)return "Number";
  if(dates/vals.length>=.8)return "Date";
  return "Text";
}
function normalizeSheet(sheet){
  const raw=XLSX.utils.sheet_to_json(sheet,{defval:null,raw:true});
  if(!raw.length)return {headers:[],rows:[]};
  const headers=Object.keys(raw[0]).map((h,i)=>String(h||`Column ${i+1}`).trim());
  const rows=raw.map(r=>{const out={};headers.forEach(h=>out[h]=r[h]);return out});
  return {headers,rows:cleanRows(rows,headers)};
}
function loadWorkbook(workbook,fileName,sheetName){
  state.workbook=workbook;state.fileName=fileName;
  const name=sheetName||workbook.SheetNames[0];state.activeSheet=name;
  const parsed=normalizeSheet(workbook.Sheets[name]);
  if(!parsed.headers.length){toast("This worksheet is empty. Choose another sheet.");return}
  state.headers=parsed.headers;state.rows=parsed.rows;
  state.types={};state.headers.forEach(h=>state.types[h]=detectType(state.rows.map(r=>r[h])));
  $("datasetName").textContent=fileName;
  $("datasetMeta").textContent=`${state.rows.length.toLocaleString()} rows · ${state.headers.length} columns · ${name}`;
  $("datasetToolbar").classList.remove("hidden");$("dashboardSection").classList.remove("hidden");$("uploadPanel").classList.add("hidden");$("dataSection").classList.add("hidden");
  buildSelectors();renderAll();populateSheetSelector();toast(`Loaded ${state.rows.length.toLocaleString()} records successfully.`);
}
function populateSheetSelector(){
  const select=$("sheetSelect");select.innerHTML="";
  if(state.workbook.SheetNames.length>1){state.workbook.SheetNames.forEach(s=>{const o=document.createElement("option");o.value=s;o.textContent=s;select.appendChild(o)});select.value=state.activeSheet;select.classList.remove("hidden")}
  else select.classList.add("hidden");
}
function buildSelectors(){
  const textCols=state.headers.filter(h=>state.types[h]==="Text");
  const numberCols=state.headers.filter(h=>state.types[h]==="Number");
  const dateCols=state.headers.filter(h=>state.types[h]==="Date");
  fillSelect("categoryFilter",textCols,"All categories");
  fillSelect("groupBy",state.headers.filter(h=>state.types[h]!=="Empty"),"Auto detect");
  fillSelect("numericFilter",numberCols,"Select a measure");
  if(textCols.length)$("categoryFilter").value=textCols[0];
  if(numberCols.length)$("numericFilter").value=numberCols[0];
  buildCategoryValues();
  if(textCols.length)$("groupBy").value=textCols[0];else if(dateCols.length)$("groupBy").value=dateCols[0];
}
function fillSelect(id,items,first){
  const s=$(id);s.innerHTML="";const opt=document.createElement("option");opt.value="";opt.textContent=first;s.appendChild(opt);
  items.forEach(v=>{const o=document.createElement("option");o.value=v;o.textContent=v;s.appendChild(o)});
}
function buildCategoryValues(){
  const cat=$("categoryFilter").value;
  const select=$("categoryValue");
  const previous=select.value;
  select.innerHTML='<option value="">All values</option>';
  if(!cat)return;
  const values=[...new Set(state.rows.map(r=>isBlank(r[cat])?"(Blank)":String(r[cat])))].sort((a,b)=>a.localeCompare(b));
  values.forEach(value=>{const option=document.createElement("option");option.value=value;option.textContent=value;select.appendChild(option)});
  if(values.includes(previous))select.value=previous;
}
function filteredRows(){
  const cat=$("categoryFilter").value;const selected=$("categoryValue").value;
  return state.rows.filter(r=>!selected||!cat||(isBlank(r[cat])?"(Blank)":String(r[cat]))===selected);
}
function renderAll(){state.filtered=filteredRows();renderKpis();renderCharts();renderInsights();renderColumns();$("filterCount").textContent=`Showing ${state.filtered.length.toLocaleString()} of ${state.rows.length.toLocaleString()} records`;renderTable()}
function numericValues(rows,col){return rows.map(r=>Number(r[col])).filter(n=>Number.isFinite(n))}
function fmt(n){if(!Number.isFinite(n))return "—";return new Intl.NumberFormat(undefined,{maximumFractionDigits:2}).format(n)}
function renderKpis(){
  const rows=state.filtered;const nums=state.headers.filter(h=>state.types[h]==="Number");const first=nums[0];const vals=first?numericValues(rows,first):[];
  const total=vals.reduce((a,b)=>a+b,0),avg=vals.length?total/vals.length:0;
  const cards=[
    ["Total records",fmt(rows.length),"rows in current view","database"],
    [first?`Total ${first}`:"Numeric columns",first?fmt(total):fmt(nums.length),first?"sum of selected measure":"detected in this dataset","calculator"],
    [first?`Average ${first}`:"Text columns",first?fmt(avg):fmt(state.headers.filter(h=>state.types[h]==="Text").length),first?"average per record":"detected in this dataset","activity"],
    ["Columns detected",fmt(state.headers.length),`${state.headers.filter(h=>state.types[h]==="Number").length} numeric · ${state.headers.filter(h=>state.types[h]==="Date").length} date`,"columns-3"]
  ];
  $("kpiGrid").innerHTML=cards.map((c,i)=>`<div class="kpi-card"><div class="kpi-top">${escapeHtml(c[0])}<span class="kpi-icon"><i data-lucide="${c[3]}"></i></span></div><div class="kpi-value">${escapeHtml(c[1])}</div><div class="kpi-foot">${escapeHtml(c[2])}</div></div>`).join("");icons();
}
function groupData(rows,groupCol,valueCol){
  const map=new Map();
  rows.forEach(r=>{const key=isBlank(r[groupCol])?"(Blank)":String(r[groupCol]);const value=Number(r[valueCol]);if(!Number.isFinite(value))return;map.set(key,(map.get(key)||0)+value)});
  return [...map.entries()].sort((a,b)=>b[1]-a[1]).slice(0,20);
}
function destroyChart(key){if(state.charts[key]){state.charts[key].destroy();state.charts[key]=null}}
function renderCharts(){
  const rows=state.filtered;const group=$("groupBy").value||state.headers.find(h=>state.types[h]==="Text")||state.headers[0];const measure=$("numericFilter").value||state.headers.find(h=>state.types[h]==="Number");
  const mainCanvas=$("mainChart"),empty=$("mainChartEmpty");
  destroyChart("main");
  if(!group||!measure||!rows.length){mainCanvas.classList.add("hidden");empty.classList.remove("hidden");$("mainChartSubtitle").textContent="No suitable category and numeric columns";}else{
    mainCanvas.classList.remove("hidden");empty.classList.add("hidden");
    const pairs=groupData(rows,group,measure);const type=$("chartType").value;
    $("mainChartSubtitle").textContent=`${measure} grouped by ${group} · Top 20 groups`;
    state.charts.main=new Chart(mainCanvas,{type:type==="pie"?"doughnut":type,data:{labels:pairs.map(p=>p[0]),datasets:[{label:measure,data:pairs.map(p=>p[1]),backgroundColor:type==="pie"?COLORS:pairs.map(()=>COLORS[0]),borderColor:type==="pie"?"#fff":COLORS[0],borderWidth:type==="pie"?2:0,borderRadius:type==="bar"?5:0,tension:.35,fill:type==="line"?false:undefined,pointRadius:type==="line"?3:0}]},options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{display:type==="pie",position:"bottom",labels:{boxWidth:9,font:{size:9},padding:12}},tooltip:{backgroundColor:"#1d2a42",padding:10}},scales:type==="pie"?{}:{x:{grid:{display:false},ticks:{font:{size:9},color:"#8792a4",maxRotation:35}},y:{beginAtZero:true,grid:{color:"#edf0f5"},ticks:{font:{size:9},color:"#8792a4"}}}}});
  }
  const donut=$("donutChart"),donutEmpty=$("donutEmpty");destroyChart("donut");
  const textCol=state.headers.find(h=>state.types[h]==="Text");
  if(!textCol||!rows.length){donut.classList.add("hidden");donutEmpty.classList.remove("hidden");$("donutNote").textContent="No text category available";return}
  donut.classList.remove("hidden");donutEmpty.classList.add("hidden");
  const counts=new Map();rows.forEach(r=>{const k=isBlank(r[textCol])?"(Blank)":String(r[textCol]);counts.set(k,(counts.get(k)||0)+1)});
  const top=[...counts.entries()].sort((a,b)=>b[1]-a[1]).slice(0,7);
  state.charts.donut=new Chart(donut,{type:"doughnut",data:{labels:top.map(x=>x[0]),datasets:[{data:top.map(x=>x[1]),backgroundColor:COLORS,borderWidth:3,borderColor:"#fff",hoverOffset:5}]},options:{responsive:true,maintainAspectRatio:false,cutout:"68%",plugins:{legend:{position:"bottom",labels:{boxWidth:8,font:{size:9},padding:10}},tooltip:{backgroundColor:"#1d2a42"}}}});
  $("donutNote").textContent=`Grouped by ${textCol} · top 7 categories`;
}
function renderInsights(){
  const rows=state.filtered,nums=state.headers.filter(h=>state.types[h]==="Number"),texts=state.headers.filter(h=>state.types[h]==="Text"),dates=state.headers.filter(h=>state.types[h]==="Date");
  const items=[];
  items.push(["database","Dataset overview",`${rows.length.toLocaleString()} records and ${state.headers.length} columns are currently included in the analysis.`]);
  nums.forEach(col=>{const vals=numericValues(rows,col);if(!vals.length)return;const sum=vals.reduce((a,b)=>a+b,0),avg=sum/vals.length,min=Math.min(...vals),max=Math.max(...vals);items.push(["trending-up",`${col}: numeric summary`,`Average ${fmt(avg)}, range ${fmt(min)} to ${fmt(max)}, total ${fmt(sum)}.`])});
  texts.slice(0,2).forEach(col=>{const counts=new Map();rows.forEach(r=>{const k=isBlank(r[col])?"(Blank)":String(r[col]);counts.set(k,(counts.get(k)||0)+1)});const top=[...counts.entries()].sort((a,b)=>b[1]-a[1])[0];if(top)items.push(["layers",`${col}: most common value`,`“${top[0]}” appears ${top[1]} time(s), ${Math.round(top[1]/Math.max(rows.length,1)*100)}% of visible records.`])});
  dates.forEach(col=>{const ds=rows.map(r=>new Date(r[col])).filter(d=>!Number.isNaN(d.getTime())).sort((a,b)=>a-b);if(ds.length)items.push(["calendar",`${col}: date coverage`,`Dates range from ${ds[0].toLocaleDateString()} to ${ds[ds.length-1].toLocaleDateString()}.`])});
  const missing=state.headers.map(h=>[h,rows.filter(r=>isBlank(r[h])).length]).filter(x=>x[1]>0).sort((a,b)=>b[1]-a[1])[0];
  if(missing)items.push(["alert-circle","Data quality check",`${missing[0]} has ${missing[1]} blank value(s) in the current view. Consider reviewing missing data.`]);
  if(!nums.length)items.push(["info","Add numeric data","No numeric columns were detected. The dashboard can still preview and filter your text and date data."]);
  $("insightsList").innerHTML=items.slice(0,7).map(x=>`<div class="insight-item"><span class="insight-icon"><i data-lucide="${x[0]}"></i></span><div><strong>${escapeHtml(x[1])}</strong><p>${escapeHtml(x[2])}</p></div></div>`).join("");icons();
}
function renderColumns(){
  $("columnList").innerHTML=state.headers.map(h=>{const t=state.types[h],letter=t==="Number"?"#":t==="Date"?"D":t==="Text"?"T":"—";return `<div class="column-chip"><span class="type-badge">${letter}</span><span title="${escapeAttr(h)}">${escapeHtml(h)}</span></div>`}).join("");
}
function renderTable(){
  const rows=state.filtered.slice(0,100),thead=$("dataTable").querySelector("thead"),tbody=$("dataTable").querySelector("tbody");
  thead.innerHTML=`<tr>${state.headers.map(h=>`<th>${escapeHtml(h)}</th>`).join("")}</tr>`;
  tbody.innerHTML=rows.map(r=>`<tr>${state.headers.map(h=>`<td>${escapeHtml(formatCell(r[h]))}</td>`).join("")}</tr>`).join("");
  $("previewCount").textContent=`${Math.min(state.filtered.length,100)} / ${state.filtered.length} rows`;
}
function formatCell(v){if(v instanceof Date)return v.toLocaleDateString();if(typeof v==="number")return fmt(v);return safeText(v)}
function escapeHtml(s){return safeText(s).replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]))}
function escapeAttr(s){return escapeHtml(s)}
function icons(){if(window.lucide)lucide.createIcons()}
async function readFile(file){
  if(!file)return;if(file.size>20*1024*1024){toast("File is larger than 20 MB. Please choose a smaller file.");return}
  const ext=file.name.split(".").pop().toLowerCase();if(!["xlsx","xls","csv"].includes(ext)){toast("Please upload an .xlsx, .xls or .csv file.");return}
  try{const buffer=await file.arrayBuffer();const wb=XLSX.read(buffer,{type:"array",cellDates:true});loadWorkbook(wb,file.name)}catch(err){console.error(err);toast("Could not read this file. Check that it is a valid Excel or CSV file.")}
}
function makeSample(){
  const rows=[];const regions=["West","North","South","East"];const products=["Laptop","Monitor","Keyboard","Mouse","Headset"];const reps=["Aarav","Diya","Kabir","Meera"];
  for(let i=0;i<90;i++){const qty=1+Math.floor(Math.random()*12),price=[450,900,1800,42000,12500][Math.floor(Math.random()*5)];rows.push({OrderDate:new Date(2026,Math.floor(Math.random()*12),1+Math.floor(Math.random()*27)),Region:regions[Math.floor(Math.random()*4)],Product:products[Math.floor(Math.random()*5)],Salesperson:reps[Math.floor(Math.random()*4)],Quantity:qty,UnitPrice:price,Revenue:qty*price,Stock:Math.floor(Math.random()*35)})}
  const ws=XLSX.utils.json_to_sheet(rows);const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,"Sales Data");loadWorkbook(wb,"sample-sales-data.xlsx");
}
function exportFiltered(){
  if(!state.filtered.length){toast("There is no filtered data to export.");return}
  const ws=XLSX.utils.json_to_sheet(state.filtered);const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,"Filtered Data");XLSX.writeFile(wb,"smart-analytics-export.xlsx");toast("Filtered data exported.");
}
function showData(){if(!state.headers.length){toast("Upload a spreadsheet first.");return}$("dashboardSection").classList.add("hidden");$("dataSection").classList.remove("hidden");$("navData").classList.add("active");$("navDashboard").classList.remove("active");$("navInsights").classList.remove("active")}
function showDashboard(){if(!state.headers.length){toast("Upload a spreadsheet first.");return}$("dashboardSection").classList.remove("hidden");$("dataSection").classList.add("hidden");$("navDashboard").classList.add("active");$("navData").classList.remove("active");$("navInsights").classList.remove("active")}
$("chooseFileBtn").onclick=$("uploadTopBtn").onclick=$("replaceBtn").onclick=()=>$("fileInput").click();
$("fileInput").addEventListener("change",e=>{readFile(e.target.files[0]);e.target.value=""});
$("sampleBtn").onclick=makeSample;$("exportBtn").onclick=exportFiltered;
$("categoryFilter").addEventListener("change",()=>{buildCategoryValues();renderAll()});
$("categoryValue").addEventListener("change",renderAll);
["numericFilter","groupBy","chartType"].forEach(id=>$(id).addEventListener("change",renderAll));
$("clearFiltersBtn").onclick=()=>{if($("categoryValue"))$("categoryValue").value="";renderAll();toast("Filters cleared.")};
$("sheetSelect").onchange=e=>loadWorkbook(state.workbook,state.fileName,e.target.value);
$("navDashboard").onclick=showDashboard;$("navData").onclick=showData;$("navInsights").onclick=()=>{showDashboard();$("insightsCard").scrollIntoView({behavior:"smooth",block:"center"});$("navInsights").classList.add("active");$("navDashboard").classList.remove("active")};
$("helpBtn").onclick=()=>$("helpModal").classList.remove("hidden");$("closeHelp").onclick=()=>$("helpModal").classList.add("hidden");$("helpModal").onclick=e=>{if(e.target===$("helpModal"))$("helpModal").classList.add("hidden")};
const drop=$("uploadPanel");["dragenter","dragover"].forEach(ev=>drop.addEventListener(ev,e=>{e.preventDefault();drop.classList.add("dragover")}));["dragleave","drop"].forEach(ev=>drop.addEventListener(ev,e=>{e.preventDefault();drop.classList.remove("dragover")}));drop.addEventListener("drop",e=>readFile(e.dataTransfer.files[0]));
icons();
