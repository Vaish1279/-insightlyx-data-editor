const $ = s => document.querySelector(s);
const $$ = s => [...document.querySelectorAll(s)];
let headers=[], rows=[], originalName="dataset", history=[], chart=null, pivotRows=[], pyodide=null, sqlDuckDB=null, sqlConnection=null, sqlLoading=null;
let sheets=[], activeSheetId=null;
const makeId=()=>`sheet_${Date.now()}_${Math.random().toString(36).slice(2,8)}`;
function snapshotActiveSheet(){if(!activeSheetId)return;const s=sheets.find(x=>x.id===activeSheetId);if(s){s.headers=clone(headers);s.rows=clone(rows);s.originalName=originalName}}
function activateSheet(id){snapshotActiveSheet();const s=sheets.find(x=>x.id===id);if(!s)return;activeSheetId=id;headers=clone(s.headers||[]);rows=clone(s.rows||[]);originalName=s.originalName||s.name||"dataset";history=[];$("#datasetName").textContent=originalName;renderAll();localSave()}
function renderSheetTabs(){const host=$("#sheetTabs");if(!host)return;host.innerHTML=`<option value="">${sheets.length?"Choose a saved sheet":"No saved sheets yet"}</option>`+sheets.map(s=>`<option value="${esc(s.id)}" ${s.id===activeSheetId?'selected':''}>${esc(s.name)}${s.rows?.length?` · ${s.rows.length} rows`:''}</option>`).join("");host.onchange=()=>{if(host.value)activateSheet(host.value)};$("#renameSheet").disabled=!activeSheetId;$("#deleteSheet").disabled=!activeSheetId;$("#closeSheet").disabled=!activeSheetId;$("#importSheet").disabled=!activeSheetId}
function createSheet(){window.insightlyxAudit?.("Create sheet",{datasetName:originalName});snapshotActiveSheet();const used=sheets.map(x=>x.name);let n=1;while(used.includes(`Sheet ${n}`))n++;const name=`Sheet ${n}`,s={id:makeId(),name,headers:["Column A","Column B","Column C"],rows:Array.from({length:10},()=>["","",""]),originalName:name};sheets.push(s);activateSheet(s.id);toast(`${name} created. You can edit it or import a file.`)}
function closeSheet(){if(!activeSheetId)return;snapshotActiveSheet();const closed=sheets.find(x=>x.id===activeSheetId);activeSheetId=null;headers=[];rows=[];originalName="dataset";history=[];$("#datasetName").textContent="No sheet open";renderAll();localSave();toast(`${closed?.name||"Sheet"} closed and saved. Reopen it from the saved sheets menu.`)}
function renameSheet(){const s=sheets.find(x=>x.id===activeSheetId);if(!s)return;const name=prompt("Enter a name for this sheet:",s.name);if(!name||!name.trim())return;if(sheets.some(x=>x.id!==s.id&&x.name.toLowerCase()===name.trim().toLowerCase()))return toast("A sheet with that name already exists.");s.name=name.trim();renderSheetTabs();localSave();toast("Sheet renamed.")}
function deleteSheet(){window.insightlyxAudit?.("Delete sheet",{datasetName:originalName});if(sheets.length<=1)return toast("At least one sheet must remain.");const s=sheets.find(x=>x.id===activeSheetId);if(!s||!confirm(`Delete "${s.name}" and all its data? This cannot be undone.`))return;const i=sheets.findIndex(x=>x.id===activeSheetId);sheets.splice(i,1);activeSheetId=null;activateSheet((sheets[Math.max(0,i-1)]||sheets[0]).id);toast("Sheet deleted.")}
const missing = v => v===null || v===undefined || String(v).trim()==="";
const clone = x => JSON.parse(JSON.stringify(x));
const numeric = v => !missing(v) && Number.isFinite(Number(v));
const fmt = v => Number.isFinite(v) ? Number(v.toFixed(4)).toLocaleString() : "—";
function toast(msg){const t=$("#toast");t.textContent=msg;t.classList.add("show");setTimeout(()=>t.classList.remove("show"),2600)}
function saveHistory(){history.push({headers:clone(headers),rows:clone(rows)});if(history.length>30)history.shift()}
function undo(){window.insightlyxAudit?.("Undo edit",{datasetName:originalName});const x=history.pop();if(!x){toast("Nothing to undo.");return}headers=x.headers;rows=x.rows;renderAll();toast("Last change undone.")}
function ensureData(){if(!headers.length){toast("Import a dataset first.");return false}return true}
function setDataset(data,name){if(!data||!data.length){toast("The file has no usable records.");return}let cols=Object.keys(data[0]||{});if(!cols.length){toast("Could not detect columns.");return}if(!activeSheetId){const n=sheets.length+1;const s={id:makeId(),name:`Imported data ${n}`,headers:[],rows:[],originalName:name||"dataset"};sheets.push(s);activeSheetId=s.id}headers=cols;rows=data.map(r=>cols.map(h=>r[h]??""));originalName=name||"dataset";history=[];const active=sheets.find(x=>x.id===activeSheetId);if(active){if(!active.name||active.name.startsWith("Sheet "))active.name=name||active.name;active.headers=clone(headers);active.rows=clone(rows);active.originalName=originalName}$("#datasetName").textContent=originalName;renderAll();toast(`Imported ${rows.length.toLocaleString()} rows and ${headers.length} columns into ${active?.name||"the active sheet"}.`);localSave();window.insightlyxTrackDataset?.(originalName,headers,rows)}
function parseCSV(text){let out=[],row=[],field="",quoted=false;for(let i=0;i<text.length;i++){let c=text[i],n=text[i+1];if(c==='"'&&quoted&&n==='"'){field+='"';i++}else if(c==='"'){quoted=!quoted}else if(c===','&&!quoted){row.push(field);field=""}else if((c==='\n'||c==='\r')&&!quoted){if(c==='\r'&&n==='\n')i++;row.push(field);if(row.some(v=>v!==""))out.push(row);row=[];field=""}else field+=c}row.push(field);if(row.some(v=>v!==""))out.push(row);if(!out.length)return[];let hs=out.shift().map((h,i)=>h.trim()||`Column_${i+1}`);return out.map(r=>Object.fromEntries(hs.map((h,i)=>[h,r[i]??""])))}
async function importFile(file){if(!file)return;try{let ext=file.name.split(".").pop().toLowerCase(),data;if(ext==="csv"||ext==="txt"){data=parseCSV(await file.text())}else if(ext==="json"){let j=JSON.parse(await file.text());if(Array.isArray(j))data=j;else if(Array.isArray(j.data))data=j.data;else throw Error("JSON must contain an array of records.")}else if(ext==="xlsx"||ext==="xls"){if(!window.XLSX)throw Error("Excel reader could not load. Check internet connection.");let wb=XLSX.read(await file.arrayBuffer(),{type:"array"});let sheet=wb.Sheets[wb.SheetNames[0]];data=XLSX.utils.sheet_to_json(sheet,{defval:""})}else throw Error("Unsupported file format.");setDataset(data,file.name)}catch(e){toast("Import failed: "+e.message)}}
function renderAll(){renderSheetTabs();renderOverview();renderTable();renderCleaning();populateSelects();renderStats();renderReport();if($("#datasetProfile"))renderDatasetProfile()}
function countMissing(){return rows.reduce((a,r)=>a+r.filter(missing).length,0)}
function duplicateCount(){let seen=new Set(),n=0;rows.forEach(r=>{let k=JSON.stringify(r);if(seen.has(k))n++;else seen.add(k)});return n}
function renderOverview(){let vals=[rows.length,headers.length,countMissing(),duplicateCount()];["overviewRows","overviewCols","overviewMissing","overviewDuplicates"].forEach((id,i)=>$("#"+id).textContent=headers.length?vals[i].toLocaleString():"—");$("#lastSaved").textContent=headers.length?"Dataset loaded · "+new Date().toLocaleTimeString():"No project loaded"}
function renderTable(){if(!headers.length){$("#tableWrap").innerHTML='<div class="empty-state">Your spreadsheet will appear here after importing a dataset.</div>';$("#tableInfo").textContent="Import a dataset to begin.";return}let q=($("#tableSearch").value||"").toLowerCase(),indices=rows.map((r,i)=>i).filter(i=>!q||rows[i].some(v=>String(v).toLowerCase().includes(q)));$("#tableInfo").textContent=`Showing ${indices.length.toLocaleString()} of ${rows.length.toLocaleString()} rows · ${headers.length} columns`;let html='<table class="data-table"><thead><tr><th>#</th>'+headers.map((h,i)=>`<th><span>${esc(h)}</span> <button class="text-btn rename-col-btn" data-rename-col="${i}" title="Rename column">✎</button> <button class="text-btn sort-btn" data-sort="${i}" title="Sort">↕</button></th>`).join("")+'</tr></thead><tbody>';html+=indices.slice(0,2000).map(i=>`<tr><th>${i+1}</th>${headers.map((h,j)=>`<td class="${missing(rows[i][j])?'missing':''}"><input aria-label="${esc(h)} row ${i+1}" data-row="${i}" data-col="${j}" value="${esc(rows[i][j])}" /></td>`).join("")}</tr>`).join("");html+='</tbody></table>';$("#tableWrap").innerHTML=html;$$('#tableWrap input[data-row]').forEach(inp=>inp.addEventListener("change",()=>{let r=+inp.dataset.row,c=+inp.dataset.col;saveHistory();rows[r][c]=inp.value;window.insightlyxAudit?.("Cell edited",{datasetName:originalName,row:r+1,column:headers[c]});renderOverview();localSave()}));$$(".sort-btn").forEach(b=>b.addEventListener("click",()=>sortColumn(+b.dataset.sort)));$$(".rename-col-btn").forEach(b=>b.addEventListener("click",()=>renameColumn(+b.dataset.renameCol)))}
function esc(v){return String(v??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]))}
function sortColumn(c){window.insightlyxAudit?.("Sort column",{datasetName:originalName,column:headers[c]});saveHistory();rows.sort((a,b)=>{let x=a[c],y=b[c];return numeric(x)&&numeric(y)?Number(x)-Number(y):String(x).localeCompare(String(y))});renderTable();localSave();toast("Sorted ascending.")}
function isIdentifierColumn(name){return /\b(id|pan|uan|aadhaar|aadhar|account|phone|mobile|postal|pin|zip|code|serial|registration|passport|number)\b/i.test(String(name||""))}
function detectColumnType(c){const vals=valuesFor(c);if(!vals.length)return "Empty";if(isIdentifierColumn(headers[c]))return "Identifier / text";if(vals.every(numeric))return "Numeric";if(vals.every(v=>!isNaN(Date.parse(v))&&String(v).length>5))return "Date";const unique=new Set(vals.map(String)).size;return unique<=Math.min(20,Math.ceil(vals.length*.2))?"Category / text":"Text"}
function renderDatasetProfile(){if(!headers.length){$("#datasetProfile").textContent="Import a dataset first.";return}const numericCols=[],categoryCols=[];const lines=headers.map((h,c)=>{const vals=valuesFor(c),miss=rows.length-vals.length,uniq=new Set(vals.map(String)).size,type=detectColumnType(c);if(type==="Numeric")numericCols.push(h);if(type.includes("Category"))categoryCols.push(h);return `<tr><td>${esc(h)}</td><td>${type}</td><td>${miss}</td><td>${uniq}</td></tr>`}).join("");$("#datasetProfile").innerHTML=`<p><b>${rows.length.toLocaleString()} records</b> · <b>${headers.length} columns</b> · <b>${countMissing()} missing cells</b> · <b>${duplicateCount()} duplicate rows</b></p><div class="table-wrap"><table class="data-table"><thead><tr><th>Column</th><th>Detected type</th><th>Missing</th><th>Unique values</th></tr></thead><tbody>${lines}</tbody></table></div><p><b>Suggested analysis columns:</b> Categories: ${categoryCols.length?categoryCols.map(esc).join(", "):"None detected"}. Numeric measures: ${numericCols.length?numericCols.map(esc).join(", "):"None detected"}.</p><p class="footnote">Type detection is a suggestion based on values and column names. Review identifiers and date fields before calculations.</p>`}
function deleteColumn(){if(!ensureData())return;window.insightlyxAudit?.("Delete column",{datasetName:originalName});const c=prompt(`Enter the column number to delete (1-${headers.length}):\n\n${headers.map((h,i)=>`${i+1}. ${h}`).join("\n")}`);if(c===null)return;const idx=Number(c)-1;if(!Number.isInteger(idx)||idx<0||idx>=headers.length)return toast("Enter a valid column number.");if(!confirm(`Delete column "${headers[idx]}" and all its values?`))return;saveHistory();const name=headers.splice(idx,1)[0];rows=rows.map(r=>r.filter((_,i)=>i!==idx));renderAll();localSave();toast(`Deleted ${name}.`)}
function renderCleaning(){if(!headers.length)return;$("#cleanMissing").textContent=countMissing();$("#cleanDuplicates").textContent=duplicateCount();$("#cleanEmptyRows").textContent=rows.filter(r=>r.every(missing)).length;$("#cleanColumns").textContent=headers.length;$("#qualityTable").innerHTML='<table class="data-table"><thead><tr><th>Column</th><th>Detected type</th><th>Missing</th><th>Unique values</th><th>Quality</th></tr></thead><tbody>'+headers.map((h,c)=>{let vals=rows.map(r=>r[c]),m=vals.filter(missing).length,non=vals.filter(v=>!missing(v)),type=non.length&&non.every(numeric)?"Numeric":non.length&&non.every(v=>!isNaN(Date.parse(v))&&String(v).length>5)?"Date":"Text",u=new Set(non.map(String)).size,pct=rows.length?Math.round((rows.length-m)/rows.length*100):0;return `<tr><td>${esc(h)}</td><td>${type}</td><td>${m}</td><td>${u}</td><td>${pct}%</td></tr>`}).join("")+'</tbody></table>'}
function populateSelects(){["missingColumn","statsColumn","pivotGroup","pivotValue","chartLabel","chartValue"].forEach(id=>{let el=$("#"+id),old=el.value;el.innerHTML=headers.map((h,i)=>`<option value="${i}">${esc(h)}</option>`).join("");if(headers.length&&old!=="")el.value=old});}
function valuesFor(c){return rows.map(r=>r[c]).filter(v=>!missing(v))}
function modeOf(a){let m=new Map();a.forEach(v=>m.set(String(v),(m.get(String(v))||0)+1));let best=null,n=0;m.forEach((v,k)=>{if(v>n){n=v;best=k}});return best}
function median(a){if(!a.length)return NaN;let s=[...a].sort((x,y)=>x-y),m=Math.floor(s.length/2);return s.length%2?s[m]:(s[m-1]+s[m])/2}
function stats(c){let raw=valuesFor(c),nums=raw.filter(numeric).map(Number),sum=nums.reduce((a,b)=>a+b,0),mean=nums.length?sum/nums.length:NaN,med=median(nums),freq=modeOf(raw),variance=nums.length?nums.reduce((a,b)=>a+(b-mean)**2,0)/nums.length:NaN,sd=Math.sqrt(variance),sorted=[...nums].sort((a,b)=>a-b);return {count:raw.length,missing:rows.length-raw.length,mean,median:med,mode:freq,min:nums.length?Math.min(...nums):"—",max:nums.length?Math.max(...nums):"—",range:nums.length?Math.max(...nums)-Math.min(...nums):"—",variance,sd,q1:median(sorted.slice(0,Math.floor(sorted.length/2))),q3:median(sorted.slice(Math.ceil(sorted.length/2))),unique:new Set(raw.map(String)).size}}
function renderStats(){if(!headers.length)return;let c=+$("#statsColumn").value||0,s=stats(c);$("#statsSelected").textContent=headers[c]||"—";let items=[["COUNT",s.count],["MEAN",fmt(s.mean)],["MEDIAN",fmt(s.median)],["MODE",s.mode??"—"]];$("#statsCards").innerHTML=items.map(([a,b])=>`<article class="stat-card"><span>${a}</span><strong>${esc(b)}</strong></article>`).join("");let more=[["Missing",s.missing],["Minimum",s.min],["Maximum",s.max],["Range",s.range],["Variance",fmt(s.variance)],["Std. deviation",fmt(s.sd)],["Q1",fmt(s.q1)],["Q3",fmt(s.q3)],["Unique values",s.unique]];$("#statsDetails").innerHTML=more.map(([a,b])=>`<div class="summary-item"><small>${a}</small><strong>${esc(b)}</strong></div>`).join("")}
function applyMissing(){if(!ensureData())return;window.insightlyxAudit?.("Missing-value treatment",{datasetName:originalName,method:$("#missingMethod").value,column:headers[+$("#missingColumn").value]});let c=+$("#missingColumn").value,method=$("#missingMethod").value,vals=valuesFor(c),nums=vals.filter(numeric).map(Number),fill;if(method==="mean"){if(!nums.length)return toast("Mean requires numeric values.");fill=nums.reduce((a,b)=>a+b,0)/nums.length}else if(method==="median"){if(!nums.length)return toast("Median requires numeric values.");fill=median(nums)}else if(method==="mode"){fill=modeOf(vals);if(fill===null)return toast("No mode available.")}else if(method==="zero")fill=0;else if(method==="text")fill=$("#customValue").value;saveHistory();if(method==="drop"){rows=rows.filter(r=>!missing(r[c]));toast("Rows with missing values in "+headers[c]+" deleted.")}else{let n=0;rows.forEach(r=>{if(missing(r[c])){r[c]=String(fill);n++}});toast(`${n} missing values filled in ${headers[c]}.`)}renderAll();localSave()}
function removeDuplicates(){if(!ensureData())return;window.insightlyxAudit?.("Remove duplicates",{datasetName:originalName});saveHistory();let seen=new Set();rows=rows.filter(r=>{let k=JSON.stringify(r);if(seen.has(k))return false;seen.add(k);return true});renderAll();localSave();toast("Duplicate rows removed.")}
function removeEmpty(){if(!ensureData())return;window.insightlyxAudit?.("Remove empty rows",{datasetName:originalName});saveHistory();let before=rows.length;rows=rows.filter(r=>!r.every(missing));renderAll();localSave();toast(`${before-rows.length} empty rows removed.`)}
function trimText(){if(!ensureData())return;window.insightlyxAudit?.("Trim text",{datasetName:originalName});saveHistory();rows=rows.map(r=>r.map(v=>typeof v==="string"?v.trim():v));renderAll();localSave();toast("Text spaces trimmed.")}
function addRow(){if(!ensureData())return;window.insightlyxAudit?.("Add row",{datasetName:originalName});saveHistory();rows.push(headers.map(()=> ""));renderTable();renderOverview();localSave()}
function addColumn(){if(!ensureData())return;window.insightlyxAudit?.("Add column",{datasetName:originalName});let name=prompt("New column name:","New column");if(!name)return;name=name.trim();if(!name)return;if(headers.some(h=>h.toLowerCase()===name.toLowerCase()))return toast("Column already exists.");saveHistory();headers.push(name);rows.forEach(r=>r.push(""));renderAll();localSave()}
function renameColumn(c){window.insightlyxAudit?.("Rename column",{datasetName:originalName,column:headers[c]});if(!Number.isInteger(c)||c<0||c>=headers.length)return;let old=headers[c],name=prompt("Rename column:\n\nThis changes only the column heading, not the values inside it.",old);if(name===null)return;name=name.trim();if(!name)return toast("Column name cannot be empty.");if(headers.some((h,i)=>i!==c&&h.toLowerCase()===name.toLowerCase()))return toast("Another column already uses that name.");saveHistory();headers[c]=name;renderAll();localSave();toast(`Column renamed to ${name}.`)}
function download(name,content,type){window.insightlyxSaveArtifact?.(name,String(content),type);let blob=new Blob([content],{type}),a=document.createElement("a");a.href=URL.createObjectURL(blob);a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),1000)}
function csvText(dataHeaders,dataRows){const q=v=>{let s=String(v??"");return /[",\n\r]/.test(s)?'"'+s.replace(/"/g,'""')+'"':s};return [dataHeaders.map(q).join(","),...dataRows.map(r=>r.map(q).join(","))].join("\r\n")}
function exportCsv(){if(!ensureData())return;window.insightlyxAudit?.("CSV export",{datasetName:originalName,rowCount:rows.length});download(safeName(originalName)+".cleaned.csv",csvText(headers,rows),"text/csv;charset=utf-8")}
window.insightlyxSaveArtifact=(name,content,type)=>{const uid=window.insightlyxUid?.();if(!uid)return;window.insightlyxSaveReport?.(name,String(content),type);try{const key="insightlyx-artifacts:"+uid;let list=JSON.parse(localStorage.getItem(key)||"[]");list.unshift({name,content,type,createdAt:new Date().toISOString()});localStorage.setItem(key,JSON.stringify(list.slice(0,5)))}catch(e){console.warn("Local report copy unavailable; cloud save was still requested",e)}};
function safeName(n){return (n||"dataset").replace(/\.[^.]+$/,"").replace(/[^\w-]+/g,"_")}
function runPivot(){if(!ensureData())return;window.insightlyxAudit?.("Pivot analysis",{datasetName:originalName,aggregation:$("#pivotAgg").value});let g=+$("#pivotGroup").value,v=+$("#pivotValue").value,agg=$("#pivotAgg").value,map=new Map();rows.forEach(r=>{let key=missing(r[g])?"(Missing)":String(r[g]),val=r[v];if(!map.has(key))map.set(key,[]);if(agg==="count")map.get(key).push(1);else if(numeric(val))map.get(key).push(Number(val))});pivotRows=[...map.entries()].map(([k,a])=>[k,agg==="count"?a.length:agg==="sum"?a.reduce((x,y)=>x+y,0):agg==="average"?(a.length?a.reduce((x,y)=>x+y,0)/a.length:null):agg==="min"?(a.length?Math.min(...a):null):(a.length?Math.max(...a):null)]).sort((a,b)=>(b[1]||0)-(a[1]||0));$("#pivotResult").innerHTML='<table class="data-table"><thead><tr><th>'+esc(headers[g])+'</th><th>'+agg.toUpperCase()+' of '+esc(headers[v])+'</th></tr></thead><tbody>'+pivotRows.map(r=>`<tr><td>${esc(r[0])}</td><td>${fmt(r[1])}</td></tr>`).join("")+'</tbody></table>'; }
function buildChart(){window.insightlyxAudit?.("Chart generated",{datasetName:originalName,chartType:$("#chartType").value});
 if(!ensureData())return;if(!window.Chart)return toast("Chart library could not load. Check internet.");
 const type=$("#chartType").value,l=+$("#chartLabel").value,v=+$("#chartValue").value,agg=$("#chartAgg")?.value||"count",circular=type==="pie"||type==="doughnut";
 if(agg!=="count" && isIdentifierColumn(headers[v]))return toast("This looks like an ID / reference column. IDs should not be added or averaged. Choose Count records, or select a genuine numeric measure such as Amount, Sales or Age.");
 if(agg!=="count" && !rows.some(r=>numeric(r[v])))return toast("Sum and Average need a numeric measure column. Choose Count records for text or ID fields.");
 if(type==="scatter"){if(!rows.some(r=>numeric(r[l]))||!rows.some(r=>numeric(r[v])))return toast("Scatter plot needs two numeric columns (for example Age and Income). PAN/UAN/IDs are not suitable.");const points=rows.filter(r=>numeric(r[l])&&numeric(r[v])).slice(0,1000).map(r=>({x:Number(r[l]),y:Number(r[v])}));if(!points.length)return toast("Scatter plot needs numeric values in both selected columns.");if(chart)chart.destroy();$("#chartEmpty").style.display="none";$("#chartHeading").textContent=`Scatter plot · ${headers[l]} vs ${headers[v]}`;chart=new Chart($("#mainChart"),{type:"scatter",data:{datasets:[{label:`${headers[v]} vs ${headers[l]}`,data:points,backgroundColor:"#7467ee",pointRadius:4}]},options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{display:true}},scales:{x:{title:{display:true,text:headers[l]}},y:{title:{display:true,text:headers[v]}}}}});return}
 const groups=new Map();rows.forEach(r=>{const k=missing(r[l])?"(Missing)":String(r[l]);if(!groups.has(k))groups.set(k,[]);if(agg==="count")groups.get(k).push(1);else if(numeric(r[v]))groups.get(k).push(Number(r[v]))});
 const entries=[...groups.entries()].slice(0,40);if(!entries.length)return toast("No categories available.");
 const vals=entries.map(([_,a])=>agg==="count"?a.length:agg==="sum"?a.reduce((x,y)=>x+y,0):a.length?a.reduce((x,y)=>x+y,0)/a.length:0);
 if(!vals.some(x=>x>0))return toast("No usable numeric values. Choose Count records or a numeric value column.");
 const labels=entries.map(x=>x[0]),palette=["#6C5CE7","#26A6A1","#F2A65A","#4F86C6","#E76F91","#8B75D7","#54B4D3","#A3B95A","#D18BCE","#E0B44F","#668A9E","#D77A56"];
 if(chart)chart.destroy();$("#chartEmpty").style.display="none";const label=agg==="count"?"Record count":agg==="sum"?`Sum of ${headers[v]}`:`Average ${headers[v]}`;
 $("#chartHeading").textContent=`${$("#chartType").selectedOptions[0].text} · ${headers[l]} · ${label}`;$("#chartGuidance").textContent=`Analysed ${rows.length.toLocaleString()} source records. Grouped by “${headers[l]}”; calculation: ${label}. Up to 40 categories are displayed. Missing category values are grouped as (Missing).`;
 chart=new Chart($("#mainChart"),{type,data:{labels,datasets:[{label,data:vals,backgroundColor:circular?labels.map((_,i)=>palette[i%palette.length]):"#6C5CE7",borderColor:circular?"#fff":"#5949d6",borderWidth:circular?2:0,borderRadius:type==="bar"?7:0,hoverOffset:circular?8:0,tension:.35}]},options:{responsive:true,maintainAspectRatio:false,animation:{duration:450},plugins:{legend:{display:circular,position:"bottom",labels:{usePointStyle:true,padding:16}}},scales:circular?{}:{x:{ticks:{maxRotation:35,autoSkip:true}},y:{beginAtZero:true}}}});
}
function renderReport(){if(!headers.length){$("#reportPreview").textContent="Import a dataset to generate a report preview.";return}let numericCols=headers.filter((h,i)=>valuesFor(i).some(numeric));$("#reportPreview").innerHTML=`<strong>${esc(originalName)}</strong><br>Records: ${rows.length.toLocaleString()} · Columns: ${headers.length}<br>Missing cells: ${countMissing()} · Duplicate rows: ${duplicateCount()}<br>Numeric columns detected: ${numericCols.length?numericCols.map(esc).join(", "):"None"}<br><br><b>Methodology:</b> Counts are calculated from the current in-memory dataset. Missing means blank, null or undefined. Duplicate rows are exact row matches. Statistical summaries exclude missing and non-numeric values where applicable.`}
function summaryReport(){if(!ensureData())return;window.insightlyxAudit?.("Analysis summary generated",{datasetName:originalName});let lines=[`Insightlyx Analysis Summary`,`Dataset: ${originalName}`,`Generated: ${new Date().toISOString()}`,`Rows: ${rows.length}`,`Columns: ${headers.length}`,`Missing cells: ${countMissing()}`,`Duplicate rows: ${duplicateCount()}`,"","COLUMN SUMMARY"];headers.forEach((h,i)=>{let s=stats(i);lines.push(`${h}: type=${valuesFor(i).every(numeric)?"numeric":"mixed/text"}, count=${s.count}, missing=${s.missing}, unique=${s.unique}, mean=${fmt(s.mean)}, median=${fmt(s.median)}, mode=${s.mode??"—"}`)});lines.push("","Methodology: descriptive statistics use available numeric values; mean and population standard deviation are calculated over non-missing numeric entries. This report is descriptive and does not establish causation.");download("insightlyx_analysis_summary.txt",lines.join("\n"),"text/plain")}
function localSave(){try{const uid=window.insightlyxUid?.();if(!uid)return;snapshotActiveSheet();localStorage.setItem("insightlyx-project:"+uid,JSON.stringify({version:3,sheets,activeSheetId,headers,rows,originalName}))}catch(e){toast("Browser storage is full. Export a backup.")}}
function loadLocal(){try{const uid=window.insightlyxUid?.();if(!uid)return;let x=JSON.parse(localStorage.getItem("insightlyx-project:"+uid));if(x?.sheets?.length){sheets=x.sheets;const s=sheets.find(z=>z.id===x.activeSheetId);activeSheetId=s?.id||null;if(s){headers=clone(s.headers||[]);rows=clone(s.rows||[]);originalName=s.originalName||s.name||"Saved project";$("#datasetName").textContent=originalName}else{headers=[];rows=[];originalName="dataset";$("#datasetName").textContent="No sheet open"}renderAll()}else if(x&&x.headers&&x.rows){headers=x.headers;rows=x.rows;originalName=x.originalName||"Saved project";const s={id:makeId(),name:"Sheet 1",headers:clone(headers),rows:clone(rows),originalName};sheets=[s];activeSheetId=s.id;$("#datasetName").textContent=originalName;renderAll();localSave()}else renderAll()}catch(e){console.warn("Could not restore workspace",e)}}
function go(page){$$(".page").forEach(p=>p.classList.toggle("active",p.id==="page-"+page));$$(".nav-item").forEach(b=>b.classList.toggle("active",b.dataset.page===page));$("#pageTitle").textContent=({overview:"Overview",editor:"Data Editor",cleaning:"Data Cleaning",analysis:"Statistics Lab",pivot:"Pivot Analysis",charts:"Visualization Studio",python:"Python Lab",sql:"SQL Playground",reports:"Reports & Export",help:"Help Centre",profile:"My Profile",history:"My History",reviews:"Reviews",admin:"Admin Dashboard"})[page]||page;$("#sidebar").classList.remove("open");if(page==="editor")renderTable();if(page==="cleaning")renderCleaning();if(page==="analysis")renderStats();if(page==="reports")renderReport()}
window.goPage=go;
const helpTopics=[
["Getting started","Import a file, inspect its columns and begin exploring. Supported file formats in this starter are CSV, XLSX, XLS, JSON and TXT. Excel and chart libraries load from a CDN, so an internet connection is needed for those features."],
["Spreadsheet editing","Open Data Editor and click any cell to edit its value. Use Add row or Add column to extend the table. Search filters visible rows. Click the ↕ icon in a column header to sort ascending. Export a CSV to preserve your edits."],
["Missing values","A missing value is a blank cell, null or undefined value. The Cleaning Lab scans every cell and highlights missing values in the editor. Choose a column and a treatment: mean, median, mode, zero, custom value or delete rows with a missing value in that column."],
["Mean, median and mode","Mean is the arithmetic average and can be influenced by extreme values. Median is the middle sorted value and is more robust to outliers. Mode is the most frequent value and is useful for categorical data. Check the distribution and business meaning before imputing."],
["Duplicates and empty rows","An exact duplicate row matches every field in another row. Remove duplicate rows keeps the first occurrence. Empty rows contain no values in any column. Always review whether repeated rows are truly accidental before deleting."],
["Descriptive statistics","Count is the number of available values. Mean is the arithmetic average. Median is the middle value. Mode is the most frequent value. Range is max minus min. Variance and standard deviation describe spread. This prototype calculates population variance."],
["Pivot analysis","Choose a grouping field, a measure field and an aggregation. The result summarizes the measure for each group. Sum adds numeric values, count counts records, average calculates the mean, and min/max return extremes. This is a single-dimension pivot in the starter."],
["Charts","Choose a chart type and category/value columns. Bar and line charts summarize numeric values by category; pie and donut charts show category contributions; scatter plots compare two numeric columns. For scatter plots, both selected columns must be numeric."],
["Python Lab","Load the Pyodide runtime, then run Python code in the editor. Your current dataset is passed as a Pandas DataFrame named df. Use print() to display results. Runtime loading requires internet. This browser runtime has package and memory limits."],
["SQL Playground","A SQL editor is shown, but query execution is not connected in this starter build. A real DuckDB-Wasm integration is required before SQL results can be trusted. Do not treat the example SQL as executed."],
["Reports and accuracy","CSV and JSON exports contain the current dataset. The analysis summary lists actual row counts, missing values, duplicates and descriptive statistics. PDF export uses the browser print dialog. Always check filters, data types, missingness and methodology before sharing."],
["Privacy and storage","Raw uploaded datasets and working sheets stay in this browser under your account-specific local storage key. Account profiles, activity and small exported report files are stored in Firebase Firestore under account security rules. Report exports above the cloud size limit remain local downloads. Browser storage is not a secure backup and can be cleared by the browser. Do not use shared devices for confidential data."]
];
function renderHelp(filter=""){let arr=helpTopics.filter(x=>(x[0]+" "+x[1]).toLowerCase().includes(filter.toLowerCase()));$("#helpMenu").innerHTML=arr.map((x,i)=>`<button data-help="${helpTopics.indexOf(x)}">${esc(x[0])}</button>`).join("");$$("[data-help]").forEach(b=>b.onclick=()=>showHelp(+b.dataset.help));if(arr.length)showHelp(helpTopics.indexOf(arr[0]));else $("#helpArticle").innerHTML="<h2>No topics found</h2><p>Try another search term.</p>"}
function showHelp(i){let x=helpTopics[i];$$("[data-help]").forEach(b=>b.classList.toggle("active",+b.dataset.help===i));$("#helpArticle").innerHTML=`<div class="eyebrow">INSIGHTLYX GUIDE · ${String(i+1).padStart(2,"0")}</div><h2>${esc(x[0])}</h2><p>${esc(x[1])}</p><h3>Recommended workflow</h3><ol><li>Keep an untouched copy of the original dataset.</li><li>Check column names, data types and missing values.</li><li>Apply one operation at a time and verify its result.</li><li>Record assumptions and export a new version.</li></ol><h3>Good practice</h3><p>Choose an operation based on the data and the question you are trying to answer. Do not assume that an automated result is always appropriate.</p>`}
async function loadPython(){
  const status=$("#pythonStatus"), output=$("#pythonOutput");
  if(pyodide){status.textContent="Python ready · Pandas loaded";output.textContent="Python runtime and Pandas are ready. The active sheet is available as df.";toast("Python runtime ready.");return}
  status.textContent="Loading Python + Pandas…";
  output.textContent="Loading Pyodide, then installing/loading Pandas and NumPy. Please wait…";
  $("#loadPython").disabled=true;
  try{
    if(!window.loadPyodide){
      let script=document.querySelector('script[data-pyodide-loader="true"]');
      if(!script){
        script=document.createElement("script");
        script.src="https://cdn.jsdelivr.net/pyodide/v0.26.2/full/pyodide.js";
        script.dataset.pyodideLoader="true";
        document.head.appendChild(script);
      }
      await new Promise((resolve,reject)=>{
        if(window.loadPyodide){resolve();return}
        script.addEventListener("load",resolve,{once:true});
        script.addEventListener("error",()=>reject(new Error("Could not download Pyodide. Check your internet connection and reload the page.")),{once:true});
      });
    }
    const runtime=await loadPyodide();
    await runtime.loadPackage(["pandas","numpy"]);
    await runtime.runPythonAsync("import pandas as pd\nimport numpy as np\nprint('Pandas', pd.__version__)");
    pyodide=runtime;
    status.textContent="Python ready · Pandas loaded";
    output.textContent="Python and Pandas are ready. Import a dataset (or keep the current sheet active), then run the starter code.";
    toast("Python + Pandas loaded.");
  }catch(e){
    pyodide=null;
    status.textContent="Load failed";
    output.textContent="Python setup failed:\n"+String(e)+"\n\nCheck internet, then click Load Python runtime again.";
    toast("Python/Pandas could not be loaded.");
  }finally{$("#loadPython").disabled=false}
}
async function runPython(){
  window.insightlyxAudit?.("Python code executed",{datasetName:originalName,code:$("#pythonCode").value.slice(0,1500)});
  if(!pyodide){$("#pythonOutput").textContent="Python is not ready yet. Click Load Python runtime and wait for 'Python ready · Pandas loaded'.";return toast("Load Python runtime first.")}
  if(!ensureData())return;
  const button=$("#runPython");button.disabled=true;
  try{
    const csv=csvText(headers,rows);
    pyodide.globals.set("_csv_text",csv);
    await pyodide.runPythonAsync("import pandas as pd, numpy as np, io\ndf = pd.read_csv(io.StringIO(_csv_text))");
    const code=$("#pythonCode").value;
    const wrapped=`import sys, io\n_buf=io.StringIO()\n_old=sys.stdout\nsys.stdout=_buf\ntry:\n${code.split("\n").map(x=>"    "+x).join("\n")}\nfinally:\n    sys.stdout=_old\n_buf.getvalue()`;
    const result=await pyodide.runPythonAsync(wrapped);
    $("#pythonOutput").textContent=String(result||"(Code executed successfully. No printed output.)");
  }catch(e){$("#pythonOutput").textContent="Python execution error:\n"+String(e)}
  finally{button.disabled=false}
}
async function loadSqlEngine(){
  const status=$("#sqlStatus"), output=$("#sqlOutput");
  if(sqlConnection){status.textContent="DuckDB ready";output.textContent="SQL engine is ready. The current sheet will be synced whenever you run a query.";toast("SQL engine ready.");return}
  if(sqlLoading)return sqlLoading;
  status.textContent="Loading DuckDB…";output.textContent="Downloading DuckDB-Wasm. The first load needs internet…";
  $("#loadSql").disabled=true;
  sqlLoading=(async()=>{
    try{
      const duckdb=await import("https://cdn.jsdelivr.net/npm/@duckdb/duckdb-wasm@1.29.0/+esm");
      const bundles=duckdb.getJsDelivrBundles();
      const bundle=await duckdb.selectBundle(bundles);
      // Browser Workers must be created from the page's origin. Wrap the CDN
      // worker in a Blob URL, as recommended by the DuckDB-Wasm documentation.
      const workerUrl=URL.createObjectURL(
        new Blob([`importScripts("${bundle.mainWorker}");`],{type:"text/javascript"})
      );
      const worker=new Worker(workerUrl);
      const logger=new duckdb.ConsoleLogger();
      const db=new duckdb.AsyncDuckDB(logger,worker);
      try{
        await db.instantiate(bundle.mainModule,bundle.pthreadWorker);
      }finally{
        URL.revokeObjectURL(workerUrl);
      }
      sqlDuckDB=db;
      sqlConnection=await db.connect();
      status.textContent="DuckDB ready";
      output.textContent="DuckDB-Wasm is ready. Run a query; your active sheet will be registered as table 'dataset'.";
      toast("SQL engine ready.");
    }catch(e){
      sqlDuckDB=null;sqlConnection=null;
      status.textContent="Load failed";
      output.textContent="SQL engine setup failed:\n"+String(e)+"\n\nCheck internet and browser support, then click Load SQL engine again.";
      toast("Could not load DuckDB.");
    }finally{$("#loadSql").disabled=false;sqlLoading=null}
  })();
  return sqlLoading;
}
function renderSqlRows(result){
  const host=$("#sqlResultTable");
  // DuckDB-Wasm returns an Arrow Table; its schema is an Arrow Schema
  // object, so column definitions are in schema.fields (not schema itself).
  const schema=result.schema;
  const fields=Array.isArray(schema)?schema:(Array.isArray(schema?.fields)?schema.fields:[]);
  let names=fields.map(field=>typeof field==="string"?field:field.name);
  const data=result.toArray().map(row=>row&&typeof row.toJSON==="function"?row.toJSON():row);
  if(!names.length&&data.length) names=Object.keys(data[0]);
  if(!data.length){host.innerHTML='<p class="notice">Query executed successfully. No rows returned.</p>';return}
  host.innerHTML='<div style="overflow:auto;max-height:360px"><table class="data-table"><thead><tr>'+names.map(n=>`<th>${esc(n)}</th>`).join("")+'</tr></thead><tbody>'+
    data.map(row=>'<tr>'+names.map(n=>`<td>${esc(row[n]===null||row[n]===undefined?"":String(row[n]))}</td>`).join("")+'</tr>').join("")+
    '</tbody></table></div><p class="muted" style="padding:8px 12px;font-size:11px">Rows returned: '+data.length+'</p>';
}
async function runSql(){
  window.insightlyxAudit?.("SQL query executed",{datasetName:originalName,query:$("#sqlCode").value.slice(0,1500)});
  if(!sqlConnection){$("#sqlOutput").textContent="SQL engine is not ready. Click Load SQL engine and wait for 'DuckDB ready'.";return toast("Load SQL engine first.")}
  if(!ensureData())return;
  const query=$("#sqlCode").value.trim();
  if(!query){$("#sqlOutput").textContent="Enter a SQL query first.";return}
  const button=$("#runSql");button.disabled=true;$("#sqlOutput").textContent="Syncing the active sheet and executing query…";$("#sqlResultTable").innerHTML="";
  try{
    const fileName="insightlyx_active_"+Date.now()+".csv";
    await sqlDuckDB.registerFileText(fileName,csvText(headers,rows));
    await sqlConnection.query(`CREATE OR REPLACE TABLE dataset AS SELECT * FROM read_csv_auto('${fileName}', header=true)`);
    const result=await sqlConnection.query(query);
    renderSqlRows(result);
    $("#sqlOutput").textContent="Query executed successfully.";
  }catch(e){$("#sqlOutput").textContent="SQL execution error:\n"+String(e)}
  finally{button.disabled=false}
}
function bind(){ $$("#navigation .nav-item").forEach(b=>b.onclick=()=>go(b.dataset.page));$$("[data-go]").forEach(b=>b.onclick=()=>go(b.dataset.go));$("#mobileMenu").onclick=()=>$("#sidebar").classList.toggle("open");["topImport","heroImport"].forEach(id=>$("#"+id).onclick=()=>{if(!window.insightlyxRequireAuth?.("editor"))return;$("#fileInput").click()});$("#dropzone").onclick=e=>{if(!window.insightlyxRequireAuth?.("editor"))return;if(e.target.tagName!=="INPUT")$("#fileInput").click()};$("#dropzone").ondragover=e=>{e.preventDefault();$("#dropzone").style.borderColor="#6757e8"};$("#dropzone").ondrop=e=>{e.preventDefault();if(!window.insightlyxRequireAuth?.("editor"))return;importFile(e.dataTransfer.files[0])};$("#fileInput").onchange=e=>{if(!window.insightlyxRequireAuth?.("editor"))return;importFile(e.target.files[0])};$("#tableSearch").oninput=renderTable;$("#newSheet").onclick=createSheet;$("#closeSheet").onclick=closeSheet;$("#importSheet").onclick=()=>{if(!window.insightlyxRequireAuth?.("editor"))return;$("#fileInput").click()};$("#renameSheet").onclick=renameSheet;$("#deleteSheet").onclick=deleteSheet;$("#addRow").onclick=addRow;$("#addColumn").onclick=addColumn;$("#deleteColumn").onclick=deleteColumn;$("#profileDataset").onclick=renderDatasetProfile;$("#downloadCsv").onclick=exportCsv;$("#undoBtn").onclick=undo;$("#undoCleaning").onclick=undo;$("#applyMissing").onclick=applyMissing;$("#missingMethod").onchange=()=>$("#customValueWrap").classList.toggle("hidden",$("#missingMethod").value!=="text");$("#removeDuplicates").onclick=removeDuplicates;$("#removeEmptyRows").onclick=removeEmpty;$("#trimText").onclick=trimText;$("#refreshQuality").onclick=renderCleaning;$("#statsColumn").onchange=renderStats;$("#refreshStats").onclick=renderStats;$("#runPivot").onclick=runPivot;$("#exportPivot").onclick=()=>pivotRows.length?download("insightlyx_pivot.csv",csvText(["Group","Value"],pivotRows),"text/csv"):toast("Create a pivot first.");$("#buildChart").onclick=buildChart;$("#chartType").onchange=()=>{if(["pie","doughnut"].includes($("#chartType").value))$("#chartAgg").value="count"};$("#downloadChart").onclick=()=>{if(!chart)return toast("Generate a chart first.");let a=document.createElement("a");a.href=chart.toBase64Image();a.download="insightlyx-chart.png";window.insightlyxSaveArtifact?.(a.download,a.href,"image/png");a.click()};$("#loadPython").onclick=loadPython;$("#runPython").onclick=runPython;$("#clearPython").onclick=()=>$("#pythonOutput").textContent="";$("#loadSql").onclick=loadSqlEngine;$("#insertSql").onclick=()=>$("#sqlCode").value=`SELECT Category, SUM(TRY_CAST(Revenue AS DOUBLE)) AS total_revenue
FROM dataset
GROUP BY Category
ORDER BY total_revenue DESC;`;$("#runSql").onclick=runSql;$("#reportCsv").onclick=exportCsv;$("#reportJson").onclick=()=>ensureData()&&download(safeName(originalName)+".json",JSON.stringify(rows.map(r=>Object.fromEntries(headers.map((h,i)=>[h,r[i]]))),null,2),"application/json");$("#reportSummary").onclick=summaryReport;$("#printReport").onclick=()=>{if(!ensureData())return;let w=window.open("","_blank");w.document.write(`<html><head><title>Insightlyx Report</title><style>body{font:14px Arial;padding:35px}h1{color:#363477}table{border-collapse:collapse}td,th{border:1px solid #ddd;padding:8px;text-align:left}</style></head><body><h1>Insightlyx Analysis Report</h1><p>${esc(originalName)}</p><p>Rows: ${rows.length} · Columns: ${headers.length} · Missing cells: ${countMissing()} · Duplicate rows: ${duplicateCount()}</p><p>Generated ${new Date().toLocaleString()}. Descriptive summary; validate assumptions before decisions.</p><table><tr><th>Column</th><th>Count</th><th>Missing</th><th>Mean</th><th>Median</th></tr>${headers.map((h,i)=>{let s=stats(i);return `<tr><td>${esc(h)}</td><td>${s.count}</td><td>${s.missing}</td><td>${fmt(s.mean)}</td><td>${fmt(s.median)}</td></tr>`}).join("")}</table><script>window.print()<\/script></body></html>`);w.document.close()};$("#helpSearch").oninput=e=>renderHelp(e.target.value)}

// Require an account for actions that import, change, calculate, execute, or export user data.
document.addEventListener("click",e=>{
 const protectedPages={newSheet:"editor",renameSheet:"editor",deleteSheet:"editor",addRow:"editor",addColumn:"editor",deleteColumn:"editor",profileDataset:"overview",downloadCsv:"editor",undoBtn:"editor",undoCleaning:"cleaning",applyMissing:"cleaning",removeDuplicates:"cleaning",removeEmptyRows:"cleaning",trimText:"cleaning",refreshQuality:"cleaning",refreshStats:"analysis",runPivot:"pivot",exportPivot:"pivot",buildChart:"charts",downloadChart:"charts",loadPython:"python",runPython:"python",clearPython:"python",loadSql:"sql",insertSql:"sql",runSql:"sql",reportCsv:"reports",reportJson:"reports",reportSummary:"reports",printReport:"reports"};
 const target=e.target.closest("button,[role=button]");
 if(!target||!protectedPages[target.id])return;
 if(!window.insightlyxRequireAuth?.(protectedPages[target.id])){e.preventDefault();e.stopImmediatePropagation();}
},true);

window.insightlyxLoadUserWorkspace=()=>{headers=[];rows=[];sheets=[];activeSheetId=null;originalName="dataset";history=[];renderAll();loadLocal()};
window.insightlyxResetWorkspace=()=>{headers=[];rows=[];sheets=[];activeSheetId=null;originalName="dataset";history=[];if(chart){chart.destroy();chart=null}renderAll()};
bind();renderHelp();if(!headers.length)renderAll();
