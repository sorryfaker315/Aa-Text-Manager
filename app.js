(async function(){
"use strict";
// Excel 模板固定列序。变更填写、复制及导出使用此顺序。
const allColumns = ["ID", "模块", "Korean", "English US", "Spanish (Mexico)", "French (Canada)", "Portuguese (Brazil)", "Chinese (Simplified, China)", "Japanese", "English AU", "English UK", "German", "French (France)", "Italian", "Spanish (Spain)", "Portuguese (Portugal)", "Romanian", "Dutch", "Danish", "Swedish", "Norwegian", "Polish", "Czech", "Slovak", "Russian", "Ukrainian", "Slovene", "Croatian", "Bulgarian", "Lithuanian", "Latvian", "Greek", "Finnish", "Estonian", "Hungarian", "Turkish", "Arabic", "Hindi", "Bengali", "Marathi", "Telugu", "Tamil", "Gujarati", "Kannada", "Oriya", "Malayalam", "Punjabi", "Chinese (Traditional, Taiwan)", "Indonesian", "Malay", "Vietnamese", "Thai", "Persian", "Hebrew", "Kazakh", "Uzbek"];
const languageKeys = new Map([
  ["Chinese (Simplified, China)", "zh"], ["English US", "en"], ["Korean", "ko"], ["German", "de"],
]);
const missingIdModule = "缺少ID";
function validateAddedModuleNames(existing, additions){
 const key=name=>name.normalize("NFKC").trim().toLowerCase();
 const names=new Map(), errors=new Set();
 function remember(name){
   const k=key(name);
   if(!names.has(k))names.set(k,new Set());
   names.get(k).add(name);
 }
 existing.forEach(remember);
 for(const name of additions){
   const k=key(name), matches=names.get(k);
   if(k===key(missingIdModule)) errors.add("「"+name+"」是系统保留名称，请换一个模块名。");
   else if(matches)errors.add(matches.size===1&&matches.has(name)?"模块「"+name+"」已存在或重复填写。":"模块「"+name+"」与「"+[...matches].join("」、「")+"」重名，请修改新增或改名的模块。");
   remember(name);
 }
 if(errors.size)throw Error([...errors].join("\n"));
}
  const allNames = [
    "韩语","美式英语","西班牙语（墨西哥）","法语（加拿大）","葡萄牙语（巴西）","简体中文","日语","澳式英语","英式英语",
    "德语","法语（法国）","意大利语","西班牙语（西班牙）","葡萄牙语（葡萄牙）","罗马尼亚语","荷兰语","丹麦语","瑞典语","挪威语",
    "波兰语","捷克语","斯洛伐克语","俄语","乌克兰语","斯洛文尼亚语","克罗地亚语","保加利亚语","立陶宛语","拉脱维亚语","希腊语",
    "芬兰语","爱沙尼亚语","匈牙利语","土耳其语","阿拉伯语","印地语","孟加拉语","马拉地语","泰卢固语","泰米尔语","古吉拉特语",
    "卡纳达语","奥里亚语","马拉雅拉姆语","旁遮普语","繁体中文（台湾）","印度尼西亚语","马来语","越南语","泰语","波斯语","希伯来语",
    "哈萨克语","乌兹别克语",
  ];
const scope="word-workbench:"+location.pathname.replace(/index[.]html$/, "")+":";
const rootKey=scope+"current",draftVersion="初始化中";
const projectEntryKey=scope+"v1-project-entry";
const db=await new Promise((resolve,reject)=>{
 const req=indexedDB.open(scope+"word-platform-v1",1);
 req.onupgradeneeded=()=>["projects","workspaces"].forEach(n=>req.result.createObjectStore(n));
 req.onerror=()=>reject(req.error);req.onsuccess=()=>resolve(req.result);
});
function readStore(name,key){
 return new Promise((resolve,reject)=>{
 const store=db.transaction(name).objectStore(name),req=key===undefined?store.getAll():store.get(key);
 req.onsuccess=()=>resolve(req.result);req.onerror=()=>reject(req.error);
 });
}
function commitProject(id,revision,change){
 return new Promise((resolve,reject)=>{
 const tx=db.transaction(["projects","workspaces"],"readwrite"),meta=tx.objectStore("projects"),work=tx.objectStore("workspaces");
 const a=meta.get(id),b=work.get(id);
 let result,error;
 tx.oncomplete=()=>resolve(result);
 tx.onabort=()=>reject(error||tx.error||Error("保存失败"));
 b.onsuccess=()=>{
 try{
 if((b.result?.revision??null)!==revision)throw Error("项目数据已更新，请刷新后再操作。");
 const pair=change(a.result,b.result);
 if(!pair){
  meta.delete(id);
  work.delete(id);
  return;
 }
 const [info,w]=pair;
 info.id=id;info.updated=new Date().toISOString();
 info.revision=w.revision;info.stats=metrics(w.document);
 meta.put(info,id);work.put(w,id);result=w;
 }catch(e){error=e;tx.abort()}
 };
 });
}
let catalog=await readStore("projects");
const reloadPage=performance.getEntriesByType("navigation")[0]?.type==="reload";
const project=reloadPage?catalog.find(x=>x.id===sessionStorage.getItem(rootKey)&&x.status==="active"):null;
const generic=!!project,configuredSources=generic,configuredIds=generic;
const fullOrder=allColumns.slice(2).map(k=>languageKeys.get(k)??k);
const langName=k=>allNames[fullOrder.indexOf(k)]||k;
const mainCodes=configuredSources?project.primary:["zh","en","ko"];
const sourceCodes=configuredSources?[...new Set([project.source,...mainCodes])]:["zh","en","ko"];
const sourceTitles=configuredSources?sourceCodes.map(langName):["中文","美式英语","韩文"];
const prioritize=keys=>[...new Set(["zh","en","ko",...keys])].filter(k=>keys.includes(k));
const orderedCodes=prioritize(fullOrder);
const columns=[...allColumns.slice(0,2),...orderedCodes.filter(k=>(!generic||project.langs.includes(k))&&!project?.paused?.includes(k)).map(k=>allColumns[fullOrder.indexOf(k)+2])];
const orderedSources=prioritize(sourceCodes);
const orderedTitles=orderedSources.map(k=>sourceTitles[sourceCodes.indexOf(k)]);
const maintainedLanguageCodes=project?.langs??mainCodes;
const ticketPrefix=project?.prefix??"APP";
let navigating=false;
function metrics(d){
 const m=d.branches.find(b=>isMainBranch(b.name)),base=m?.sheet||d.initial||d.releases.find(r=>r.version===m?.bound);
 let count=base?.rows.length||0;
 for(const e of m?.wordEdits||[])if(e.version===m.bound&&e.baseAt===base?.at)count+=e.removed?(e.added?0:-1):Number(!!e.added);
 return {count,modules:d.modules.filter(v=>v.name!==missingIdModule).length,versions:d.releases.length,branches:d.branches.length,version:m?.bound||"未绑定"};
}
function logEvent(w,action){
 (w.document.log??=[]).unshift({action,at:new Date().toISOString(),actor:"本机管理员"});
 w.revision++;
}
function basicWorkspace(modules){
 return {revision:0,user:{id:"local-v5",name:"本机管理员"},role:"manager",capabilities:{manageBranches:true},document:{modules,branches:[],releases:[],changeRequests:[],wordActivity:[],log:[]}};
}
function enterProject(id,view="home"){
 if(queuedWrites)return notice("请等待当前操作完成");
 if(project&&(workbench.hasUnsaved()||workbench.hasUnsavedNotes()||changeWorkflow.hasUnsaved())){
 if(!confirm("有未保存内容。切换将取消清空预览，表单草稿仅在当前标签页暂存。继续切换？"))return;
 }
 if(project)savePageState();
 navigating=true;
 if(id){
  sessionStorage.setItem(rootKey,id);
  sessionStorage.setItem(projectEntryKey,view==="addWords"?"add:"+id:id);
 }else{
  sessionStorage.removeItem(rootKey);
  sessionStorage.removeItem(projectEntryKey);
 }
 location.reload();
}
function customIds(rows,targets){
 const used=[...Object.keys(state.reservedWordIds||{}),...state.releases.flatMap(v=>v.rows.map(r=>r.id)),...state.branches.flatMap(t=>workbench.effectiveRelease(state,t)?.rows.map(r=>r.id)||[]),...state.changeRequests.map(t=>t.id),...(state.retired||[]).map(x=>x.row.id),...rows.map(x=>x.row.id)].filter(Boolean).map(s=>s.trim().toUpperCase());
 const next=new Map();
 return rows.filter(x=>!x.row.id?.trim()).map(({row,index})=>{
 const mod=state.modules.find(m=>m.name.toLowerCase()===row.module?.trim().toLowerCase());
 const code=mod?.moduleCode||("M"+String(state.modules.indexOf(mod)+1).padStart(3,"0"));
 const head=project.prefix+"_"+code+"_";
 const pool=head.toUpperCase();if(!next.has(pool)){
 let n=Number(project.start);
 for(const id of used)if(id.startsWith(head.toUpperCase())){
 const m=/^([0-9]+)(_|$)/.exec(id.slice(head.length));if(m)n=Math.max(n,Number(m[1])+1);
 }
 next.set(pool,n);
 }
 const serial=next.get(pool);next.set(pool,serial+1);
 const recommendation=mod&&Number.isSafeInteger(serial)?head+String(serial).padStart(project.digits,"0")+(project.suffix?"_"+project.suffix:""):"";
 return {index,module:mod?.name||row.module||"",recommendation};
 });
}
const languageOrder = columns.slice(2).map((label) => languageKeys.get(label) ?? label);
const maintainedLanguageOrder = languageOrder.filter((code) => maintainedLanguageCodes.includes(code));
const uxNames={uxTitle:"UX页面标题",uxId:"UX页面ID",uxType:"文言类型",uxDescription:"Description"};
const uxKeys=Object.keys(uxNames), editableKeys=[...uxKeys,...languageOrder];
const rowFields=["id","module",...editableKeys],masterHeaders=[...columns.slice(0,2),...Object.values(uxNames),...columns.slice(2)];
const uxOptions=["Button","Title","Switch","Menu Option","Label","Input","Toast","Popup","Text","Text-Description","Banner","SWYS","TTS"];
const uxList=document.createElement("div");
uxList.id="uxTypes33";uxList.className="grid-options";uxList.popover="auto";
document.body.append(uxList);
let typeOwner;
function typeControl(attrs,value){
 return '<div class="grid-filter-control uxControl"><input class="type33" autocomplete="off" placeholder="输入或选择" '+attrs+' value="'+esc(value)+'"><button type="button" aria-label="展开文言类型" aria-expanded="false" popovertarget="uxTypes33" '+(attrs.includes(" disabled")?"disabled":"")+'>▾</button></div>';
}
function showTypes(input,typing){
 if(input.disabled||input.readOnly)return;
 const query=typing?input.value.trim().toLowerCase():"";
 const fill=()=>{
  uxList.replaceChildren();
  for(const name of uxOptions){
   if(!name.toLowerCase().includes(query))continue;
   const option=document.createElement("button");
   option.type="button";option.textContent=name;
   option.onclick=()=>{
    uxList.hidePopover();input.focus({preventScroll:true});
    input.value=name;input.dispatchEvent(new Event("input",{bubbles:true}));
   };
   uxList.append(option);
  }
  if(!uxList.children.length)uxList.innerHTML="<p>没有匹配项</p>";
  uxList.scrollTop=0;
 };
 if(typing&&typeOwner===input&&uxList.matches(":popover-open"))return fill();
 typeOwner=input;
 toggleChoicePopup(uxList,input,fill,!typing);
}
document.addEventListener("input",e=>{
 if(e.isTrusted&&e.target.matches("input.type33"))showTypes(e.target,true);
});
document.addEventListener("keydown",e=>{
 if(e.key==="ArrowDown"&&e.target.matches("input.type33")){
  e.preventDefault();
  if(uxList.matches(":popover-open")&&typeOwner===e.target)uxList.querySelector("button")?.focus();
  else showTypes(e.target,false);
 }
});
const hmiKey=scope+"hmi.hidden."+project?.id;
let hideHmi=false;
try{hideHmi=localStorage.getItem(hmiKey)==="1"}catch{}
document.body.classList.toggle("hmiOff",hideHmi);
function hmiToggle(){return '<label class="check35" title="显示 UX页面标题、UX页面ID、文言类型和 Description"><input type="checkbox" class="toggleHmi" '+(hideHmi?'':'checked')+'><span>HMI 信息</span></label>'}
document.addEventListener("click",e=>{
 const arrow=e.target.closest(".uxControl button");
 if(arrow){e.preventDefault();showTypes(arrow.previousElementSibling,false);return}
 if(!e.target.matches("input.toggleHmi"))return;
 hideHmi=!e.target.checked;document.body.classList.toggle("hmiOff",hideHmi);
 try{localStorage.setItem(hmiKey,hideHmi?"1":"0")}catch{}
 document.querySelectorAll("input.toggleHmi").forEach(b=>b.checked=!hideHmi);
 document.querySelector(".workbench")?.resizeHmi?.();
});
function uxSummary(branch,row,changes){
 return branch+" · "+(row.id||row.key)+" · "+changes.map(({code,before,after})=>uxNames[code]+"「"+(before||"空")+"」→「"+(after||"空")+"」").join("，");
}
function uxPatch(row){
 return Object.fromEntries(uxKeys.filter(k=>row.matchedValues? (row[k]??"")!==(row.matchedValues[k]??""):row[k]?.trim()).map(k=>[k,row[k]??""]));
}
function emptyLanguages() {
  return Object.fromEntries(languageOrder.map((field) => [field, ""]));
}
function makeTemplateRows(data) {
  const occurrences = new Map();
  return data.map((values) => {
    const row = Object.fromEntries(rowFields.map((field, index) => [field, values[index] ?? ""]));
    const signature = JSON.stringify([row.id, row.module]);
    const occurrence = (occurrences.get(signature) ?? 0) + 1;
    occurrences.set(signature, occurrence);
    return { key: JSON.stringify([row.id, row.module, occurrence]), ...row };
  });
}
function columnName(index) {
  let letter = "";
  for (let number = index + 1; number > 0; number = Math.floor((number - 1) / 26)) {
    letter = String.fromCharCode(65 + (number - 1) % 26) + letter;
  }
  return letter;
}
const spreadsheetNS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const relNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const packageNS = "http://schemas.openxmlformats.org/package/2006/relationships";
const xmlStart = '<?xml version="1.0" encoding="UTF-8"?>';
const escapeXml = (value) => String(value).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "")
  .replace(/[&<>]/g, (char) => ({ "&":"&amp;", "<":"&lt;", ">":"&gt;" })[char]).replace(/\r/g, "&#13;");
function crc32(bytes) {
  let crc = -1;
  for (const byte of bytes) {
    crc ^= byte;
    for (let bit = 0; bit < 8; bit++) crc = (crc >>> 1) ^ (-(crc & 1) & 0xedb88320);
  }
  return (crc ^ -1) >>> 0;
}
function makeZip(files) {
  const encoder = new TextEncoder();
  const chunks = [], directory = [];
  let offset = 0, directorySize = 0;
  function header(length, values) {
    const data = new Uint8Array(length);
    const view = new DataView(data.buffer);
    for (const [at, value, wide] of values) wide ? view.setUint32(at,value,true) : view.setUint16(at,value,true);
    return data;
  }
  for (const [name, content] of Object.entries(files)) {
    const path = encoder.encode(name), bytes = encoder.encode(content), crc = crc32(bytes);
    const local = header(30, [[0,0x04034b50,true],[4,20],[14,crc,true],[18,bytes.length,true],[22,bytes.length,true],[26,path.length]]);
    chunks.push(local,path,bytes);
    const central = header(46, [[0,0x02014b50,true],[4,20],[6,20],[16,crc,true],[20,bytes.length,true],[24,bytes.length,true],[28,path.length],[42,offset,true]]);
    directory.push(central,path);
    directorySize += central.length + path.length;
    offset += local.length + path.length + bytes.length;
  }
  const count = directory.length / 2;
  const end = header(22, [[0,0x06054b50,true],[8,count],[10,count],[12,directorySize,true],[16,offset,true]]);
  return new Blob([...chunks,...directory,end], {type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
}
function masterRows(rows) {
  return rows.map((row) => rowFields.map((field) => field === "module" && row.sourceModuleMissing ? "" : pausedFor(row.module,field)?"":row[field] ?? ""));
}
function createWorkbook(rows) {
  return createTableWorkbook("Master_DB",masterHeaders,masterRows(rows));
}
function createTableWorkbook(sheetName, headings, rows) {
  return packageWorkbook([{name:sheetName,headings,rows,widths:sheetName==="Master_DB"?headings.map((_,i)=>[38,24,32,18,22,40][i]||28):undefined}]);
}
function createVersionWorkbook(rows, history) {
  return packageWorkbook([
    {name:"Update History",headings:["Date","Version","Ticket No.","请求负责人","请求事项","模块","语种","更新内容","备注"],
      rows:history, widths:[15,26,20,18,42,20,34,66,34], headerStyle:6, rowHeight:15, headerHeight:18,
      bodyStyle:(index) => index >= 6 ? 5 : 4},
    {name:"Master_DB",headings:masterHeaders,rows:masterRows(rows), widths:[38,24,32,18,22,40,...languageOrder.map(() => 28)],
      headerStyle:3, rowHeight:13, headerHeight:39, bodyStyle:(index) => index < 2 ? 2 : 1, freezeColumns:2, filter:true},
  ], versionWorkbookStyles());
}
function versionWorkbookStyles() {
  const font = (name,size,extra = "") => '<font><name val="' + name + '"/><sz val="' + size + '"/>' + extra + '</font>';
  const fill = (color) => '<fill><patternFill patternType="solid"><fgColor rgb="' + color + '"/><bgColor indexed="64"/></patternFill></fill>';
  const border = ["left","right","top","bottom"].map((side) => '<' + side + ' style="thin"><color rgb="FF000000"/></' + side + '>').join("");
  const cell = (fontId, fillId, horizontal, wrap = false) =>
    '<xf numFmtId="0" fontId="' + fontId + '" fillId="' + fillId + '" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
      + '<alignment horizontal="' + horizontal + '" vertical="center"' + (wrap ? ' wrapText="1"' : '') + '/></xf>';
  return xmlStart + '<styleSheet xmlns="' + spreadsheetNS + '"><fonts count="4">'
    + font("Calibri",9) + font("Times New Roman",10) + font("Times New Roman",10,"<b/>") + font("Calibri",9,'<b/><color rgb="FFFFFFFF"/>')
    + '</fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
    + fill("FFE4DCD3") + fill("FF0070C0") + '</fills>'
    + '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>' + border + '<diagonal/></border></borders>'
    + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    + '<cellXfs count="7"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    + cell(1,0,"left") + cell(1,0,"center") + cell(2,2,"center",true)
    + cell(0,0,"center") + cell(0,0,"left",true) + cell(3,3,"center") + '</cellXfs>'
    + '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
}
function sheetXml(sheet) {
  const {headings,rows,freezeColumns = 0,headerStyle,bodyStyle,headerHeight,rowHeight,filter} = sheet;
  const rendered = [headings,...rows].map((row,i) => {
    const number = i+1;
    return '<row r="' + number + '"' + (!i && headerHeight ? ' ht="' + headerHeight + '" customHeight="1"' : "") + '>'
      + row.map((value,j) => {
        const style = i ? bodyStyle?.(j) : headerStyle;
        return '<c r="' + columnName(j) + number + '"' + (style ? ' s="' + style + '"' : "")
          + ' t="inlineStr"><is><t xml:space="preserve">' + escapeXml(value ?? "") + '</t></is></c>';
      }).join("") + '</row>';
  }).join("");
  const widths = sheet.widths ?? headings.map((_,i)=>i===0?38:i===1?24:34);
  const cols = widths.map((width,index) => '<col min="' + (index+1) + '" max="' + (index+1) + '" width="' + width + '" customWidth="1"/>').join("");
  const pane = (freezeColumns ? ' xSplit="' + freezeColumns + '"' : '') + ' ySplit="1" topLeftCell="' + columnName(freezeColumns)
    + '2" activePane="' + (freezeColumns ? "bottomRight" : "bottomLeft") + '" state="frozen"';
  return xmlStart + '<worksheet xmlns="' + spreadsheetNS + '"><sheetViews><sheetView workbookViewId="0"><pane' + pane
    + '/></sheetView></sheetViews>' + (rowHeight ? '<sheetFormatPr defaultRowHeight="' + rowHeight + '"/>' : "")
    + '<cols>' + cols + '</cols><sheetData>' + rendered + '</sheetData>'
    + (filter ? '<autoFilter ref="A1:' + columnName(headings.length-1) + (rows.length+1) + '"/>' : "") + '</worksheet>';
}
function packageWorkbook(sheets, styles) {
  const link = (id, type, target) => '<Relationship Id="' + id + '" Type="' + relNS + "/" + type + '" Target="' + target + '"/>';
  const override = (part,type) => '<Override PartName="/xl/' + part + '" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.' + type + '+xml"/>';
  const relationships = (xml) => xmlStart + '<Relationships xmlns="' + packageNS + '">' + xml + '</Relationships>';
  const paths = sheets.map((_,index) => "worksheets/sheet" + (index+1) + ".xml");
  return makeZip({
    "[Content_Types].xml": xmlStart + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
      + override("workbook.xml","sheet.main") + paths.map((path) => override(path,"worksheet")).join("")
      + (styles ? override("styles.xml","styles") : "") + '</Types>',
    "_rels/.rels": relationships(link("rId1","officeDocument","xl/workbook.xml")),
    "xl/workbook.xml": xmlStart + '<workbook xmlns="' + spreadsheetNS + '" xmlns:r="' + relNS
      + '"><bookViews><workbookView activeTab="0"/></bookViews><sheets>'
      + sheets.map(({name},index) => '<sheet name="' + escapeXml(name).replace(/"/g,"&quot;")
        + '" sheetId="' + (index+1) + '" r:id="rId' + (index+1) + '"/>').join("") + '</sheets></workbook>',
    "xl/_rels/workbook.xml.rels": relationships(paths.map((path,index) => link("rId" + (index+1),"worksheet",path)).join("")
      + (styles ? link("rIdStyles","styles","styles.xml") : "")),
    ...Object.fromEntries(sheets.map((sheet,index) => ["xl/" + paths[index],sheetXml(sheet)])),
    ...(styles ? {"xl/styles.xml":styles} : {}),
  });
}
function downloadWorkbook(release, branch = "") {
  const filename = (branch ? branch.replace(/[^\p{L}\p{N}_.-]/gu,"-") + "-" : "") + release.version + ".xlsx";
  downloadSheet(createWorkbook(release.rows), filename);
}
function downloadSheet(blob, filename) {
  const blobUrl = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = blobUrl;
  anchor.download = filename;
  document.body.append(anchor);
  anchor.click();
  anchor.remove();
  setTimeout(() => URL.revokeObjectURL(blobUrl),1000);
}
async function readWorkbookTable(file, sheetName, headings, detectable = headings, layout) {
  if (!/\.xlsx$/i.test(file.name) || file.size > 64 * 1024 * 1024) throw new Error("请选择不超过 64 MB 的 .xlsx 文件。");
  const open = await openWorkbookZip(file);
  async function xml(path) {
    const source = await new Response(await open(path)).text();
    if (source.length > 64 * 1024 * 1024 || /<!DOCTYPE/i.test(source)) throw new Error("Excel 数据超过演示解析范围。");
    const doc = new DOMParser().parseFromString(source,"application/xml");
    if (doc.querySelector("parsererror")) throw new Error("读取 Excel 内容失败。");
    return doc;
  }
  const workbook = await xml("xl/workbook.xml");
  const links = [...(await xml("xl/_rels/workbook.xml.rels")).getElementsByTagNameNS("*","Relationship")];
  const sheets = [...workbook.getElementsByTagNameNS("*","sheet")];
  const sheetRowsFor = async (sheet) => {
    const link = links.find((item) => item.getAttribute("Id") === sheet.getAttributeNS(relNS,"id"));
    return [...(await xml(part(link))).getElementsByTagNameNS("*","row")];
  };
  function part(link) {
    const target = link?.getAttribute("Target");
    if (!target || link.getAttribute("TargetMode") === "External") throw new Error("工作表引用无效。");
    return new URL(target,"https://xlsx.invalid/xl/workbook.xml").pathname.slice(1);
  }
  const sharedLink = links.find((link) => link.getAttribute("Type")?.endsWith("/sharedStrings"));
  const fragments = (element) => [...element.getElementsByTagNameNS("*","t")].map((node) => node.textContent).join("");
  const shared = sharedLink ? [...(await xml(part(sharedLink))).getElementsByTagNameNS("*","si")].map(fragments) : [];
  const cells = (row, accepted, headerProbe = false) => new Map([...row.getElementsByTagNameNS("*","c")].flatMap((cell) => {
    const column = cell.getAttribute("r").replace(/\d+$/,"");
    if (accepted && !accepted.has(column)) return [];
    const kind = cell.getAttribute("t");
    const value = cell.getElementsByTagNameNS("*","v")[0]?.textContent ?? "";
    if (!headerProbe && cell.getElementsByTagNameNS("*","f").length) throw new Error("导入的文言单元格须为纯文本。");
    return [[column, kind === "inlineStr" ? fragments(cell) : kind === "s" ? shared[Number(value)] ?? "" : value]];
  }));
  let sheet = sheets.find((element) => element.getAttribute("name") === sheetName);
  if(!sheet && sheetName==="送译任务")sheet=sheets[0];
  let sheetRows, positions = new Map();
  if (layout) {
    const preferred = sheets.filter((element) => element.getAttribute("name").startsWith(layout.preferredPrefix));
    const matches = [];
    for (const item of preferred.length ? preferred : sheets) {
      const rows = await sheetRowsFor(item);
      if (rows[0] && layout.matches(cells(rows[0], new Set(layout.columns), true))) matches.push({item,rows});
    }
    if (matches.length !== 1) throw new Error(matches.length
      ? "存在多个匹配工作表。请保留一个待翻译工作表，或使用以「新增文言需要翻译」开头的工作表。"
      : "找不到匹配的待翻译工作表。请核对 A 列 ID、B 列模块以及 H、I、M 列语种表头。");
    sheet = matches[0].item;
    sheetRows = matches[0].rows;
    positions = new Map(headings.map((label,index) => [label,layout.columns[index]]));
    sheetRows.shift();
  } else {
    if (!sheet) throw new Error("缺少 " + sheetName + " 工作表，请使用标准模板。");
    sheetRows = await sheetRowsFor(sheet);
    if (!sheetRows.length) throw new Error("工作表没有表头。");
    const known = new Map(headings.map((label) => [label.trim().toLowerCase(), label]));
    if(sheetName==="Master_DB")for(const [alias,key] of [["样式书页面标题","uxTitle"],["no","uxId"],["type","uxType"],["ux 页面标题","uxTitle"],["ux 页面id","uxId"]])known.set(alias,uxNames[key]);
    for (const [column, name] of cells(sheetRows.shift())) {
      const label = known.get(name.trim().toLowerCase());
      if (!label) continue;
      if (positions.has(label)) throw new Error("表头重复，请保留一列「" + label + "」。");
      positions.set(label, column);
    }
    if (!detectable.some((label) => positions.has(label))) {
      throw new Error("未匹配到语种列，请按模板填写语种表头。");
    }
  }
  if (!sheetRows.length || sheetRows.length > 10000) throw new Error("请使用含 1 至 10,000 条文言的表。");
  const accepted = new Set(positions.values());
  const data = [], rowNumbers = [];
  for (const [index,row] of sheetRows.entries()) {
    const values = cells(row, accepted);
    const ordered = headings.map((label) => values.get(positions.get(label)) ?? "");
    if (!ordered.some((value) => value.trim())) continue;
    data.push(ordered);
    rowNumbers.push(Number(row.getAttribute("r")) || index + 2);
  }
  if (!data.length) throw new Error(sheet.getAttribute("name") + " 工作表没有可导入记录。");
  return {data, positions, rowNumbers, sheetName:sheet.getAttribute("name")};
}
function importLayout34(){
 const paused=project?.paused||[];
 return {headers:[...masterHeaders,...paused.map(k=>allColumns[fullOrder.indexOf(k)+2])],paused};
}
function carryPaused34(rows,old){
 const prev=new Map();
 const key=r=>JSON.stringify([r.module,r.id]);
 for(const r of old){const k=key(r);if(!prev.has(k))prev.set(k,[]);prev.get(k).push(r)}
 for(const r of rows){
  const matches=prev.get(key(r))||[];
  const pos=matches.findIndex(o=>uxKeys.every(k=>(o[k]||"")===(r[k]||"")));
  const before=matches.splice(Math.max(0,pos),1)[0];
  for(const k of [...(project?.paused||[]),...languageOrder.filter(k=>pausedFor(r.module,k))])r[k]=before?.[k]||"";
 }
}
async function readBatchChangeWorkbook(file, operation) {
  const fields=rowFields;
  const {data,rowNumbers,sheetName,positions}=await readWorkbookTable(file,"Master_DB",importLayout34().headers,importLayout34().headers.slice(2));
  if(positions.get("ID")!=="A"||positions.get("模块")!=="B")throw Error("请使用文言表模板，A 列为 ID，B 列为模块。");
  const rows = data.map((line,index) => {
    const row = Object.fromEntries(fields.map((field,i) => [field,line[i]]));
    const id = row.id.trim();
    const added = /^新增(?:\s*[:：]\s*(.*))?$/.exec(id);
    if (added && operation !== "add") throw new Error("第 " + rowNumbers[index] + " 行标记为新增，请在「新增文言」页导入。");
    row.id = added ? (added[1] ?? "").trim() : id;
    return {row,index:rowNumbers[index]-1};
  });
  return {rows,sheetName,skipped:data.reduce((n,line)=>n+line.slice(fields.length).filter(x=>x.trim()).length,0)};
}
async function readDemoWorkbook(file) {
  const {data, positions} = await readWorkbookTable(file, "Master_DB", importLayout34().headers, importLayout34().headers.slice(6));
if(generic&&(!positions.has("ID")||!positions.has("模块")))throw Error("模板需要 ID 和模块列。");
  const missingModule = data.map((row) => !row[1].trim());
  for (const row of data) {
    if (!row[0].trim()) [row[0], row[1]] = ["", missingIdModule];
  }
  const rows = makeTemplateRows(data);
  for (const [index, row] of rows.entries()) {
    if (!row.id && missingModule[index]) row.sourceModuleMissing = true;
  }
  return { rows, skipped:project?data.reduce((n,line,i)=>n+line.slice(rowFields.length).filter(x=>x.trim()).length+languageOrder.filter(k=>pausedFor(rows[i].module,k)&&rows[i][k]?.trim()).length,0):0, missingLanguages: columns.slice(2).filter((label) => !positions.has(label)).length };
}
async function openWorkbookZip(file) {
  const tailStart = Math.max(0, file.size - 65557);
  const tail = new DataView(await file.slice(tailStart).arrayBuffer());
  let end = tail.byteLength - 22;
  while (end >= 0 && (tail.getUint32(end, true) !== 0x06054b50
    || end + 22 + tail.getUint16(end + 20, true) !== tail.byteLength)) end--;
  if (end < 0) throw new Error("文件无法作为 .xlsx 打开。请检查文件格式或是否加密。");
  const count = tail.getUint16(end + 10, true);
  const size = tail.getUint32(end + 12, true);
  const offset = tail.getUint32(end + 16, true);
  if (count === 65535 || size === 0xffffffff || offset + size > tailStart + end
    || tail.getUint16(end + 4, true) || tail.getUint16(end + 6, true)) {
    throw new Error("此 Excel 的压缩包格式不受支持。");
  }
  const directory = new DataView(await file.slice(offset, offset + size).arrayBuffer());
  const decoder = new TextDecoder();
  const entries = new Map();
  let cursor = 0;
  for (let i = 0; i < count; i++) {
    if (directory.getUint32(cursor, true) !== 0x02014b50) throw new Error("Excel 文件目录损坏。");
    const nameLength = directory.getUint16(cursor + 28, true);
    const extraLength = directory.getUint16(cursor + 30, true);
    const commentLength = directory.getUint16(cursor + 32, true);
    const name = decoder.decode(new Uint8Array(directory.buffer, cursor + 46, nameLength));
    entries.set(name, {
      compression: directory.getUint16(cursor + 10, true),
      size: directory.getUint32(cursor + 20, true),
      offset: directory.getUint32(cursor + 42, true),
      encrypted: directory.getUint16(cursor + 8, true) & 1,
    });
    cursor += 46 + nameLength + extraLength + commentLength;
  }
  return async (path) => {
    const entry = entries.get(path);
    if (!entry || entry.encrypted) throw new Error("Excel 缺少所需内容或该内容已加密。");
    const header = new DataView(await file.slice(entry.offset, entry.offset + 30).arrayBuffer());
    if (header.getUint32(0, true) !== 0x04034b50) throw new Error("Excel 文件结构损坏。");
    const start = entry.offset + 30 + header.getUint16(26, true) + header.getUint16(28, true);
    if (start + entry.size > offset) throw new Error("Excel 内容不完整。");
    const stream = file.slice(start, start + entry.size).stream();
    if (entry.compression === 0) return stream;
    if (entry.compression !== 8) throw new Error("此 Excel 的压缩格式不受支持。");
    try {
      return stream.pipeThrough(new DecompressionStream("deflate-raw"));
    } catch {
      throw new Error("此浏览器无法解压 Excel，请使用支持 Excel 导入的新版 Chrome 或 Edge。");
    }
  };
}
;
"use strict";
const workspaceConfig = {
  mode:document.querySelector('meta[name="workspace-mode"]')?.content || "local",
  endpoint:document.querySelector('meta[name="workspace-endpoint"]')?.content || "/api/workspace",
};
;
"use strict";
// getRandomValues works on local and internal HTTP. Prefer HTTPS for deployment.
function newRecordKey() {
  const bytes = crypto.getRandomValues(new Uint8Array(16));
  return Array.from(bytes, (value) => value.toString(16).padStart(2, "0")).join("");
}
const mainBranchName = "Main分支";
const isMainBranch = (name) => name.toLowerCase() === mainBranchName.toLowerCase();
const workspaceBackend={async expand(){},async load(){
 const info=await readStore("projects",project.id);
 if(info?.status!=="active"||info.configKey!==project.configKey)throw Error("项目配置或状态已变，请重新打开项目。");
 const w=await readStore("workspaces",project.id);
 if(w?.revision!==info.revision)throw Error("项目已变更，请刷新。");
 return w;
},save(revision,document,summary){
 return commitProject(project.id,revision,(info,w)=>{
 if(info.status!=="active"||info.configKey!==project.configKey)throw Error("请重新打开项目");
 w.document=document;logEvent(w,summary);return [info,w]})
}};
;
"use strict";
const lookupSearch = (() => {
  function normalize(text) {
    return text.normalize("NFKC").toLowerCase().replace(/ß/gu, "ss").replace(/ς/gu, "σ")
      .replace(/[\s\u001c-\u001f\u0085\u200b\u2060]/gu, "");
  }
  function detect(text) {
    if (/[\u1100-\u11ff\u3130-\u318f\uac00-\ud7af]/u.test(text)) return "ko";
    if (/\p{Script=Han}/u.test(text)) return "zh";
    return "en";
  }
  function literal(text) {
    return /[%{}<>\[\]\\/@=_`]|https?:|\b\d+\.\d+\b|\b[A-Z]{1,8}-?\d+\b/i.test(text);
  }
  function grams(text, width) {
    const points = Array.from(text);
    const parts = new Set();
    for (let i = 0; i + width <= points.length; i++) {
      parts.add(points.slice(i, i + width).join(""));
    }
    return parts;
  }
  function sharedEdges(left, right) {
    const length = Math.min(left.length, right.length);
    let prefix = 0;
    let suffix = 0;
    while (prefix < length && left[prefix] === right[prefix]) prefix++;
    while (prefix + suffix < length
      && left[left.length - 1 - suffix] === right[right.length - 1 - suffix]) suffix++;
    return { prefix, suffix };
  }
  function sharesSentenceFrame(query, candidate, language) {
    const side = language === "en" ? 4 : 2;
    const length = Math.max(query.length, candidate.length);
    if (Math.abs(query.length - candidate.length) > Math.max(5, query.length / 3)
      || !candidate.startsWith(query.slice(0, side))
      || !candidate.endsWith(query.slice(-side))) return false;
    const { prefix, suffix } = sharedEdges(query, candidate);
    const shared = prefix + suffix;
    return prefix >= side && suffix >= side
      && shared >= (language === "en" ? 9 : 5) && shared / length >= 0.6;
  }
  return { normalize, sharedEdges, detect, grams, sharesSentenceFrame, literal };
})();
function comparisonTokens(text) {
  return Array.from(text.matchAll(/\p{Script=Latin}[\p{Script=Latin}\p{M}]*|\p{N}+|./gsu), (match) => ({
    key: lookupSearch.normalize(match[0]),
    start: match.index,
    end: match.index + match[0].length,
  })).filter((token) => token.key);
}
function renderSearchDifference(label, query, candidate) {
  const element = (tag, text, className) => {
    const node = document.createElement(tag);
    node.textContent = text;
    node.className = className;
    return node;
  };
  const before = comparisonTokens(query);
  const after = comparisonTokens(candidate);
  const { prefix, suffix } = lookupSearch.sharedEdges(
    before.map(({ key }) => key), after.map(({ key }) => key),
  );
  const removed = before.slice(prefix, before.length - suffix);
  const added = after.slice(prefix, after.length - suffix);
  const matched = new Set();
  const retained = new Set();
  const columns = added.length + 1;
  // Bound the cost of comparing very long translations.
  if (removed.length && added.length && (removed.length + 1) * columns <= 100000) {
    const lengths = new Uint32Array((removed.length + 1) * columns);
    for (let i = removed.length - 1; i >= 0; i--) {
      for (let j = added.length - 1; j >= 0; j--) {
        const position = i * columns + j;
        lengths[position] = removed[i].key === added[j].key
          ? 1 + lengths[position + columns + 1]
          : Math.max(lengths[position + columns], lengths[position + 1]);
      }
    }
    let i = 0;
    let j = 0;
    while (i < removed.length && j < added.length) {
      if (removed[i].key === added[j].key) {
        matched.add(j++);
        retained.add(i++);
      } else if (lengths[(i + 1) * columns + j] >= lengths[i * columns + j + 1]) {
        i++;
      } else {
        j++;
      }
    }
  }
  let offset = 0;
  for (let i = 0; i < added.length; i++) {
    if (matched.has(i)) continue;
    const start = added[i].start;
    while (i + 1 < added.length && !matched.has(i + 1)) i++;
    const end = added[i].end;
    const mark = element("mark", candidate.slice(start, end), "result-difference");
    mark.title = "与查询不同";
    label.append(candidate.slice(offset, start), mark);
    offset = end;
  }
  label.append(candidate.slice(offset));
  if (!offset && removed.length) {
    const missing = [];
    for (let i = 0; i < removed.length; i++) {
      if (retained.has(i)) continue;
      const start = removed[i].start;
      while (i + 1 < removed.length && !retained.has(i + 1)) i++;
      missing.push("「" + query.slice(start, removed[i].end) + "」");
    }
    if (missing.length) return element("span", "缺少" + missing.join("、"), "result-omission");
  }
}
function createWorkspaceSearch(rows, fields) {
  const { normalize, detect, grams, sharesSentenceFrame, literal } = lookupSearch;
  const ids = new Map();
  const index = rows.map((row) => {
    const normalizedId = normalize(row.id);
    if (normalizedId) {
      if (!ids.has(normalizedId)) ids.set(normalizedId, []);
      ids.get(normalizedId).push(row);
    }
    return { row, keys: fields.map((field) => normalize(row[field] ?? "")) };
  });
  const wrap = (kind, matches) => ({ kind, matches });
  const exactIds = (found) => wrap("ID 命中", found.map((row) => ({ row })));
  return (query, language) => {
    const strict = /^(?:"[\s\S]+"|“[\s\S]+”)$/u.test(query);
    const text = strict ? query.slice(1,-1).trim() : query;
    const key = normalize(text);
    if (!key) return wrap("", []);
    if (ids.has(key)) return exactIds(ids.get(key));
    const batch = text.split(/[,，\r\n]+/u).map((item) => normalize(item)).filter(Boolean);
    if (!strict && batch.length > 1 && batch.every((item) => /^[a-z][a-z0-9_.-]*\d[a-z0-9_.-]*$/i.test(item))) {
      return exactIds([...new Set(batch.flatMap((id) => ids.get(id) ?? []))]);
    }
    const primary = language === "auto" ? detect(text.normalize("NFKC")) : language;
    const order = language === "auto" ? [primary, ...fields.filter((field) => field !== primary)] : [language];
    const exact = new Map();
    for (const field of order) {
      const column = fields.indexOf(field);
      for (const entry of index) {
        if (entry.keys[column] === key && !exact.has(entry.row.key)) exact.set(entry.row.key, { row: entry.row, field });
      }
    }
    if (exact.size) return wrap("规范化一致", [...exact.values()]);
    if (strict || literal(text)) return wrap("", []);
    const width = primary==="zh"||primary==="ko" ? 2 : 3;
    const parts = [...grams(key, width)];
    if (!parts.length) return wrap("", []);
    const column = fields.indexOf(primary);
    const candidates = [];
    for (const entry of index) {
      const value = entry.keys[column];
      if (!value) continue;
      const overlap = parts.filter((part) => value.includes(part)).length;
      const lexical = 2 * overlap / (parts.length + Math.max(1, value.length - width + 1));
      const contained = value.includes(key);
      const frame = sharesSentenceFrame(key, value, primary);
      if (contained || frame || (overlap / parts.length >= .6 && lexical >= .48)) {
        candidates.push({ row: entry.row, field: primary, key: value, score: lexical * 55 + (contained ? 30 : 0) + (frame ? 38 : 0) });
      }
    }
    candidates.sort((a,b) => b.score - a.score);
    const seen = new Set();
    const matches = candidates.filter(({key}) => {
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    }).slice(0,5);
    return wrap("相关候选", matches);
  };
}
;
"use strict";
const branchChanges = (() => {
  const operations = { add: "新增", update: "修改", delete: "删除" };
  const states = { draft: "处理中", review: "待审核", approved: "已通过", published: "已交付", cancelled: "已撤销" };
  const idKey = (id) => id.trim().toLowerCase();
  const parts = (id) => /^(.+)_(\d+)_([0-9]+)$/i.exec(id);
  const main = (id) => idKey(parts(id)?.slice(1, 3).join("_") ?? id);
  const bound = (data, name) => versionOf(data.branches.find((branch) => branch.name === name)?.bound, data);
  const rowsFor = (data, name) => bound(data, name)?.rows ?? [];
  const target = (data, task) => rowsFor(data, task.branch).find((row) =>
    idKey(row.id) === idKey(task.originalId ?? task.id) && row.module === task.module);
  const signature = (row) => row ? JSON.stringify(rowFields.map((field) => row[field] ?? "")) : null;
  const allIds = (data) => new Set([
    ...Object.keys(data.reservedWordIds ?? {}),
    ...data.releases.flatMap(({rows}) => rows.map(({id}) => id)),
    ...(data.draft?.rows ?? []).map(({id}) => id),
    ...(data.changeRequests ?? []).map(({id}) => id),
  ].filter(Boolean));
  const shared = (data, branch, id) => data.branches.some((other) => other.name !== branch
    && rowsFor(data, other.name).some((row) => idKey(row.id) === idKey(id)));
  function reserve(data, ids) {
    data.reservedWordIds ??= {};
    for (const id of ids) if (generic ? !!id : parts(id)) data.reservedWordIds[id] = true;
  }
  function allocate(data, module, branch, operation, row) {
    const taken = [...allIds(data)].map(parts).filter(Boolean);
    if (operation === "delete") return row.id;
    if (operation === "update") {
      if (!shared(data, branch, row.id)) return row.id;
      const old = parts(row.id);
      if (!old) throw new Error("该 ID 缺少标准变体后缀，无法分配跨分支变体。");
      const largest = Math.max(...taken.filter((match) => main(match[0]) === main(row.id)).map((match) => Number(match[3])));
      if (!Number.isSafeInteger(largest + 1)) throw new Error("该 ID 的变体编号已用尽。");
      return old[1] + "_" + old[2] + "_" + String(largest + 1).padStart(2, "0");
    }
    const prefixes = new Set(data.releases.flatMap(({rows}) => rows)
      .filter((entry) => entry.module === module).map(({id}) => parts(id)?.[1]).filter(Boolean));
    if (prefixes.size > 1) throw new Error("该模块包含多个标准 ID 前缀，请先核对模块与 ID 的对应关系。");
    const prefix = [...prefixes][0] ?? ticketPrefix+"_" + module.replace(/[^\p{L}\p{N}]+/gu, "");
    if (prefix === ticketPrefix+"_") throw new Error("无法从模块名生成 ID 前缀。");
    const largest = taken.reduce((max, match) => idKey(match[1]) === idKey(prefix) ? Math.max(max, Number(match[2])) : max, 0);
    if (largest >= 99999999) throw new Error("该模块的主序号已用尽。");
    return prefix + "_" + String(largest + 1).padStart(8, "0") + "_00";
  }
  function assertTarget(data, task) {
    const release = bound(data, task.branch);
    if (!release || !data.modules.some(({name}) => name === task.module)) throw new Error("目标分支或模块已变更，请撤销后重新建单。");
    const matches = release.rows.filter((row) => row.id && main(row.id) === main(task.originalId ?? task.id));
    const old = target(data, task);
    if (task.operation === "add" ? matches.length : matches.length !== 1 || !old || signature(old) !== task.baseline) {
      throw new Error(task.id + " · 分支中的目标文言已变化，请核对后撤销并重新建单。");
    }
    if (task.operation === "update" && task.id === task.originalId && shared(data, task.branch, task.id)) {
      throw new Error(task.id + " · 其他分支已绑定该 ID，请撤销并重新建单以分配变体。");
    }
    return old;
  }
  function reviewedRow(task, old, scope) {
    const row = {...(old ?? emptyLanguages()), key:old?.key ?? task.key, id:task.id, module:task.module};
    for (const code of scope) row[code] = task.source[code] || task.translations[code].text;
    return row;
  }
  function reviewedRows(data, branchName, tasks, scope, validate) {
    const base = bound(data, branchName);
    if (!base || !tasks.length) throw new Error("该分支暂无已审核变更。");
    const rows = new Map(base.rows.map((row) => [row.key, row]));
    for (const task of tasks) {
      const old = assertTarget(data, task);
      validate(task);
      if (task.operation === "delete") rows.delete(old.key);
      else {
        const row = reviewedRow(task, old, scope);
        rows.set(row.key, row);
      }
    }
    return [...rows.values()];
  }
  return {operations, states, bound, rowsFor, target, signature, main, allocate, reserve, assertTarget, reviewedRow, reviewedRows};
})();
;
"use strict";
const changeWorkflow = (() => {
  const operations = {add:"新增", update:"修改", delete:"删除"};
  function operationCode(value = "") {
    const raw = value.trim().toLowerCase();
    return raw ? Object.keys(operations).find((key) => key === raw || operations[key] === raw) ?? "" : "add";
  }
  const sources = configuredSources?sourceCodes:["ko", "en", "zh"];
  const languageCodes = languageOrder;
  const pasteFields = editableKeys;
  const headings = {...uxNames,module:"模块", id:"文言 ID", ko:"韩文", en:"美式英语", zh:"中文"};
if(generic)for(const k of languageOrder)headings[k]=langName(k);
  const sendHeaders = ["ID","模块",...orderedTitles,"目标语种","返回译文","送译编号"];
  const tasks = (data = state) => data.changeRequests ?? [];
  const ready = (task) => task.sendMissing === false || task.operation === "delete" || maintainedLanguageOrder.every((code) => pausedFor(task.module,code)||task.values[code]?.trim());
  const missing = (task) => task.sendMissing === false || task.operation === "delete" ? [] : (task.requested??maintainedLanguageOrder).filter((code) => maintainedLanguageOrder.includes(code)&&!pausedFor(task.module,code)&&!task.values[code]?.trim());
  const sameId = (a, b) => a.trim().toLowerCase() === b.trim().toLowerCase();
  const actorOf = (access) => access.user?.name || access.user?.email || "—";
  let selectedVersion = "", selectedBranch = "", entryBranches = [], operation = "add", submitterFilter = "", page = 1, filter = "";
  let drafts = {};
  let recordSelection = new Set();
  let recordGroups = [];
  const recordKey = (task) => task.group ?? task.key;
  const matchesRecordSelection = (task) => matchesSummaryFilters(task)
    && (!recordSelection.size || recordSelection.has(recordKey(task)));
  const deselectRecords = (entries) => entries.forEach((task) => recordSelection.delete(recordKey(task)));
  const reviewable = (task) => task.quick === true || ready(task);
  const submitter = (task) => task.createdBy || "—";
  const matchesOperation = (task) => !task.quick && Boolean(task.ticket) &&
    (operation === "add" ? task.operation === "add" : ["update","delete"].includes(task.operation));
  function summaryCells(task) {
    const values=task.operation==="delete"?task.originalValues||task.values:task.values;
    return [task.ticket,taskBranch(task),task.module,task.id,task.operation==="delete"?"清空":operations[task.operation],...(generic?mainCodes:["zh","en"]).map(k=>values[k])];
  }
  const matchesSummaryFilters = (task) => matchesOperation(task) && matchesColumns(operation,summaryCells(task))
    && (!submitterFilter || submitter(task) === submitterFilter);
  let inputs = [{}];
  const entryPageSize = 50;
  let entryPage = 1;
  const mainName = (data = state) => data.branches.find(({name}) => isMainBranch(name))?.name;
  const branchOf = (name, data = state) => data.branches.find((branch) => branch.name === name);
  const taskBranch = (task,data = state) => task.branch || mainName(data);
  const sameTaskGroup = (task, selected) => Boolean(selected &&
    (task.key === selected.key || (selected.group && task.group === selected.group)));
  const signature = (row) => row ? JSON.stringify(rowFields.map((code) => row[code] ?? "")) : null;
  const pending = (data, version, branch) => tasks(data).filter((task) =>
    (!branch || taskBranch(task,data) === branch) && task.baseVersion === version && task.status === "pending");
  function branchPicker(id, selected) {
    return '<select id="' + id + '">' + state.branches.map(({name,bound}) => '<option value="' + esc(name) + '"'
      + (name === selected ? " selected" : "") + '>' + esc(name + " · " + bound) + '</option>').join("") + '</select>';
  }
  const isEditor = (access = activeAccess) => ["editor", "manager"].includes(access.role);
  function requireEditor(access) {
    if (access.role === "reader") throw new Error("只读账号不能修改。");
  }
  function entryRelease() {
    const eligible = state.branches.filter(({bound}) => versionOf(bound));
    entryBranches = entryBranches.filter((name) => eligible.some((branch) => branch.name === name));
    if (!entryBranches.length && eligible.length) entryBranches = [(eligible.find(({name}) => isMainBranch(name)) ?? eligible[0]).name];
    return workbench.effectiveRelease(state,branchOf(entryBranches[0]));
  }
  function entryTargets() {
    return entryBranches.map((name) => {
      const branch = branchOf(name);
      const release = versionOf(branch.bound);
      return {name,version:release.version,at:release.at};
    });
  }
  function targetNames(targets) {
    return targets.map(({name,version}) => name + " · " + version).join("、");
  }
  function entryBranchPicker() {
    return '<fieldset class="batch-target-branches"><legend>目标分支 / 当前版本（可多选）</legend>'
      + state.branches.filter(({bound}) => versionOf(bound)).map(({name,bound}) => '<label><input type="checkbox" data-batch-branch value="' + esc(name) + '"'
        + (entryBranches.includes(name) ? " checked" : "")
        + (entryBranches.length === 1 && name === entryBranches[0] ? " disabled" : "")
        + '> <span>' + esc(name) + '</span>' + status(bound) + '</label>').join("") + '</fieldset>'
      + (operation !== "add" ? '<p class="help batch-target-hint">按 ID 匹配所选分支中的全部记录。'
        + (operation === "update" ? "各记录保留本次未修改的译文。" : "") + '</p>' : "");
  }
  function view(nextOperation) {
    if (nextOperation !== operation) {
      drafts[operation] = {inputs,entryPage};
      operation = nextOperation;
      ({inputs,entryPage = 1} = drafts[operation] ?? {inputs:[{}]});
      page = 1;
      recordSelection.clear();
    }
    const title = operation === "add" ? "新增文言" : "修改文言";
    if (!entryRelease()) return heading(title,"")
      + '<section class="panel"><p class="empty">请先为分支绑定词库版本。</p></section>';
    return heading(title, "", hmiToggle() + (isEditor() ? (operation==="add"?(languageOrder.includes("zh")?'<label class="check35" title="按简体中文检索术语参考和历史译文"><input id="recEnabled" type="checkbox" '+(recEnabled?"checked":"")+'><span>智能文言推荐（中文）</span></label><button id="batchExact" type="button" data-action="batch-exact" title="补齐所有页草稿的空白译文，已有内容不变" '+(recEnabled?"":"disabled")+'>文言一键复用</button>':"")+action("ID一键生成","batch-suggest")+action("批量新增文言","batch-many"):"")+action("批量导入", "batch-file-import") : ""))
      + '<section class="panel bulk-panel">' + entryView() + '</section>' + summary();
  }
  function summary() {
    const entries=tasks().filter(matchesOperation).reverse().filter(task=>matchesColumns(operation,summaryCells(task)));
    const pages=Math.max(1,Math.ceil(entries.length/25));
    page=Math.min(page,pages);
    const rows=entries.slice((page-1)*25,page*25).map(task=>{
      const cells=summaryCells(task).map(value=>'<td class="diff-text">'+esc(value||"—")+'</td>').join("");
      const legacy=task.status==="pending"?action("合入旧工单","batch-legacy",task.key):"";
      return "<tr>"+cells+"<td>"+action("详细","batch-detail",task.key)+legacy+"</td></tr>";
    }).join("");
    return '<section class="panel bulk-panel batch-inline-review"><header class="panel-title"><h2>提交记录</h2></header>'+
      searchableTable(operation,["工单编号","分支","模块","文言 ID","类型",...(generic?mainCodes.map(langName):["中文","美式英语"]),"操作"],rows,"提交记录")+
      (pages>1?'<div class="pagination">'+(page>1?action("上一页","batch-page","-1"):"")+page+" / "+pages+
        (page<pages?action("下一页","batch-page","1"):"")+"</div>":"")+"</section>";
  }
  function entryView() {
    const columns = operation === "add" ? ["module","id",...editableKeys]
      : ["id",...(isEditor() ? ["clear"] : []),...editableKeys];
    const pages = Math.ceil(inputs.length / entryPageSize);
    entryPage = Math.max(1,Math.min(entryPage,pages));
    const start = (entryPage-1) * entryPageSize;
    const visible = inputs.slice(start,start+entryPageSize);
    const checked = inputs.filter((row) => row.checked).length;
    const rows = visible.map((row, offset) => {
      const index = start + offset;
      return '<tr data-entry-index="' + index + '"' + (row.checked ? ' class="entry-selected"' : '')
      + '>' + (isEditor() ? '<td class="batch-entry-check"><input type="checkbox" data-entry-check="' + index
        + '" aria-label="勾选第 ' + (index+1) + ' 行"' + (row.checked ? " checked" : "") + '></td>' : "")
      + columns.map((key) => cell(row, index, key, !isEditor())).join("")
      + '</tr>';
    }).join("");
    const selectionHeader = '<div class="batch-selection-header">'
      + '<button type="button" data-action="batch-add" title="加行" aria-label="加行"' + (inputs.length >= 500 ? " disabled" : "") + '>+</button>'
      + '<input type="checkbox" id="batch-all" aria-label="全选草稿行" '+(checked===inputs.length?"checked":"")+'></div>';
    const pagination = pages > 1 ? '<div class="pagination batch-entry-pagination">'
      + (entryPage > 1 ? action("上一页","batch-entry-page","-1") : "")
      + '第 ' + entryPage + ' / ' + pages + ' 页 · 共 ' + inputs.length + ' 行'
      + (entryPage < pages ? action("下一页","batch-entry-page","1") : "") + '</div>' : "";
    return '<div class="bulk-entry-grid entry-'+operation+'' + (isEditor() ? " grid-has-selection" : "") + '">'
      + table([...(isEditor() ? [selectionHeader] : []), ...columns.map((key) =>
        esc(key === "clear" ? "操作" : operation === "update" && key !== "id" ? workbench.languageLabel(key) : headings[key] ?? languages[key]))], rows, "变更填报表")
      + '</div>'
      + pagination
      + (operation==="add"&&isEditor()&&languageOrder.includes("zh")?'<div id="recommendations" hidden></div>':"")
      + (isEditor() ? entryBranchPicker() + (operation === "add" ? '<div id="batch-module-options" class="grid-options" popover></div>' : "")
        + '<div class="bulk-footer actions">'
        + action("提交", "batch-submit", "", "primary")
        + (checked ? action("删除", "batch-remove-checked", "", "danger") + '<span class="help">已勾选 ' + checked + ' 行</span>'
          : '<span class="help">未勾选时提交全部已填写行</span>') + '</div>'
        + '<p id="batch-message" role="status"></p>' : "");
  }
  function rowDefaults() {
    return {};
  }
  function cell(row, index, key, readonly) {
    if (key === "clear") return '<td><button type="button" data-action="batch-toggle-clear" data-id="' + index
      + '" title="Ctrl+Shift+Backspace" aria-keyshortcuts="Control+Shift+Backspace">'
      + (row.clearAll ? "恢复译文" : "清空") + '</button></td>';
    const value = row.clearAll && languageOrder.includes(key) ? "" : row[key] ?? "";
    const attrs = 'data-batch-row="' + index + '" data-batch-key="' + esc(key) + '" aria-label="'
      + esc((headings[key] ?? languages[key]) + " · 第 " + (index+1) + " 行") + '"' + (readonly ? " disabled" : "");
    if (key === "module") {
      return '<td><div class="grid-filter-control batch-module-control"><input ' + attrs + ' autocomplete="off" value="'
        + esc(value) + '" placeholder="输入或选择模块">' + (readonly ? "" : '<button type="button" data-action="batch-module-options"'
        + ' aria-label="展开第 ' + (index+1) + ' 行模块选项" popovertarget="batch-module-options" aria-expanded="false">▾</button>') + '</div></td>';
    }
    if (key === "id") {
      const add = operation === "add";
      return '<td class="batch-id-cell"><input ' + attrs + ' placeholder="' + (add ? '填写 ID，或留空待确认' : '填写已有 ID') + '"'
        + (add ? "" : ' title="每行一个 ID，可直接粘贴多行"')
        + ' value="' + esc(value) + '"><small class="batch-id-status" role="status">'
        + esc(row.matchNotice || "") + '</small></td>';
    }
    if(key==="uxType")return '<td>'+typeControl(attrs,value)+'</td>';
    const tip = operation === "add" && key === languageOrder[0] ? ' title="按当前模板顺序粘贴译文并保留空列"'
      + (index === 0 && !value ? ' placeholder="可粘贴多行译文"' : '') : "";
    return '<td><textarea ' + attrs + (locked34(row,key)?' disabled class="scopeOff" title="该模块已停用此语种"':"") + tip + ' rows="2">' + esc(value) + '</textarea></td>';
  }
  function parseClipboard(text) {
    const lines = text.split(/\r?\n/u).filter((line) => line.trim());
    if (lines.length && lines.every((line) => /^\s*\|.*\|\s*$/u.test(line))) {
      const rows = lines.map((line) => line.trim().slice(1,-1).split(/(?<!\\)\|/u)
        .map((cell) => cell.trim().replace(/\\\|/gu,"|")));
      return removeHeader(rows.filter((row) => !row.every((cell) => /^:?-+:?$/u.test(cell))));
    }
    const rows = [[]];
    let value = "", quoted = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (ch === '"' && (quoted || !value)) {
        if (quoted && text[i+1] === '"') { value += '"'; i++; }
        else quoted = !quoted;
      } else if (!quoted && (ch === "\t" || ch === "\r" || ch === "\n")) {
        rows.at(-1).push(value);
        value = "";
        if (ch !== "\t") {
          rows.push([]);
          if (ch === "\r" && text[i+1] === "\n") i++;
        }
      } else value += ch;
    }
    if (quoted) throw new Error("剪贴板中有未闭合的引号。");
    rows.at(-1).push(value);
    while (rows.length && rows.at(-1).every((cell) => !cell.trim())) rows.pop();
    return removeHeader(rows);
  }
  function removeHeader(rows) {
    const [first,second] = rows[0] ?? [];
    const korean = /^(韩文|韩语|Korean|한국어)$/iu;
    if (/^(?:ID|文言\s*ID)$/iu.test(first?.trim()) && korean.test(second?.trim())) {
      throw new Error("请只粘贴译文，去掉 ID 列，从韩文开始。");
    }
    const english = /^(美式英语|English US)$/iu;
    return korean.test(first?.trim()) && english.test(second?.trim()) ? rows.slice(1) : rows;
  }
  function beginReplacement(row){
    if(!row.clearAll)return;
    row.clearAll=false;
    row.replaceAll=true;
    for(const code of languageOrder)row[code]="";
  }
  function paste(event) {
    const cell = event.target;
    if (cell.dataset.batchRow === undefined || cell.readOnly || !isEditor()) return;
    const text = event.clipboardData.getData("text/plain");
    if (!/[\t\r\n]/u.test(text) && !/^\s*\|.*\|\s*$/u.test(text)) return;
    event.preventDefault();
    try {
      const {batchKey} = cell.dataset;
      const rowIndex = Number(cell.dataset.batchRow);
      const columnIndex = pasteFields.indexOf(batchKey);
      if (operation !== "add" && batchKey === "id") {
        const ids = text.split(/\r?\n/u).map((line) => line.trim()).filter(Boolean);
        if (rowIndex + ids.length > 500 || ids.some((id) => id.includes("\t"))) throw new Error("每行粘贴一个 ID，最多 500 条。");
        const lookup = selectedIdLookup();
        ids.forEach((id,index) => {
          const previous = inputs[rowIndex+index];
          if (previous?.id && sameId(id,previous.id)) return;
          const row = {id,checked:previous?.checked};
          prepareUpdate(row,lookup);
          inputs[rowIndex+index] = row;
        });
        entryPage = Math.floor(rowIndex / entryPageSize) + 1;
        redrawRows();
        batchCell(rowIndex,batchKey)?.focus({preventScroll:true});
        showMessage("已粘贴 " + ids.length + " 个 ID。");
        return;
      }
      if (columnIndex < 0) throw new Error("模块和 ID 请单独填写。");
      const rows = parseClipboard(text);
      if (rowIndex + rows.length > 500) throw new Error("一次最多填写 500 行。");
      if (rows.some((row) => row.length + columnIndex > pasteFields.length)) throw new Error("粘贴列数超出模板。请去掉 ID，按当前项目模板顺序粘贴。");
      const updates = rows.map((values, offset) => {
        const index = rowIndex + offset;
        const row = {...(inputs[index] ?? rowDefaults())};
        beginReplacement(row);
        values.forEach((value, column) => {const k=pasteFields[columnIndex+column];if(!locked34(row,k))row[k]=value});
        return row;
      });
      updates.forEach((row, offset) => inputs[rowIndex + offset] = row);
      entryPage = Math.floor(rowIndex / entryPageSize) + 1;
      redrawRows();
      batchCell(rowIndex,batchKey)?.focus({preventScroll:true});
      if(operation==="add"&&languageOrder.includes("zh"))recommendFor(batchCell(rowIndex,"zh"));
      showMessage("已粘贴 " + rows.length + " 行译文。");
    } catch (error) { showMessage(error.message); }
  }
  function showMessage(message) {
    const node = el("batch-message");
    if (node) node.textContent = message;
  }
  function hasInput(row) {
    return Boolean(row.id?.trim()) || pasteFields.some((key) => row[key]?.trim());
  }
  function locked34(row,key){
    if(!languageOrder.includes(key))return false;
    if(operation==="add")return pausedFor(row.module,key);
    return row.matchModules?.length&&row.matchModules.every(m=>pausedFor(m,key));
  }
  function sync34(node,row){
    for(const cell of node.closest("tr").querySelectorAll("textarea[data-batch-key]")){
      const off=!!locked34(row,cell.dataset.batchKey);
      cell.disabled=off||!isEditor();cell.classList.toggle("scopeOff",off);
      cell.title=off?"该模块已停用此语种":"";
    }
  }
  function input(event) {
    const node = event.target;
    if (node.dataset.batchRow === undefined) return;
    const row = inputs[Number(node.dataset.batchRow)];
    const key = node.dataset.batchKey;
    if(row.clearAll && languageOrder.includes(key)){
      beginReplacement(row);
      node.closest("tr").querySelector('[data-action="batch-toggle-clear"]').textContent="清空";
    }
    row[key] = node.value;
    if(key==="module")sync34(node,row);
    if(operation==="add"&&key==="zh")recommendFor(node);
    if (key === "module") toggleModuleOptions(node.nextElementSibling,true);
    if (key === "id" && operation !== "add") matchId(node,row,false);
  }
  function selectedIdLookup() {
    return entryBranches.map((branch) => ({
      branch, byId:rowsByWordId(workbench.effectiveRelease(state,branchOf(branch))?.rows ?? []),
    }));
  }
  function distinctText(rows, code, values = (row) => row) {
    return [...new Set(rows.map((row) => values(row)[code]).filter(Boolean))].join("\n");
  }
  function matchId(node, row, finished) {
    const id = row.id?.trim() ?? "";
    if (row.matchedId && sameId(row.matchedId,id)) return;
    if (!prepareUpdate(row,selectedIdLookup(),finished)) return;
    const tr = node.closest("tr");
    for (const input of tr.querySelectorAll("textarea[data-batch-key],input.type33")) input.value = row.clearAll ? "" : row[input.dataset.batchKey] ?? "";
    tr.querySelector(".batch-id-status").textContent = row.matchNotice;
    sync34(node,row);
  }
  function prepareUpdate(row, lookup, finished = true) {
    const id = row.id?.trim();
    const found = id ? lookup.map(({branch,byId}) => ({branch,rows:byId.get(id.toLowerCase()) ?? []})) : [];
    const reference = found.find(({rows}) => rows.length);
    const source = reference?.rows[0];
    if (!source && !finished) return false;
    if (source || row.matchedId) {
      row.replaceAll=false;row.clearAll=false;
      for (const code of editableKeys) row[code] = source?.[code] ?? "";
    }
    row.matchedId = source?.id ?? "";
    row.matchedSignature = signature(source);
    row.matchedBranch = reference?.branch ?? "";
    row.matchedKey = source?.key;
    row.matchModules=[...new Set(found.flatMap(x=>x.rows.map(r=>r.module)))];
    row.matchedValues = source && Object.fromEntries(editableKeys.map((code) => [code,source[code] ?? ""]));
    const count = found.reduce((total,item) => total + item.rows.length,0);
    row.matchNotice = source ? "所选分支匹配 " + count + " 条 · 以 " + reference.branch + " 的首条为填写参考"
      : id ? "所选分支未找到 ID" : "";
    return true;
  }
  function validateText(values, keys) {
    const original = sources.map((code) => values[code]).find((value) => value?.trim()) ?? "";
    for (const code of keys) {
      const value = values[code];
      if (value?.trim() && placeholders(value) !== placeholders(original)) {
        throw new Error(languages[code] + "的占位符与原稿不一致。");
      }
    }
  }
  function submit() {
    const selected = inputs.some((row) => row.checked);
    const rows = inputs.map((row,index) => ({row,index})).filter(({row}) => (!selected || row.checked) && hasInput(row));
    if (!rows.length) { showMessage("请先填写或粘贴变更。"); return; }
    const targets = entryTargets();
    const clears = rows.filter(({row}) => row.clearAll).length;
    confirmSubmission(operation === "add" ? "提交新增" : "提交变更", "<p>" + esc(targetNames(targets)) + "</p><p>" + rows.length
      + " 行 · " + targets.length + " 个目标分支</p>" + (clears ? "<p>其中 " + clears + " 行将清空维护中的语种，保留文言 ID。</p>" : ""),
      rows, targets, async (confirmedRows,targets,sendMissing) => {
        const ticket = await saveBatch(confirmedRows, targets,sendMissing);
        const submittedRows = new Set(rows.map(({row}) => row));
        removeDraftRows((row) => submittedRows.has(row));
        return submitted(rows.length, targets, ticket);
      });
  }
  function recommendedIds(rows, targets) {
    return customIds(rows,targets);
  }
  function confirmSubmission(title, summary, rows, targets, submitRows) {
    const revision=activeAccess.revision;
    const choices=state.branches.flatMap(branch=>{
      const release=workbench.effectiveRelease(state,branch);
      if(!release)return [];
      return [{name:branch.name,version:release.version,at:release.at,byId:rowsByWordId(release.rows)}];
    });
    const picker=choices.map((choice,i)=>'<label><input name="branchIndex" type="checkbox" value="'+i+'" '+
      (targets.some(t=>t.name===choice.name)?"checked":"")+'> '+esc(choice.name)+" · "+esc(choice.version)+'</label>').join("");
    let picked=null,available=new Set();
    const suggestions=operation==="add"?recommendedIds(rows,choices):[];
    const inputs=suggestions.map(({index,module,recommendation})=>'<div class="missing-id-row">'+
      field("第 "+(index+1)+" 行 · "+esc(module),'<input name="new-id-'+index+'" placeholder="'+esc(recommendation||"可留空")+'">')+
      (recommendation?'<button type="button" data-use-id="'+index+'">采用推荐</button>':'<span>可手填 ID</span>')+'</div>').join("");
    const selected=()=>Array.from(el("dialog-body").querySelectorAll("[name=branchIndex]:checked"),n=>choices[Number(n.value)]);
    const confirmed=()=>rows.map(({row,index})=>{
      const input=el("dialog-form").elements.namedItem("new-id-"+index);
      if(!input)return {row,index};
      const id=input.value.trim();
      return {row:{...row,id,confirmedNoId:!id},index};
    });
    function translationChanges(row,original){
     return languageOrder.some(k=>{
       if(pausedFor(original.module,k))return false;
       const next=(row[k]??"").trim();
       const changed=row.replaceAll||(row.matchedValues?(row[k]??"")!==row.matchedValues[k]:!!next);
       return changed&&next!==(original[k]??"");
     });
    }
    modal("确认提交 · "+(operation==="add"?"新增文言":"修改文言"),
      summary+'<fieldset class="batch-target-branches"><legend>目标分支 · '+rows.length+' 行</legend>'+picker+'</fieldset>'+(suggestions.some(s=>s.recommendation)?'<button type="button" id="adopt-all">ID一键生成</button>':"")+inputs+
      '<p id="uxHint">仅更新页面信息，记录操作日志，不生成工单。</p><label class="send-toggle"><input type="checkbox" id="send-missing">提交缺失语种翻译</label><div id="translation-matrix"></div><label class="reason">工单备注（必填）<textarea name="reason" required rows="2" placeholder="请填写本次操作的原因或工单说明"></textarea></label>',
      "确认提交",()=>{
        if(!selected().length)throw Error("请勾选目标分支");
        if(revision!==activeAccess.revision)throw Error("请重新核对当前数据");
        const send=el("send-missing").checked;
        if(send&&!picked?.size)throw Error("请选择目标语种或取消提交翻译");
        return submitRows(confirmed(),selected(),send?[...picked]:false);
      });
    function preview(){
      const onlyUX=operation==="update"&&rows.every(({row})=>!row.clearAll&&selected().every(target=>
        (target.byId.get((row.id||"").trim().toLowerCase())||[]).every(original=>!translationChanges(row,original))));
      const note=el("dialog-body").querySelector("[name=reason]");
      note.closest("label").hidden=onlyUX;
      note.required=!onlyUX;
      el("uxHint").hidden=!onlyUX;
      el("send-missing").closest("label").hidden=onlyUX;
      if(onlyUX)el("send-missing").checked=false;
      note.oninput=()=>el("dialog-submit").disabled=note.required&&!note.value.trim();
      note.oninput();
      const matrix=[],needed=new Set();
      for(const target of selected())for(const {row,index} of confirmed()){
        if(row.clearAll)continue;
        const originals=operation==="add"?[{}]:target.byId.get((row.id||"").trim().toLowerCase())||[];
        for(const original of originals){
          const codes=maintainedLanguageOrder.filter(code=>{
            if(pausedFor(original.module||resolveModuleName(row.module),code))return false;
            const value=row[code]??"";
            const supplied=operation==="add" || row.replaceAll || (row.matchedValues?value!==row.matchedValues[code]:Boolean(value.trim()));
            return !(supplied?value:original[code])?.trim();
          });
          if(!codes.length)continue;
          codes.forEach(code=>needed.add(code));
          matrix.push({branch:target.name,id:row.id||"第 "+(index+1)+" 行（无 ID）",codes:new Set(codes)});
        }
      }
      const toggle=el("send-missing");
      toggle.disabled=!matrix.length;
      if(toggle.disabled)toggle.checked=false;
      if(!picked)picked=new Set(needed);
      else{
        for(const code of needed)if(!available.has(code))picked.add(code);
        for(const code of picked)if(!needed.has(code))picked.delete(code);
      }
      available=needed;
      const columns=maintainedLanguageOrder.filter(code=>picked.has(code));
      bindLanguages(el("translation-matrix"),needed,picked,preview);
      el("translation-matrix").innerHTML=toggle.checked?languageButtons(needed,picked)+table(["分支","文言 ID",...columns.map(code=>esc(workbench.languageLabel(code)))],
        matrix.map(item=>"<tr><td>"+esc(item.branch)+"</td><td>"+esc(item.id)+"</td>"+
          columns.map(code=>item.codes.has(code)?'<td class="missing">待译</td>':"<td>—</td>").join("")+"</tr>").join("")):"";
    }
    for(const node of el("dialog-body").querySelectorAll("input"))node.addEventListener("input",preview);
    if(el("adopt-all"))el("adopt-all").onclick=()=>{
      for(const {index,recommendation} of suggestions){
        const node=el("dialog-form").elements.namedItem("new-id-"+index);
        if(recommendation&&!node.value.trim())node.value=recommendation;
      }
      preview();
    };
    for(const {index,recommendation} of suggestions){
      const button=el("dialog-body").querySelector('[data-use-id="'+index+'"]');
      if(button)button.onclick=()=>{el("dialog-form").elements.namedItem("new-id-"+index).value=recommendation;preview()};
    }
    preview();
  }
  function submitted(count, targets, ticket) {
    columnFilters[operation]={};
    selectedBranch = targets[0].name; selectedVersion = targets[0].version; page = 1;
    filter = ""; submitterFilter = ""; recordSelection.clear();
    return {title:"已提交并合入",message:(ticket||"已更新页面信息并记录日志") + " · 每个分支 " + count + " 条提交 · " + targets.map(({name}) => name).join("、")};
  }
  async function saveBatch(rows, targets,sendMissing) {
    const required = maintainedLanguageOrder;
    const kind = operation;
    let ticket;
    await write((data, access) => {
      if (!isEditor(access)) throw new Error("当前账号仅可查询。");
      const contexts = targets.map(({name:branch,version,at},index) => {
        const release = workbench.effectiveRelease(data,branchOf(branch,data));
        if (!release || release.version !== version || release.at !== at) throw new Error(branch + " 的版本已变更，请重新核对。");
        return {branch,version,release,byId:rowsByWordId(release.rows),reference:index === 0,active:[...pending(data,version,branch)]};
      });
      data.changeRequests ??= [];
      const batch = newRecordKey();
      const patches=[],notes=[];
      const modules = kind === "add" ? entryModules(data) : [];
      const errors = [];
      for (const {branch,version,release,byId,reference,active} of contexts) {
        for (const {row,index} of rows) {
          try {
            const operation = row.clearAll && kind === "update" ? "delete" : kind;
            const module = operation === "add" ? resolveModuleName(row.module, modules) : "";
            if (operation === "add" && !module) throw new Error("请从目录中选择已有模块。");
            const id = (row.id ?? "").trim();
            if (!id && (operation !== "add" || !row.confirmedNoId)) throw new Error("请填写文言 ID，或确认以无 ID 方式新增。");
            const idKey = id.toLowerCase();
            if (id && active.some((item) => sameId(item.id,id))) throw new Error("该 ID 有未处理记录或在本批修改中重复。");
            const originals = operation === "add" ? [undefined] : byId.get(idKey) ?? [];
            if (!originals.length) throw new Error("当前分支找不到该 ID。");
            const referenceRow = row.matchedKey ? originals.find((item) => item?.key === row.matchedKey) : originals[0];
            if (operation !== "add" && (row.matchedBranch ? row.matchedBranch === branch : reference)
              && row.matchedSignature && signature(referenceRow) !== row.matchedSignature) {
              throw new Error("该文言在填写期间已更新，请重新匹配 ID。");
            }
            const supplied = Object.fromEntries(languageOrder.map((code) => [code,operation==="add"&&pausedFor(module,code,data)?"":(row[code] ?? "").trim()]).filter(([,value]) => value));
            if (operation === "add" && !(sources.some(k=>!pausedFor(module,k,data))?sources:maintainedLanguageOrder).some((code) => supplied[code])) throw new Error(generic?"请至少填写一个主语种或翻译源语种。":"请填写至少一种在维护的原稿。");
            if (operation === "add") validateText(supplied,Object.keys(supplied));
            const desiredCodes = operation === "update" && row.replaceAll ? languageOrder : operation === "update" ? languageOrder.filter((code) => row.matchedValues
              ? (row[code] ?? "") !== row.matchedValues[code] : Object.hasOwn(supplied,code)) : [];
            const patch=uxPatch(row);
            const onlyUX=operation==="update"&&!desiredCodes.length;
            if(onlyUX&&!Object.keys(patch).length&&rows.length===1)throw Error("请填写至少一项变更。");
            const group = originals.length > 1 ? newRecordKey() : undefined;
            for (const original of originals) {
              const changedCodes=desiredCodes.filter(k=>!pausedFor(original?.module||module,k,data));
              const details=uxKeys.filter(k=>Object.hasOwn(patch,k)&&(original?.[k]??"")!==patch[k]).map(code=>({code,before:original?.[code]??"",after:patch[code]}));
              const rowKey=original?.key??newRecordKey();
              if(details.length){
                patches.push({branch,key:rowKey,patch});
                notes.push(uxSummary(branch,{id,key:rowKey},details));
              }
              if(onlyUX||operation==="update"&&!changedCodes.some(k=>(supplied[k]??"")!==(original[k]??"")))continue;
              ticket??=workbench.nextTicket(data);
              const originalValues = original && Object.fromEntries(languageOrder.map((code) => [code,original[code] ?? ""]));
              const values = operation === "add" ? Object.fromEntries(languageOrder.map((code) => [code,supplied[code] ?? ""]))
                : {...originalValues};
              for (const code of changedCodes) values[code] = supplied[code] ?? "";
              if (operation === "update") validateText(values,changedCodes);
              const task = {key:original?newRecordKey():rowKey,group,batch,ticket,branch,baseVersion:version,baseAt:release.at,
                module:original?.module ?? module,originalSignature:signature(original),originalValues,
                id:original?.id ?? id,operation,originalKey:original?.key,required,sendMissing:!!sendMissing,requested:sendMissing?sendMissing.filter(k=>!pausedFor(original?.module||module,k,data)):undefined,values,tickets:{},
                status:"pending",createdBy:actorOf(access),createdAt:new Date().toISOString()};
              data.changeRequests.push(task);
              if(operation!=="add")active.push(task);
            }
            if (id) branchChanges.reserve(data,[id]);
          } catch (error) { errors.push(branch + " · 第 " + (index+1) + " 行：" + error.message); }
        }
      }
      if (errors.length) throw new Error(errors.join("\n"));
      if(!ticket&&!notes.length)throw Error("所选文言没有实际变化。");
      const submitted=data.changeRequests.filter(task=>task.batch===batch);
      for(const context of contexts){
        const branch=branchOf(context.branch,data);
        mergeTasks(data,access,branch,context.release,versionOf(branch.bound,data),
          submitted.filter(task=>task.branch===branch.name));
        const base=versionOf(branch.bound,data);
        for(const {key,patch} of patches.filter(p=>p.branch===branch.name)){
          let e=branch.wordEdits.find(v=>v.key===key&&v.version===base.version&&v.baseAt===base.at);
          if(!e){e={key,version:base.version,baseAt:base.at,values:{}};branch.wordEdits.push(e)}
          Object.assign(e.values,patch);e.modifiedAt=new Date().toISOString();e.actor=actorOf(access);
        }
      }
      return [ticket?ticket+" · "+targetNames(targets):"",...notes].filter(Boolean).join(" / ");
    }, "change.submit");
    return ticket;
  }
  function entryModules(data = state) {
    return sortedModules(data).filter(({name}) => name !== missingIdModule);
  }
  const normalizedModuleName = (value) => value.trim().normalize("NFKC").toLowerCase();
  const compactModuleName = (value) => normalizedModuleName(value).replace(/[^\p{L}\p{N}]/gu,"");
  function resolveModuleName(value = "", modules = entryModules()) {
    const query = normalizedModuleName(value);
    if (!query) return "";
    const exact = modules.find(({name}) => normalizedModuleName(name) === query);
    if (exact) return exact.name;
    const term = compactModuleName(query);
    if (!term) return "";
    const equivalent = modules.filter(({name}) => compactModuleName(name) === term);
    if (equivalent.length) return equivalent.length === 1 ? equivalent[0].name : "";
    const matches = modules.filter(({name}) => compactModuleName(name).includes(term));
    return matches.length === 1 ? matches[0].name : "";
  }
  function toggleModuleOptions(button, typing = false) {
    const node = button.previousElementSibling;
    const popup = el("batch-module-options");
    const populate = () => {
      popup.dataset.row = node.dataset.batchRow;
      const modules = entryModules();
      const query = compactModuleName(node.value);
      const term = !typing && modules.some(({name}) => normalizedModuleName(name) === normalizedModuleName(node.value)) ? "" : query;
      const matches = modules.filter(({name}) => compactModuleName(name).includes(term));
      popup.innerHTML = matches.map(({name}) => '<button type="button" data-action="batch-module-choose" data-id="'
        + esc(name) + '">' + esc(name) + '</button>').join("") || '<p>没有匹配的模块</p>';
    };
    if (typing && popup.matches(":popover-open") && popup.dataset.row === node.dataset.batchRow) populate();
    else toggleChoicePopup(popup, node, populate,!typing);
  }
  function importChangeFile() {
    const targets = entryTargets();
    modal("批量导入", "<p>" + esc(targetNames(targets)) + "</p>"
      + '<p><button type="button" id="batch-download-template">下载 Excel 模板</button></p>'
      + field("Excel 文件", '<input type="file" name="file" accept=".xlsx" required>')
      + '<p class="help">使用 Master_DB 工作表。A 列为 ID，B 列为模块，C 至 F 列为 UX页面标题、UX页面ID、文言类型、Description，G 列起为语种。兼容旧表。修改时空白或未导出的语种保留原值。</p>',
      "读取 Excel", async (form) => {
        const {rows,sheetName,skipped} = await readBatchChangeWorkbook(form.get("file"),operation);
      const lookup=operation==="add"?[]:selectedIdLookup();
      let blanks=0,ignored=skipped;
      for(const {row} of rows){
        const names=operation==="add"?[resolveModuleName(row.module)]:[...new Set(lookup.flatMap(o=>(o.byId.get(row.id.toLowerCase())||[]).map(r=>r.module)))];
        for(const k of maintainedLanguageOrder){
          if(names.some(m=>pausedFor(m,k))&&row[k]?.trim())ignored++;
          if(!row[k]?.trim()&&names.some(m=>!pausedFor(m,k)))blanks++;
        }
      }
        const summary = "<p>" + esc(sheetName) + "</p><p>" + operations[operation] + " " + rows.length
          + " 行。" + maintainedLanguageOrder.length + " 个维护语种中有 " + blanks + " 项待翻译。已跳过 "+ignored+" 项停用译文。</p>";
        return {next:() => confirmSubmission("确认导入变更", summary, rows, targets, async (confirmedRows,targets,sendMissing) => {
          const ticket = await saveBatch(confirmedRows, targets,sendMissing);
          return submitted(rows.length, targets, ticket);
        })};
      });
    el("batch-download-template").onclick = () => {
      downloadSheet(createWorkbook([]),"文言表模板.xlsx");
    };
  }
  function previewReady() {
    const release = versionOf(selectedVersion);
    const readyTasks = pending(state, selectedVersion, selectedBranch).filter((task) => reviewable(task) && matchesRecordSelection(task));
    if (!readyTasks.length) return;
    const revision = activeAccess.revision;
    const published = new Map((release?.rows ?? []).map((row) => [row.key,row]));
    const comparisons = readyTasks.map((task) => {
      const before = task.operation === "add" ? undefined : task.originalValues ?? published.get(task.originalKey);
      const after = task.operation === "delete" ? undefined : task.values;
      const changes = languageOrder.filter((code) => (before?.[code] ?? "") !== (after?.[code] ?? ""));
      return {task,before,after,changes};
    });
    function column(row, changes) {
      if (!row || !changes.length) return "—";
      const lines = changes.map((code) => '<div><dt>' + esc(languages[code])
        + '</dt><dd class="diff-text" dir="auto">' + esc(row[code] || "—") + '</dd></div>');
      return '<dl class="batch-preview-text">' + lines.slice(0,3).join("") + '</dl>'
        + (lines.length > 3 ? '<details><summary>查看其余 ' + (lines.length - 3)
          + ' 个语种</summary><dl class="batch-preview-text">' + lines.slice(3).join("") + '</dl></details>' : "");
    }
    const rows = comparisons.map(({task,before,after,changes}) => '<tr><td>' + esc(task.id) + '</td><td>' + esc(task.module)
      + '</td><td>' + column(before,changes) + '</td><td>' + column(after,changes) + '</td></tr>').join("");
    const version = selectedVersion;
    modal("待确认变更预览", '<div class="batch-preview-dialog"><p>' + esc(version) + " · " + readyTasks.length + " 条</p>"
      + table(["ID","模块","变更前","变更后"],rows,"待确认变更") + "</div>", "导出 Excel", async () => {
        const latest = await workspaceBackend.load();
        requireEditor(latest);
        if (latest.revision !== revision) throw new Error("工作区已经更新，请重新打开页面核对。");
        const exportRows = comparisons.flatMap(({task,before,after,changes}) => (changes.length ? changes : [""]).map((code) =>
          [task.id,task.module,languages[code] ?? "",before?.[code] ?? "",after?.[code] ?? ""]));
        const workbook = createTableWorkbook("待确认变更", ["ID","模块","语种","变更前","变更后"], exportRows);
        downloadSheet(workbook,version + "-待确认变更.xlsx");
      });
  }
  function deleteCancelled(key) {
    requireEditor(activeAccess);
    const version = selectedVersion;
    const selected = key ? tasks().find((task) => task.key === key) : undefined;
    const entries = tasks().filter((task) => taskBranch(task) === selectedBranch && task.baseVersion === version
      && task.status === "cancelled" && (key ? sameTaskGroup(task,selected) : matchesRecordSelection(task)));
    if (!entries.length) return;
    const keys = new Set(entries.map((task) => task.key));
    const message = key ? entries[0].id : version + " · " + entries.length + " 条已撤销变更";
    modal(key ? "删除已撤销变更" : "清除已撤销记录", "<p>" + esc(message)
      + "</p><p class='help'>删除后无法恢复。</p>", "确认删除", async () => {
        await write((data, access) => {
          requireEditor(access);
          const found = tasks(data).filter((task) => keys.has(task.key) && task.baseVersion === version && task.status === "cancelled");
          if (found.length !== keys.size) throw new Error("记录已更新，请重新核对后再删除。");
          branchChanges.reserve(data,found.map(({id}) => id));
          data.changeRequests = tasks(data).filter((task) => !keys.has(task.key));
          return "删除已撤销变更 · " + message;
        }, "change.delete-cancelled");
        deselectRecords(entries);
        page = 1;
        return {title:"已删除",message};
      });
  }
  function translationTasks(data=state){
    return tasks(data).filter(task=>!task.archivedId && !task.quick && task.operation!=="delete" &&
      (task.status==="pending" || task.status==="applied" && (task.sendMissing || Object.keys(task.tickets||{}).length)));
  }
  function translationKey(id,code,fallback){
    const normalized=id?.trim().toLowerCase();
    return JSON.stringify([normalized||null,code,normalized?"":fallback]);
  }
  function groupTranslations(data=state){
    const groups=new Map();
    for(const task of translationTasks(data)){
      const codes=new Set([...missing(task),...Object.keys(task.tickets||{})]);
      for(const code of codes){
        if(pausedFor(task.module,code,data)||!maintainedLanguageOrder.includes(code) || task.translationClosed?.[code])continue;
        const key=translationKey(task.id,code,task.originalKey||task.key);
        if(!groups.has(key))groups.set(key,{key,code,members:[],branches:new Set(),sent:false,waiting:false});
        const group=groups.get(key);
        group.members.push(task);
        group.branches.add(taskBranch(task,data));
        const ticket=task.tickets?.[code];
        if(ticket){
          group.sent=true;
          if(!task.values[code]?.trim())group.inFlight=true;
        }else group.waiting=true;
      }
    }
    for(const group of groups.values()){
      const primary=group.members.find(t=>isMainBranch(taskBranch(t,data)))||group.members[0];
      group.primary=primary;
      group.original=group.members.find(t=>t.tickets?.[group.code] && t.values[group.code]?.trim())?.values[group.code]||"";
      group.waiting=group.waiting && !group.inFlight;
    }
    return groups;
  }
  const checkedTranslations={queue:new Set(),returns:new Set()};
  let translationKeys=[];
  const translationScope=()=>ui.translationTab==="return"?"returns":"queue";
  function syncChecks(){
    const selected=checkedTranslations[translationScope()];
    const count=el("translation-selected");
    if(!count)return;
    count.textContent="已选 "+selected.size+" 项";
    for(const box of document.querySelectorAll("[data-translation-row]")){
      box.checked=selected.has(box.dataset.translationRow);
    }
    const all=el("translation-all");
    all.checked=translationKeys.length>0 && translationKeys.every(key=>selected.has(key));
    all.indeterminate=!all.checked && translationKeys.some(key=>selected.has(key));
    for(const button of document.querySelectorAll(".translation-panel [data-action]")){
      if(["translation-delete","translation-export","translation-save","translation-recall"].includes(button.dataset.action))
        button.disabled=!selected.size;
    }
  }
  function translationSelect(mode){
    const selected=checkedTranslations[translationScope()];
    if(mode==="all")translationKeys.forEach(key=>selected.add(key));
    else selected.clear();
    syncChecks();
  }
  function translationChange(node){
    if(node.id==="return-status"){
      ui.returnStatus=node.value;
      ui.translationPage=0;
      checkedTranslations.returns.clear();
      render();
      return true;
    }
    if(node.id==="translation-all"){
      translationSelect(checkedTranslations[translationScope()].size ? "none" : "all");
      return true;
    }
    if(!node.hasAttribute("data-translation-row"))return false;
    const selected=checkedTranslations[translationScope()];
    const key=node.dataset.translationRow;
    if(node.checked)selected.add(key);else selected.delete(key);
    syncChecks();
    return true;
  }
  function rememberChange(data,scope,label,groups){
    const history=data.translationHistory??={queue:[],returns:[]};
    const affected=new Set(groups.flatMap(group=>group.members.map(task=>JSON.stringify([task.key,group.code]))));
    const other=scope==="queue"?history.returns:history.queue;
    for(const previous of other){
      previous.entries=previous.entries.filter(entry=>!affected.has(JSON.stringify([entry.key,entry.code])));
    }
    for(let i=other.length-1;i>=0;i--)if(!other[i].entries.length)other.splice(i,1);
    const entries=[];
    for(const group of groups){
      for(const task of group.members)entries.push({key:task.key,code:group.code,ticket:task.tickets?.[group.code],value:task.values[group.code]});
    }
    history[scope].push({label,entries});
    if(history[scope].length>20)history[scope].shift();
  }
  function changeTranslations(mode){
    const scope=translationScope(),selected=checkedTranslations[scope],revision=activeAccess.revision;
    const last=state.translationHistory?.[scope]?.at(-1);
    const undo=mode==="undo",recall=mode==="recall";
    if(undo && !last)throw Error("暂无可撤回的操作");
    if(!undo && !selected.size)throw Error("请先勾选翻译事项");
    const label=undo?"撤回"+last.label:recall?"退回待翻译":"删除";
    const message=undo?"恢复上一次操作涉及的翻译事项。":selected.size+" 项 · "+(recall?"将重新进入待翻译列表。":"从翻译列表移除，保留分支中的文言。");
    modal(label,"<p>"+esc(message)+"</p>","确认"+label,async()=>{
      await write((data,access)=>{
        requireEditor(access);
        if(access.revision!==revision)throw Error("工作区已更新，请刷新后核对。");
        if(undo){
          const byKey=new Map(tasks(data).map(task=>[task.key,task]));
          for(const entry of data.translationHistory[scope].pop().entries){
            const task=byKey.get(entry.key);
            if(!task || task.translationClosed?.[entry.code]==="merged" || task.values[entry.code]!==entry.value)
              throw Error("相关译文已合入或更新，无法撤回。");
            if(!maintainedLanguageOrder.includes(entry.code)||pausedFor(task.module,entry.code,data))throw Error("相关语种已停用，恢复维护后再撤回。");
            if(task.translationClosed)delete task.translationClosed[entry.code];
            task.tickets??={};
            if(entry.ticket)task.tickets[entry.code]=entry.ticket;
            else delete task.tickets[entry.code];
          }
        }else{
          const groups=[...groupTranslations(data).values()].filter(g=>selected.has(g.key));
          if(groups.length!==selected.size)throw Error("翻译列表已变化，请刷新后核对。");
          rememberChange(data,scope,label,groups);
          for(const group of groups)for(const task of group.members){
            if(recall)delete task.tickets[group.code];
            else (task.translationClosed??={})[group.code]="deleted";
          }
        }
        return label+" · 多语种翻译";
      },"change.translation");
      selected.clear();
      ui.translationPage=0;
    });
  }
  function exportPending(){
    const selected=checkedTranslations.queue;
    if(!selected.size)throw Error("请先勾选待翻译项");
    const revision=activeAccess.revision;
    let workbook;
    modal("导出待翻译表","<p>将 "+selected.size+" 项导出并移至翻译返回。</p>","确认导出",async()=>{
      await write((data,access)=>{
        requireEditor(access);
        if(revision!==access.revision)throw Error("工作区已更新，请刷新后重新选择");
        const groups=[...groupTranslations(data).values()].filter(g=>g.waiting && selected.has(g.key));
        if(groups.length!==selected.size)throw Error("待翻译项已更新，请重新选择");
        rememberChange(data,"queue","导出",groups);
        const rows=groups.map(group=>{
          const ticket=newRecordKey();
          for(const task of group.members)(task.tickets??={})[group.code]=ticket;
          const {id,module}=group.primary,values=group.primary.source||group.primary.values;
          return [id,module,...orderedSources.map(k=>pausedFor(module,k,data)?"":values[k]||""),languages[group.code]||group.code,"",ticket];
        });
        workbook=createTableWorkbook("送译任务",sendHeaders,rows);
        return "导出待翻译表 · "+rows.length+" 项";
      },"change.export");
      selected.clear();
      const now=new Date();
      const pad=n=>String(n).padStart(2,"0");
      const date=pad(now.getFullYear()%100)+pad(now.getMonth()+1)+pad(now.getDate());
      downloadSheet(workbook,"待翻译表_"+date+"_"+pad(now.getHours())+pad(now.getMinutes())+".xlsx");
    });
  }
  function importReturns(){
    modal("导入回译表",field("回译 Excel",'<input name="file" type="file" accept=".xlsx" required>'),"确认导入",async form=>{
      const headers=[...sendHeaders,"文言 ID","回译译文","返回语种","语种","文言ID"];
      const {data:rows,positions}=await readWorkbookTable(form.get("file"),"送译任务",headers);
      if(!["ID","文言 ID","文言ID"].some(h=>positions.has(h)) || !["目标语种","语种"].some(h=>positions.has(h)) ||
        !["返回译文","返回语种","回译译文"].some(h=>positions.has(h)))throw Error("需要 ID、目标语种和返回译文列。");
      const groups=groupTranslations(),aliases=new Map(),drafts=new Map();
      for(const code of maintainedLanguageOrder){
        for(const label of [code,languages[code],workbench.languageLabel(code),columns[languageOrder.indexOf(code)+2]]){
          if(label)aliases.set(label.trim().toLowerCase(),code);
        }
      }
      let ignored=0;
      for(const row of rows){
        const cell=n=>row[headers.indexOf(n)]||"";
        const value=(cell("返回译文")||cell("回译译文")||cell("返回语种")).trim();
        if(!value)continue;
        const id=(cell("ID")||cell("文言 ID")||cell("文言ID")).trim();
        const code=aliases.get((cell("目标语种")||cell("语种")).trim().toLowerCase());
        const group=id && code && groups.get(translationKey(id,code));
        if(!group?.sent){ignored++;continue}
        if(drafts.has(group.key) && drafts.get(group.key).text!==value)throw Error("同一 ID 和语种有不同译文："+id+" · "+code);
        drafts.set(group.key,{before:group.original,text:value});
      }
      if(!drafts.size)throw Error("未匹配到已送译的 ID 和目标语种，请核对返回译文。");
      checkedTranslations.returns.clear();
      for(const [key,draft] of drafts){
        returnEdits.set(key,draft);
        checkedTranslations.returns.add(key);
      }
      columnFilters.returns={};ui.returnStatus="";ui.translationPage=0;
      return {title:"已载入回译预览",message:"已勾选 "+drafts.size+" 项"+(ignored?"，跳过未匹配的 "+ignored+" 行":"")+"。核对后点击合入译文。"};
    });
  }
  function patchVersion(data, base) {
    const parts=base.slice(1).split(".");
    if(parts.length===1)parts.push("0");
    let n=BigInt(parts.pop());
    const prefix="V"+parts.join(".")+".";
    do {n++} while(data.releases.some(r=>r.version===prefix+n));
    return prefix+n;
  }
  function mergeTasks(data,access,branch,source,snapshot,current){
    const base=snapshot,branchName=branch.name;
    const at = new Date().toISOString();
    const rows = new Map(source.rows.map((row) => [row.key,row]));
    const existing=rowsByWordId(source.rows),shared=new Map();
    const original = new Map(snapshot.rows.map((row) => [row.key,row]));
    branch.wordEdits = [...(branch.wordEdits ?? [])];
    for (const task of current) {
      const entryKey = task.originalKey ?? task.key;
      const previous = rows.get(entryKey);
      if (task.operation === "add") {
        const key=task.id.trim().toLowerCase();
        if(key){
          // 同一 ID 共享文言约束，每个页面实例仍有独立的行键和 HMI 信息。
          if(!shared.has(key)){
            const translations=new Map();
            for(const row of existing.get(key)||[]){
              for(const code of languageOrder){
                if(pausedFor(row.module,code,data))continue;
                const text=(row[code]??"").trim();
                if(text)translations.set(code,translations.has(code)&&translations.get(code)!==text?null:text);
              }
            }
            shared.set(key,translations);
          }
          const translations=shared.get(key);
          for(const code of languageOrder){
            const text=(task.values[code]??"").trim();
            if(!text)continue;
            if(translations.has(code)&&translations.get(code)!==text)
              throw Error(branchName+" · "+task.id+" 的"+langName(code)+"文言不一致，请统一文言或使用不同 ID。");
            translations.set(code,text);
          }
        }
      } else {
        const expected = task.originalSignature ?? signature(original.get(entryKey));
        if (!previous || signature(previous) !== expected) throw new Error("该文言已被其他变更更新：" + task.id);
      }
      const safeValues=Object.fromEntries(languageOrder.filter(k=>!pausedFor(previous?.module||task.module,k,data)&& (task.operation==="delete"||Object.hasOwn(task.values,k))).map(k=>[k,task.operation==="delete"?"":task.values[k]]));
      const nextRow = task.operation === "delete" ? {...previous,...safeValues}
        : {...previous,...safeValues,key:entryKey,id:task.id,module:task.module,modifiedAt:at};
      const changes = languageOrder.filter((code) => (previous?.[code] ?? "") !== (nextRow?.[code] ?? ""))
        .map((code) => ({code,before:previous?.[code] ?? "",after:nextRow?.[code] ?? ""}));
      if (task.operation === "add" || changes.length) {
        let edit = branch.wordEdits.find((item) => item.key === entryKey && item.version === base.version && item.baseAt === base.at);
        if (!edit) {
          edit = {key:entryKey,version:base.version,baseAt:base.at,values:{}};
          branch.wordEdits.push(edit);
        }
        if (task.operation === "add") edit.added = nextRow;
        else Object.assign(edit.values,safeValues);
        edit.modifiedAt = at;
        edit.actor = task.createdBy;
        if (changes.length) workbench.record(data,access,{at,version:base.version,branch:branchName,id:task.id,module:task.module,
          request:{requester:task.createdBy,ticket:task.ticket},operation:task.operation === "delete" ? "清空" : operations[task.operation],changes});
      }
      task.status = "applied";
      task.appliedVersion = base.version;
      task.appliedAt = at;
    }
  }
  function apply(key) {
    const branchName = selectedBranch;
    const base = versionOf(selectedVersion);
    const selected = key ? tasks().find((task) => task.key === key) : undefined;
    const batch = pending(state, selectedVersion, branchName).filter((task) => key ? sameTaskGroup(task,selected) : matchesRecordSelection(task));
    if (!base || !batch.length) return;
    if (branchOf(branchName)?.bound !== base.version) {
      notice("请将分支切回工单的基线版本，再确认合入。");
      return;
    }
    const revision = activeAccess.revision;
    const batchKeys = new Set(batch.map((task) => task.key));
    const blanks = batch.reduce((sum,task) => sum + missing(task).length,0);
    ticketModal("确认合入分支", "<p>" + esc(branchName + " · " + base.version) + " · " + batch.length
      + " 条变更</p>" + (blanks ? '<p class="help">仍有 ' + blanks + ' 项缺译，确认后这些语种以空白合入。</p>' : "")
      + "<p>合入后沿用当前版本号。</p>", "确认合入", async () => {
        await write((data, access) => {
          requireEditor(access);
          if (access.revision !== revision) throw new Error("工作区已变化，请重新打开页面核对。");
          const branch = branchOf(branchName,data);
          const snapshot = versionOf(base.version,data);
          const source = workbench.effectiveRelease(data,branch);
          const current = pending(data,base.version,branchName).filter((task) => batchKeys.has(task.key));
          if (!source || !snapshot || source.version !== base.version || source.at !== base.at
            || !current.length || current.some((task) => task.baseAt !== base.at)) {
            throw new Error("分支基线已变化，请核对提交记录。");
          }
          mergeTasks(data,access,branch,source,snapshot,current);
          return "合入分支 " + branchName + " · " + base.version + " · " + current.length + " 条";
        }, "change.apply");
        deselectRecords(batch);
        return {title:"文言已合入分支",message:branchName + " · " + base.version};
      });
  }
  function releaseNotes(release) {
    const updates = release.updateLog;
    if (!updates?.length) return "";
    const counts = diffTypes.map((type) => type + " " + updates.filter((entry) => entry.type === type).length + " 条").join(" · ");
    const rows = updates.map(({id,module,type,changes}) => '<tr><td>' + esc(id || "无 ID") + '</td><td>' + esc(module || "—")
      + '</td><td>' + esc(type) + '</td><td><details><summary>' + changes.length + ' 个字段</summary>'
      + changes.map(({code,before,after}) => '<div class="diff-text"><strong>' + esc(comparisonFields[code]) + '</strong> '
        + esc(before || "—") + " → " + esc(after || "—") + '</div>').join("") + '</details></td></tr>').join("");
    return '<section class="branch-release-notes"><p>' + esc(counts) + '</p>'
      + table(["文言 ID","模块","操作类型","更新内容"],rows,"版本更新记录") + '</section>';
  }
  function publish() {
    if(activeRole!=="manager")throw Error("只有管理员可以发布");
    const branchName=mainName();
    const branch = branchOf(branchName);
    const base = versionOf(branch?.bound);
    const current = workbench.effectiveRelease(state,branch);
    if (!base || !current) throw new Error("该分支没有可用的基线版本。");
    if (ui.workBranch === branchName && workbench.hasUnsaved()) {
      throw new Error("请先保存「查找文言」中的修改，再发布该分支。");
    }
    if(base.version===draftVersion&&!current.rows.length)throw Error("请先在 Main 分支新增文言。");const updateLog = collectUpdateLog(base,current);
    confirmPublication(branchName,base,updateLog);
  }
  function collectUpdateLog(base,current) {
    const previousRows = new Map(base.rows.map((row) => [row.key,row]));
    const currentRows = new Map(current.rows.map((row) => [row.key,row]));
    return [...new Set([...previousRows.keys(),...currentRows.keys()])].flatMap((key) => {
      const before = previousRows.get(key), after = currentRows.get(key);
      const row = after ?? before;
      if (!row.id?.trim() && before && after) return [];
      const changes = comparisonCodes.filter((code) => (before?.[code] ?? "") !== (after?.[code] ?? ""))
        .map((code) => ({code,before:before?.[code] ?? "",after:after?.[code] ?? ""}));
      return changes.length ? [{id:row.id,module:row.module,type:!before ? "新增" : !after ? "删除" : "修改",changes}] : [];
    });
  }
  function confirmPublication(branchName,base,updateLog) {
    const revision = activeAccess.revision;
    const suggested = base.version===draftVersion?(state.releases.some(r=>r.version==="V1.0")?patchVersion(state,"V1.0"):"V1.0"):patchVersion(state,base.version);
    modal("发布新版本", '<p>' + esc(branchName + " · 当前 " + base.version) + '</p>'
      + field("新版本号", '<input name="version" required value="' + esc(suggested) + '">')
      + releaseNotes({updateLog}) + (base.version===draftVersion?'<p>首次发布后 Main 分支将自动使用新版本。</p>':'<p>发布后可到「分支管理」手动切换版本。</p>'), "确认发布", async (form) => {
        const next = "V" + form.get("version").trim().replace(/^v/i,"");
        if (!/^V\d+(?:\.\d+){0,2}$/.test(next)) throw new Error("请输入有效版本号。");
        await write((data,access) => {
          requireEditor(access);
          if (access.revision !== revision) throw new Error("工作区已变化，请重新预览更新记录。");
          if (versionOf(next,data)) throw new Error("版本号已存在，请填写新的版本号。");
          const latest = branchOf(branchName,data);
          const source = workbench.effectiveRelease(data,latest);
          const at = new Date().toISOString();
          const actors = {...source.actors};
          for (const edit of latest.wordEdits ?? []) {
            if (edit.version === base.version && edit.baseAt === base.at && edit.actor) actors[edit.key] = edit.actor;
          }
          data.releases.push({version:next,branch:branchName,parent:base.version===draftVersion?null:base.version,at,publishedAt:at,publishedBy:actorOf(access),
            rows:source.rows.map((row) => row.modifiedAt ? row : {...row,modifiedAt:base.at}),actors,updateLog});
          for (const task of tasks(data)) {
            if (taskBranch(task,data) !== branchName || task.baseVersion !== base.version || task.baseAt !== base.at) continue;
            if (task.status === "applied" && task.appliedAt && !task.publishedVersion) task.publishedVersion = next;
          }
          if(base.version===draftVersion){
 latest.bound=next;latest.wordEdits=[];delete data.initial;
 for(const task of tasks(data))if(taskBranch(task,data)===branchName&&task.baseVersion===draftVersion){task.baseVersion=next;task.baseAt=at}
 }
if(base.version===draftVersion){for(const item of data.wordActivity||[])if(item.version===draftVersion&&item.branch===branchName)item.version=next;for(const r of data.retired||[])if(r.version===draftVersion&&r.branch===branchName)r.version=next;}
          return "发布分支 " + branchName + " · " + next;
        }, "version.publish-branch");
        ui.target = next;
if(base.version===draftVersion)workbench.open();
        return {title:"新版本已发布",message:next + (base.version===draftVersion?" · Main 分支已切换":" · 可在分支管理手动切换")};
      });
  }
  function cancelChange(key) {
    requireEditor(activeAccess);
    const task = key ? tasks().find((entry) => entry.key === key) : undefined;
    if (!key && !recordSelection.size) return;
    const group = pending(state,selectedVersion,selectedBranch)
      .filter((entry) => key ? sameTaskGroup(entry,task) : matchesRecordSelection(entry));
    if (!group.length) return;
    const label = key ? [task.ticket,taskBranch(task),task.id].filter(Boolean).join(" · ") : selectedBranch + " · " + selectedVersion;
    const count = new Set(group.map(recordKey)).size;
    modal(key ? "撤销变更" : "批量撤销变更", "<p>" + esc(label) + "</p><p>确认后，" + count + " 条记录将移入「已撤销」。</p>",
      "确认撤销", async () => {
        await write((data,access) => {
          requireEditor(access);
          for (const previous of group) {
            const latest = tasks(data).find((entry) => entry.key === previous.key);
            if (!latest || latest.status !== "pending" || JSON.stringify(latest) !== JSON.stringify(previous)) {
              throw new Error("该变更已更新，请核对后重新操作。");
            }
            latest.status = "cancelled";
          }
          return "撤销变更 " + label + " · " + count + " 条记录";
        }, "change.review");
        deselectRecords(group);
        return {title:"变更已撤销",message:label};
      });
  }
  function detail(key) {
    const task = tasks().find((entry) => entry.key === key);
    if (!task) return;
    const deleting = task.operation === "delete";
    const writable = activeRole !== "reader" && task.status === "pending" && !deleting && !task.group;
    const related = deleting ? tasks().filter((entry) => sameTaskGroup(entry,task)) : [];
    const detailValues = deleting ? Object.fromEntries(languageOrder.map((code) =>
      [code,distinctText(related,code,(entry) => entry.originalValues ?? entry.values)])) : task.values;
    const rows = (deleting || !writable ? languageOrder : languageCodes).map((code) => '<tr' + (missing(task).includes(code) ? ' class="batch-language-missing"' : "") + '><th scope="row">' + esc(workbench.languageLabel(code)) + '</th><td class="diff-text">'
      + (writable&&!pausedFor(task.module,code) ? '<textarea name="' + esc(code) + '" rows="2">' + esc(detailValues[code]) + '</textarea>' : esc(detailValues[code] || "—"))
      + '</td></tr>').join("");
    modal("变更详情 · " + task.id, "<p>" + esc([task.ticket,taskBranch(task),task.baseVersion].filter(Boolean).join(" · ")) + '</p>'
      + table(["语种","译文"],rows,"变更语种明细"), writable ? "保存" : "完成", async (form) => {
      await write((data, access) => {
        requireEditor(access);
        const latest = tasks(data).find((entry) => entry.key === key);
        if (!latest || latest.status !== "pending" || JSON.stringify(latest.values) !== JSON.stringify(task.values)) throw new Error("该变更已更新。");
        if (!writable) return;
        const values = {...latest.values, ...Object.fromEntries(languageCodes.filter(code=>!pausedFor(task.module,code)).map((code) => [code,form.get(code).trim()]))};
        if (!task.quick && !sources.some((code) => values[code])) throw new Error("请保留至少一种源语种原稿。");
        if (!task.quick) validateText(values,languageCodes);
        if (sources.some((code) => values[code] !== task.values[code])) latest.tickets = {};
        latest.values = values;
        return "更新变更译文 " + task.id;
      }, "change.review");
    }, {closeOnly: !writable});
  }
  function appendDrafts(rows){
    if(inputs.length===1&&!hasInput(inputs[0])&&!inputs[0].module&&!inputs[0].checked)inputs=[];
    if(inputs.length+rows.length>500)throw Error("每批最多 500 行，请减少行数。");
    entryPage=Math.floor(inputs.length/entryPageSize)+1;
    inputs.push(...rows);
    schedulePageSave();
  }
  function addMany(){
    const options=entryModules().map(m=>'<option value="'+esc(m.name)+'">'+esc(m.name)+'</option>').join("");
    modal("批量新增文言",'<label>模块<select name="module" required><option value="">请选择模块</option>'+options+'</select></label><label>新增行数<input type="number" name="count" min="1" max="500" required value="1"></label><p>每批最多 500 行，已有内容将保留。</p>',"确认",form=>{
      const count=Number(form.get("count")),module=form.get("module");
      if(!module||!Number.isInteger(count)||count<1||count>500)throw Error("请选择模块并填写 1 至 500 的整数");
      appendDrafts(Array.from({length:count},()=>({module})));
    });
  }
  async function applyExactTranslations(button){
    if(!recEnabled||operation!=="add"||!isEditor()||button.disabled)return;
    const queries=new Set(inputs.map(row=>termKey(row.zh)).filter(Boolean));
    if(!queries.size)return notice("请先在简体中文列输入或粘贴文言。");
    const toggle=el("recEnabled");
    toggle.disabled=button.disabled=true;
    try{
      const memory=await translationMemory();
      if(!button.isConnected||!recEnabled)return;
      const index=new Map();
      for(const entry of [...readGlossary().items.map(row=>({row,text:termKey(row.zh),standard:true})),...memory]){
        if(!queries.has(entry.text))continue;
        if(!index.has(entry.text))index.set(entry.text,[]);
        index.get(entry.text).push(entry);
      }
      let filled=0,changed=0,unmatched=0;
      for(const draft of inputs){
        const text=termKey(draft.zh);
        if(!text)continue;
        const matches=index.get(text);
        if(!matches){unmatched++;continue}
        const tokens=placeholders(draft.zh);
        const empty=languageCodes.filter(k=>!locked34(draft,k)&&k!=="zh"&&!draft[k]?.trim());
        const ranked=matches.map(entry=>({...entry,available:empty.filter(k=>entry.row[k]?.trim()&&placeholders(entry.row[k])===tokens)}))
          .sort((a,b)=>Number(!!b.standard)-Number(!!a.standard)||Number(b.row.module===draft.module)-Number(a.row.module===draft.module)||b.available.length-a.available.length);
        const before=filled;
        for(const entry of ranked)for(const key of entry.available){
          if(draft[key]?.trim())continue;
          draft[key]=entry.row[key];
          filled++;
        }
        if(filled>before)changed++;
      }
      if(filled){redrawRows();schedulePageSave()}
      notice("已补齐 "+changed+" 行，共 "+filled+" 项译文。"+(unmatched?unmatched+" 行无完全匹配，请手动核对。":""));
    }catch(error){notice(error.message)}
    finally{toggle.disabled=false;button.disabled=!recEnabled}
  }
  function click(button) {
    const {dataset} = button;
    const type = dataset.action;
    if (!type.startsWith("batch-")) return false;
    const value = dataset.id;
    if(type==="batch-exact")applyExactTranslations(button);
    if(type==="batch-many")addMany();
    if(type==="batch-reuse"){
      const item=state.retired.find(x=>x.key===value);
      if(!item)throw Error("未找到废弃记录");
      render("addWords");
      const row=Object.fromEntries(editableKeys.map(k=>[k,item.row[k]||""]));
      row.module=item.row.module;
      appendDrafts([row]);render();
      batchCell(inputs.length-1,"module")?.focus();
      notice("已复制全部译文，请核对模块并使用新 ID。");
    }
    if(type==="batch-suggest"){
      const rows=inputs.map((row,index)=>({row,index}));
      const suggestions=recommendedIds(rows,state.branches);
      let count=0;
      for(const {index,recommendation} of suggestions)if(recommendation&&inputs[index].module){inputs[index].id=recommendation;count++}
      redrawRows();schedulePageSave();
      notice(count?"已填入 "+count+" 个推荐 ID，可继续编辑。":"请先选择有 ID 记录的模块，已有 ID 将保留。");
    }
    if (type === "batch-toggle-clear") toggleClear(Number(value));
    if (type === "batch-module-options") toggleModuleOptions(button);
    if (type === "batch-module-choose") {
      const popup = el("batch-module-options");
      const input = document.querySelector('[data-batch-key="module"][data-batch-row="' + popup.dataset.row + '"]');
      popup.hidePopover();
      if (input) {
        input.value = value;
        change(input);
        input.focus({preventScroll:true});
      }
    }
    if (type === "batch-add" && inputs.length < 500) {
      inputs.push(rowDefaults());
      entryPage = Math.ceil(inputs.length / entryPageSize);
      redrawRows();
      batchCell(inputs.length-1,operation === "add" ? "module" : "id")?.focus();
    }
    if (type === "batch-entry-page") {
      entryPage += Number(value);
      redrawRows();
    }
    if (type === "batch-remove-checked") {
      const count = inputs.filter((row) => row.checked).length;
      if (count && window.confirm("确认删除已勾选的 " + count + " 行草稿？仅删除填写区草稿，已提交的文言不受影响。")) {
        removeDraftRows((row) => row.checked);
        redrawRows();
        showMessage("已删除 " + count + " 行草稿。");
      }
    }
    if (type === "batch-page") { page += Number(value); render(); }
    if (type === "batch-record-clear") { recordSelection.clear(); render(); }
    if (type === "batch-record-page" || type === "batch-record-all") {
      const keys = type === "batch-record-all" ? recordGroups : recordGroups.slice((page-1)*25,page*25);
      const uncheck = type === "batch-record-page" && keys.every((key) => recordSelection.has(key));
      for (const key of keys) {
        if (uncheck) recordSelection.delete(key);
        else recordSelection.add(key);
      }
      render();
      document.querySelector('[data-action="' + type + '"]')?.focus({preventScroll:true});
    }
    if (type === "batch-submit") submit();
    if (type === "batch-file-import") importChangeFile();
    if (type === "batch-export") exportPending();
    if (type === "batch-preview") previewReady();
    if (type === "batch-delete-cancelled" || type === "batch-clear-cancelled") deleteCancelled(value);
    if (type === "batch-import") importReturns();
    if (type === "batch-apply") apply();
    if (type === "batch-apply-one") apply(value);
    if(type==="batch-legacy"){
      const task=tasks().find(t=>t.key===value);
      selectedBranch=taskBranch(task);selectedVersion=task.baseVersion;apply(value);
    }
    if (type === "batch-detail") detail(value);
    if (type === "batch-cancel") cancelChange(value);
    return true;
  }
  function change(node) {
    if (node.hasAttribute("data-record-check")) {
      const key = node.dataset.recordCheck;
      if (node.checked) recordSelection.add(key);
      else recordSelection.delete(key);
      render();
      document.querySelector('[data-record-check="' + CSS.escape(key) + '"]')?.focus({preventScroll:true});
      return true;
    }
    if(node.id==="batch-all"){
      const selectAll = !inputs.some(row => row.checked);
      for(const row of inputs)row.checked=selectAll;
      redrawRows();
      el("batch-all").focus({preventScroll:true});
      return true;
    }
    if (node.hasAttribute("data-entry-check")) {
      const index = Number(node.dataset.entryCheck);
      inputs[index].checked = node.checked;
      redrawRows();
      document.querySelector('[data-entry-check="' + index + '"]')?.focus({preventScroll:true});
      return true;
    }
    if (node.hasAttribute("data-batch-branch")) {
      entryBranches = node.checked ? [...entryBranches,node.value] : entryBranches.filter((name) => name !== node.value);
      render();
      if (operation === "update") {
        for (const id of document.querySelectorAll('[data-batch-key="id"]')) {
          const row = inputs[Number(id.dataset.batchRow)];
          if (!row.matchedId && !pasteFields.some((code) => row[code])) matchId(id,row,true);
        }
      }
      refreshAddedIdNotices();
      return true;
    }
    if (node.id === "batch-summary-branch") {
      recordSelection.clear();
      selectedBranch = node.value;
      selectedVersion = branchOf(selectedBranch).bound;
      page = 1; render(); return true;
    }
    if (node.id === "batch-submitter") {
      recordSelection.clear();
      submitterFilter = node.value;
      page = 1; render(); return true;
    }
    if (node.id === "batch-version") {
      recordSelection.clear();
      selectedVersion = node.value; page = 1; render(); return true;
    }
    if (node.id === "batch-filter") { recordSelection.clear(); filter = node.value; page = 1; render(); return true; }
    if (node.dataset.batchKey === "id") {
      const row = inputs[Number(node.dataset.batchRow)];
      if (operation !== "add") { row.id = node.value; matchId(node,row,true); }
      refreshAddedIdNotices();
      return true;
    }
    if (node.dataset.batchKey === "module") {
      const row = inputs[Number(node.dataset.batchRow)];
      const matched = resolveModuleName(node.value);
      row.module = node.value = matched || node.value;
      sync34(node,row);
      return true;
    }
    return false;
  }
  function refreshAddedIdNotices() {
    if (operation !== "add") return;
    const counts = new Map();
    for (const {id} of inputs) {
      const key = id?.trim().toLowerCase();
      if (key) counts.set(key,(counts.get(key) ?? 0) + 1);
    }
    const conflicts = new Map();
    for (const {name,version} of entryTargets()) {
      const used = new Set(pending(state,version,name).map(({id}) => id.trim().toLowerCase()));
      for (const key of counts.keys()) {
        if (used.has(key)) conflicts.set(key,[...(conflicts.get(key) ?? []),name]);
      }
    }
    for (const node of document.querySelectorAll('[data-batch-key="id"]')) {
      const row = inputs[Number(node.dataset.batchRow)];
      const key = row.id?.trim().toLowerCase();
      const branches = conflicts.get(key);
      const message = branches ? "ID 有未处理记录：" + branches.join("、") : "";
      node.closest("td").querySelector(".batch-id-status").textContent = message;
      node.setAttribute("aria-invalid", String(Boolean(message)));
    }
  }
  function batchCell(index, key) {
    return document.querySelector('[data-batch-row="' + index + '"][data-batch-key="' + CSS.escape(key) + '"]');
  }
  function toggleClear(index, key) {
    const row = inputs[index];
    if (operation !== "update" || !isEditor() || !row) return;
    if (!row.id?.trim()) { showMessage("请先填写当前行的文言 ID。"); return; }
    row.clearAll = !row.clearAll;
    redrawRows();
    if (key) batchCell(index,key)?.focus({preventScroll:true});
    else document.querySelector('[data-action="batch-toggle-clear"][data-id="' + index + '"]')?.focus({preventScroll:true});
    showMessage(row.clearAll ? "已标记清空维护中的语种，合入后保留文言 ID。" : "已恢复当前行译文草稿。");
  }
  function shortcut(event) {
    if (ui.view !== "updateWords" || event.isComposing || event.repeat || !event.ctrlKey || !event.shiftKey
      || event.altKey || event.metaKey || event.key !== "Backspace") return;
    const tr = event.target.closest("tr[data-entry-index]");
    if (!tr) return;
    event.preventDefault();
    toggleClear(Number(tr.dataset.entryIndex),event.target.dataset.batchKey);
  }
  function redrawRows() {
    const scroller = document.querySelector(".bulk-entry-grid .table-scroll");
    const top = scroller?.scrollTop ?? 0;
    const left = scroller?.scrollLeft ?? 0;
    render();
    const next = document.querySelector(".bulk-entry-grid .table-scroll");
    next?.scrollTo(left, top);
  }
  function removeDraftRows(remove) {
    inputs = inputs.filter((row,index) => !remove(row,index));
    if (!inputs.length) inputs.push(rowDefaults());
  }
  function snapshot() {
    return {selectedVersion,selectedBranch,entryBranches,operation,submitterFilter,page,filter,inputs,entryPage,drafts,
      returns:[...returnEdits],checkedRecords:[...recordSelection]};
  }
  function hasUnsaved() {
    return (returnEdits.size>0 && [...groupTranslations().values()].some(g=>g.sent && returnEdits.has(g.key))) || inputs.some(hasInput) || Object.entries(drafts).some(([kind,draft]) => kind !== operation && draft.inputs.some(hasInput));
  }
  function refreshDrafts() {
    entryRelease();
    const lookup = selectedIdLookup();
    const updates = operation === "update" ? inputs : drafts.update?.inputs ?? [];
    for (const row of updates) if (!row.matchedId && !pasteFields.some((code) => row[code])) prepareUpdate(row,lookup);
  }
  function restore(saved) {
    if (!saved) return;
for(const [k,v] of saved.returns||[])returnEdits.set(k,v);
    recordSelection = new Set(saved.checkedRecords ?? []);
    ({selectedVersion,selectedBranch,entryBranches,operation,submitterFilter,page,filter,inputs,entryPage,drafts} = {...snapshot(),...saved});
    if (!saved.operation && saved.inputs) {
      drafts = Object.fromEntries(Object.keys(operations).map((kind) => [kind,{
        inputs:saved.inputs.filter((row) => operationCode(row.operation) === kind),
      }]));
      for (const draft of Object.values(drafts)) if (!draft.inputs.length) draft.inputs = [{}];
      inputs = drafts.add.inputs;
    }
    if (!saved.entryBranches && saved.entryBranch) entryBranches = [saved.entryBranch];
    const oldDeletes = operation === "delete" ? inputs : drafts.delete?.inputs ?? [];
    if (operation === "delete") operation = "update";
    if (oldDeletes.some(({id}) => id?.trim())) {
      const carried = oldDeletes.filter(({id}) => id?.trim()).map(({id,checked}) => ({id,checked,clearAll:true}));
      if (saved.operation === "delete") inputs = [...(drafts.update?.inputs ?? []).filter(hasInput),...carried];
      else if (operation === "update") inputs = [...inputs.filter(hasInput),...carried];
      else drafts.update = {inputs:[...(drafts.update?.inputs ?? []).filter(hasInput),...carried]};
    } else if (saved.operation === "delete") inputs = drafts.update?.inputs ?? [{}];
    delete drafts.delete;
  }
  const returnEdits=new Map();
  function translationCells(group){
    const {id,module}=group.primary,values=group.primary.source||group.primary.values;
    return [[...group.branches].join("、"),id,module,...orderedSources.map(k=>pausedFor(module,k)?"":values[k]),languages[group.code]||group.code,
      returnEdits.get(group.key)?.text??group.original];
  }
  function translationView(){
    const returning=ui.translationTab==="return",scope=returning?"returns":"queue";
    const groups=[...groupTranslations().values()];
    const pending=groups.filter(g=>g.waiting),sent=groups.filter(g=>g.sent);
    const items=(returning?sent:pending).filter(group=>{
      const cells=translationCells(group);
      const status=cells[cells.length-1].trim()?"已返回":"未返回";
      cells[cells.length-1]=status;return matchesColumns(scope,cells,true,group.branches);
    });
    translationKeys=items.map(group=>group.key);
    const available=new Set(translationKeys);
    for(const key of checkedTranslations[scope])if(!available.has(key))checkedTranslations[scope].delete(key);
    if(returning)items.sort((a,b)=>Number(returnEdits.has(b.key))-Number(returnEdits.has(a.key)));
    const pages=Math.max(1,Math.ceil(items.length/50));
    ui.translationPage=Math.min(ui.translationPage||0,pages-1);
    const rows=items.slice(ui.translationPage*50,ui.translationPage*50+50).map(group=>{
      const cells=translationCells(group);
      const value=cells.pop();
      const editor=returning?'<td><textarea rows="2" aria-label="返回译文 '+esc(group.primary.id)+' '+esc(group.code)+'" data-return="'+esc(group.key)+'">'+esc(value)+'</textarea></td>':"";
      const check='<td><input type="checkbox" data-translation-row="'+esc(group.key)+'" aria-label="选择 '+esc(group.primary.id)+' '+esc(group.code)+'"></td>';
      return "<tr>"+check+cells.map(v=>"<td>"+esc(v||"—")+"</td>").join("")+editor+"</tr>";
    }).join("");
    const tab=(key,label,count,active)=>'<button type="button" role="tab" aria-selected="'+active+'" aria-controls="translation-content" data-action="translation-tab" data-id="'+key+'">'+label+'<span>'+count+'</span></button>';
    const tabs='<div class="translation-tabs" role="tablist" aria-label="翻译进度">'+
      tab("pending","待翻译",pending.length,!returning)+tab("return","翻译返回",sent.length,returning)+'</div>';
    const tools=returning?action("导入回译表","translation-import")+action("合入译文","translation-save","","primary"):action("导出待翻译表","translation-export","","primary");
    return heading("多语种翻译","","")+'<section class="panel translation-panel">'+tabs+
      '<div role="tabpanel" id="translation-content"><div class="toolbar actions">'+
      '<span id="translation-selected"></span>'+action("删除","translation-delete","","danger")+action("撤回","translation-undo")+
      (returning?action("退回待翻译","translation-recall"):"")+tools+
      '<span class="translation-total">'+items.length+' 项 · 第 '+(ui.translationPage+1)+' / '+pages+' 页</span>'+
      '<button data-action="translation-page" data-id="-1" '+(ui.translationPage?"":"disabled")+'>上一页</button>'+
      '<button data-action="translation-page" data-id="1" '+(ui.translationPage+1<pages?"":"disabled")+'>下一页</button></div>'+
      searchableTable(scope,["分支","ID","模块",...orderedTitles,"目标语种",...(returning?["返回译文"]:[])],rows)+'</div></section>';
  }
  function draftReturn(node){
    const ticket=node.dataset.return;
    const before=returnEdits.get(ticket)?.before??node.defaultValue;
    if(before===node.value)returnEdits.delete(ticket);
    else returnEdits.set(ticket,{before,text:node.value});
    if(node.value.trim())checkedTranslations.returns.add(ticket);
    else checkedTranslations.returns.delete(ticket);
    syncChecks();
  }
  function saveReturned(){
    const revision=activeAccess.revision;
    const selected=checkedTranslations.returns;
    const groups=groupTranslations();
    const drafts=new Map();
    const origins=new Set();
    for(const key of selected){
      const group=groups.get(key);
      if(!group?.sent)throw Error("送译事项已更新，请刷新后核对");
      const draft=returnEdits.get(key)??{before:group.original,text:group.original};
      if(!draft.text.trim())continue;
      drafts.set(key,draft);
      for(const name of group.branches)origins.add(name);
    }
    if(!drafts.size)throw Error("请勾选已有返回译文的记录");
    const names=[...origins];
    let mergedTicket;
    ticketModal("合入译文","<p>合入 "+drafts.size+" 项至对应分支："+esc(names.join("、"))+"。"+
      (selected.size>drafts.size?"未返回的 "+(selected.size-drafts.size)+" 项将保留。":"")+"</p>","确认合入",async()=>{
      await write((data,access)=>{
        requireEditor(access);
        if(access.revision!==revision)throw Error("数据已更新，请刷新后再核对");
        const latest=groupTranslations(data);
        const updates=[];
        for(const [key,draft] of drafts){
          const group=latest.get(key);
          if(!group?.sent || group.original!==draft.before)throw Error("回译记录已更新，请重新核对");
          if(!draft.text.trim())throw Error("请填写译文："+group.primary.id+" · "+group.code);
          const original=sources.map(k=>(group.primary.source||group.primary.values)[k]).find(v=>v?.trim())||"";
          if(placeholders(draft.text)!==placeholders(original))throw Error("占位符与原稿不一致："+group.primary.id);
          updates.push({group,value:draft.text});
        }
        const at=new Date().toISOString(),ticket=workbench.nextTicket(data);
        mergedTicket=ticket;
        for(const name of names){
          const branch=branchOf(name,data),release=workbench.effectiveRelease(data,branch);
          if(!release)throw Error("找不到对应分支："+name);
          const byId=rowsByWordId(release.rows),byKey=new Map(release.rows.map(r=>[r.key,r]));
          const changes=new Map();
          for(const {group,value} of updates){
            if(!group.branches.has(name))continue;
            const task=group.primary;
            const id=task.id?.trim().toLowerCase();
            const exact=!id && taskBranch(task,data)===name && task.baseAt===release.at && byKey.get(task.originalKey??task.key);
            const matches=id?byId.get(id)||[]:exact?[exact]:[];
            if(!matches.length)throw Error(name+" 中找不到 "+(task.id||"原记录")+"，请核对后再合入");
            for(const row of matches){
              if(pausedFor(row.module,group.code,data))continue;
              if(!changes.has(row))changes.set(row,new Map());
              changes.get(row).set(group.code,value);
            }
          }
          branch.wordEdits=[...(branch.wordEdits||[])];
          for(const [row,values] of changes){
            let edit=branch.wordEdits.find(e=>e.key===row.key && e.version===branch.bound && e.baseAt===release.at);
            if(!edit){edit={key:row.key,version:branch.bound,baseAt:release.at,values:{}};branch.wordEdits.push(edit)}
            const fields=[];
            for(const [code,after] of values){
              if((row[code]||"")!==after)fields.push({code,before:row[code]||"",after});
              edit.values[code]=after;
            }
            edit.modifiedAt=at;edit.actor=actorOf(access);
            workbench.record(data,access,{at,version:branch.bound,branch:name,id:row.id,module:row.module,request:{ticket,request:"文言翻译合入"},operation:"翻译合入",changes:fields});
          }
        }
        for(const {group,value} of updates){
          for(const task of group.members){
            task.values[group.code]=value;
            (task.translationClosed??={})[group.code]="merged";
          }
        }
        const merged=new Set(updates.flatMap(({group})=>group.members.map(task=>JSON.stringify([task.key,group.code]))));
        for(const history of Object.values(data.translationHistory||{})){
          for(const action of history)action.entries=action.entries.filter(e=>!merged.has(JSON.stringify([e.key,e.code])));
          for(let i=history.length-1;i>=0;i--)if(!history[i].entries.length)history.splice(i,1);
        }
        return ticket+" · 文言翻译合入 · "+names.join("、");
      },"change.import");
      for(const key of drafts.keys()){returnEdits.delete(key);selected.delete(key)}
      return {title:"译文已合入",message:mergedTicket+" · "+drafts.size+" 项 · "+names.join("、")};
    });
  }
  return {groupTranslations,translationKey,translationSelect,translationChange,changeTranslations,syncChecks,resetRecordPage(){page=1;recordSelection.clear()},translationView,draftReturn,saveReturned,exportPending,importReturns,view,click,change,paste,input,pending,snapshot,restore,releaseNotes,publish,collectUpdateLog,hasUnsaved,refreshDrafts,shortcut};
})();
;
"use strict";
const workbench = (() => {
let uxObserver;
const primaryLanguages=mainCodes;
  const displayLanguages = prioritize([...primaryLanguages,...languageOrder.filter((code) => !primaryLanguages.includes(code))]);
  const fields = ["id", "module", "linkedBranches", ...uxKeys,...displayLanguages];
  const searchFields = ["id", ...editableKeys];
  const pageSizes = [0,10,20,25,50,100];
  const pageSize = () => Number.isSafeInteger(ui.gridPageSize) && ui.gridPageSize >= 0 ? ui.gridPageSize : 25;
  const languageNames = new Map(languageOrder.map((code,index) => [code,{zh:langName(code),en:columns[index+2]}]));
  const languageAliases = {zh:["中文","汉语","汉文"],en:["英语","英文","美式英文"],ko:["韩文","韩国语","한국어"],
    "English AU":["澳洲英语"],"English UK":["英国英语"],"Chinese (Traditional, Taiwan)":["台湾繁体"]};
  const label = (code) => code==="linkedBranches" ? "ID关联分支" : uxNames[code] ?? languageNames.get(code)?.zh ?? (code === "id" ? "文言 ID" : "模块");
  const emptyTranslations = Object.fromEntries(languageOrder.map((code) => [code,""]));
  const text = (value) => String(value ?? "").normalize("NFKC").toLowerCase();
  let cache, loadingFrame = 0, saving = false, editGroup, pageRows = [];
  function pageSizeControls() {
    const size = pageSize();
    const custom = !pageSizes.includes(size);
    const options = pageSizes.map((value) =>
      '<option value="' + value + '"' + (value === size ? " selected" : "") + '>' + (value || "不限") + '</option>').join("");
    return '<div class="grid-size-controls">' + '<label for="grid-page-size">每页显示</label><select id="grid-page-size" aria-label="每页显示">' + options
      + '<option value="custom"' + (custom ? " selected" : "") + '>自定义</option></select>'
      + '<form id="grid-custom-size"' + (custom ? "" : " hidden") + '><input id="grid-size-number" type="number"'
      + ' aria-label="自定义每页条数" placeholder="条数" min="1" max="' + Number.MAX_SAFE_INTEGER + '" step="1" required'
      + (custom ? ' value="' + size + '"' : '') + '><button type="submit">应用</button></form></div>';
  }
  function locateLanguage(node, next = false) {
    const query = text(node.value.trim());
    const candidates = query ? displayLanguages.map((code) => {
      const {zh,en} = languageNames.get(code);
      const names = [zh,en,...(languageAliases[code] ?? [])].map(text);
      const rank = names.includes(query) ? 0 : names.some((name) => name.startsWith(query)) ? 1
        : names.some((name) => name.includes(query)) ? 2 : 3;
      return {code,rank};
    }).filter(({rank}) => rank < 3).sort((a,b) => a.rank-b.rank) : [];
    const panel = node.closest(".workbench");
    const active = panel.querySelector(".grid-language-target");
    const last = candidates.findIndex(({code}) => code === active?.dataset.language);
    active?.classList.remove("grid-language-target");
    const result = candidates[next ? (last + 1) % candidates.length : 0];
    const message = el("grid-language-result");
    message.textContent = query ? "未找到语种" : "";
    if (!result) return;
    const header = panel.querySelector('th[data-language="' + CSS.escape(result.code) + '"]');
    header.classList.add("grid-language-target");
    const scroll = panel.querySelector(".workbench-scroll");
    const fixed = [...scroll.querySelectorAll("thead th:nth-child(-n+3)")].filter((cell) => getComputedStyle(cell).position === "sticky");
    const offset = fixed.reduce((width,cell) => width + cell.getBoundingClientRect().width,0);
    scroll.scrollLeft += header.getBoundingClientRect().left - scroll.getBoundingClientRect().left - offset - 2;
    message.textContent = label(result.code) + (candidates.length > 1 ? " · " + candidates.length + " 项，回车切换" : "");
  }
  function scope(data = state, name = ui.workBranch) {
    const branch = data.branches.find((item) => item.name === name);
    const release = branch && versionOf(branch.bound, data);
    return {branch, release};
  }
  function effectiveRelease(data, branch) {
    const source = branch?.sheet ?? (branch && versionOf(branch.bound, data));
    if (!source) return undefined;
    return resolved(source, branch);
  }
  function resolved(source, branch) {
    if (cache?.release === source && cache.branch === branch && cache.edits === branch.wordEdits) return cache.value;
    const edits = new Map((branch.wordEdits ?? []).filter((entry) => entry.version === source.version
      && entry.baseAt === source.at).map((entry) => [entry.key,entry]));
    const merge = (row, edit) => ({...row,...edit.values,modifiedAt:edit.modifiedAt});
    const value = edits.size ? {...source, actors:{...source.actors,
      ...Object.fromEntries([...edits.values()].filter(({actor}) => actor).map(({key,actor}) => [key,actor]))}, rows:[
      ...source.rows.flatMap((row) => {
        const edit = edits.get(row.key);
        return edit?.removed ? [] : edit ? [merge(row,edit)] : [row];
      }),
      ...[...edits.values()].filter((edit) => edit.added && !edit.removed).map((edit) => merge(edit.added,edit)),
    ]} : source;
    cache = {release:source,branch,edits:branch.wordEdits,value};
    return value;
  }
  function current() {
    const {branch,release} = scope();
    return release ? resolved(release, branch) : undefined;
  }
  function gridState() {
    return ui.grid ??= {filters:{}, edits:{}, page:1};
  }
  function branchSelected(name) {
    const grid = gridState();
    if (name !== ui.workBranch && hasUnsaved() && !window.confirm("切换分支会清空未保存修改。继续？")) return false;
    ui.workBranch = name;
    ui.workVersion = scope().release?.version ?? "";
    ui.grid = {filters:{},edits:{},page:1,baseAt:scope().release?.at};
    editGroup = undefined;
    return true;
  }
  function open() {
    const draft = gridState();
    const hasEdits = hasUnsaved();
    if (!scope().release) {
      if (hasEdits) return;
      const eligible = state.branches.filter(({bound}) => versionOf(bound));
      const branch = eligible.find((item) => isMainBranch(item.name)) ?? eligible[0];
      if (branch) { ui.workBranch = branch.name; ui.grid = null; }
    }
    const release = scope().release;
    const currentDraft = gridState();
    if (currentDraft.baseAt && release?.at !== currentDraft.baseAt && !hasEdits) {
      Object.assign(currentDraft,{edits:{},removals:{},undo:[],redo:[],checked:[]});
      editGroup = undefined;
    }
    if (!hasEdits || !currentDraft.baseAt) currentDraft.baseAt = release?.at;
    ui.workVersion = release?.version ?? "";
  }
  function view() {
    const {branch} = scope();
    const release = current();
    const grid = gridState();
    const blocked = hasUnsaved() && grid.baseAt !== release?.at;
    const recovery = blocked ? '<div class="toolbar actions"><span>分支版本已变化，旧版草稿已保留。</span>'
      + action("复制草稿","grid-copy-draft") + action("清除旧版草稿","grid-discard-draft","","danger") + '</div>' : "";
    if (!release) return recovery + '<p class="empty">当前分支无可用版本。</p>';
    const names = state.branches.map(({name}) => '<option value="' + esc(name) + '"'
      + (name === branch.name ? " selected" : "") + '>' + esc(name) + '</option>').join("");
    const controls = '<div class="branch-banner">正在编辑分支　<strong>'+esc(branch.name)+'</strong>　·　'+esc(isMainBranch(branch.name)?branch.bound:"独立词表")+'</div><div class="workbench-controls">' + field("当前分支",'<select id="work-branch">' + names + '</select>')
      + '<div class="workbench-version"><span>文言版本</span>' + status(branch.bound) + '</div>'
      + '<div class="workbench-search">' + field("查 ID 或文言", '<input id="grid-query" data-grid-query placeholder="搜索全库" value="' + esc(grid.query ?? "") + '">')
      + '<label class="grid-exact"><input type="checkbox" id="grid-exact"' + (grid.exact ? " checked" : "") + '>精准匹配</label></div>'
      + '<div class="grid-language-search">' + field("定位语种",
        '<input id="grid-language-query" type="search" autocomplete="off" placeholder="输入语种关键词">')
      + '<span id="grid-language-result" role="status"></span></div>'
      + '<div class="actions workbench-tools">' + action("清空筛选","grid-clear")
      + (activeRole !== "reader" ? '<button type="button" data-action="grid-undo" id="grid-undo" title="Ctrl+Z" aria-keyshortcuts="Control+Z">撤销</button>'
        + '<button type="button" data-action="grid-redo" id="grid-redo" title="Ctrl+Y" aria-keyshortcuts="Control+Y">恢复</button>'
        + '<button class="primary" type="button" data-action="grid-save" id="grid-save">保存</button>' : "")
      + '</div></div>';
    const headers = fields.map((code,index) => {
      if(code==="linkedBranches")return '<th scope="col"><div class="grid-column-heading">ID关联分支</div>'+multiControl("preview",code,label(code),grid.filters[code])+'</th>';
      const names = languageNames.get(code);
      const attributes = names ? ' data-language="' + esc(code) + '" class="grid-language-header'
        + (primaryLanguages.includes(code) ? ' grid-primary-language' : '') + '"' : '';
      return '<th scope="col"' + attributes + '><div class="grid-column-heading">'
      + (code === "id" ? '<input type="checkbox" id="grid-check-page" aria-label="全选本页">' : "")
      + '<label for="grid-filter-' + index + '">' + esc(label(code))
      + (names ? '<span lang="en">' + esc(names.en) + '</span>' : '')
      + '</label></div>'+multiControl("preview",code,label(code),grid.filters[code])+'</th>';
    }).join("");
    return '<section class="panel workbench">' + controls + recovery
      + '<div class="preview-toolbar"><div id="grid-page"></div>'
      + '<div class="preview-pager" role="group" aria-label="文言分页">'+pageSizeControls()
      + '<span id="grid-totals" role="status"></span><form class="grid-jump" id="preview-jump"></form></div>'
      + '</div>'
      + '<div class="grid-top-scroll" id="grid-top-scroll" tabindex="0" role="region" aria-label="横向滚动语种列" hidden><div></div></div>'
      + '<div class="workbench-scroll" tabindex="0" aria-label="全量文言库"><table><colgroup>'
      + '<col class="workbench-id"><col class="workbench-module"><col class="workbench-module">' + uxKeys.map(()=>"<col>").join("") + displayLanguages.map(() => '<col class="workbench-language">').join("")
      + '</colgroup><thead><tr>' + headers + '</tr></thead><tbody id="grid-rows"></tbody></table></div>'
      + '<div id="grid-options" class="grid-options" popover></div></section>';
  }
  // Preview entries share the edit timeline, but never enter the persisted draft.
  const previews = () => (ui.grid?.undo ?? []).filter(entry=>entry.preview);
  let previewRows = new Map();
  function withoutPreviews(grid) {
    if (!grid) return grid;
    const keep = entry=>!entry.preview;
    return {...grid,undo:(grid.undo||[]).filter(keep),redo:(grid.redo||[]).filter(keep)};
  }
  function discardPreviews() {
    if (!previews().length && !ui.grid?.redo?.some(e=>e.preview)) return false;
    Object.assign(ui.grid,withoutPreviews(ui.grid));
    previewRows.clear();
    return true;
  }
  function stagePreview(step) {
    const grid=gridState();
    if(saving || grid.baseAt!==scope().release?.at) throw Error("请刷新后重试");
    const occupied=new Set(previews().flatMap(p=>p.actions.map(a=>JSON.stringify([a.name,a.row.key]))));
    for(const {name,row} of step.actions){
      if(occupied.has(JSON.stringify([name,row.key])) || (name===ui.workBranch && grid.edits[row.key]))
        throw Error(name+" 的 "+(row.id||"所选行")+" 已有待保存操作，请先撤销或保存。");
    }
    (grid.undo??=[]).push(step);
    grid.redo=[];
    grid.checked=[];
    editGroup=undefined;
  }
  function previewSummary(){
    const counts=new Map();
    for(const step of previews()) for(const {name} of step.actions){
      const label=step.actionName+" · "+name;
      counts.set(label,(counts.get(label)||0)+1);
    }
    return counts.size ? '<div role="status" class="preview-summary"><strong>预览未保存</strong>　'+
      [...counts].map(([label,n])=>esc(label)+" "+n+" 行").join("　")+"　可撤销，刷新将取消预览</div>" : "";
  }
  function results(skip=null) {
    const grid=gridState(),{branch,release}=scope();
    if(!branch||!release)return [];
    const criteria=Object.entries(grid.filters).filter(([k,v])=>k!==skip&&v?.length).map(([k,v])=>[k,new Set(Array.isArray(v)?v:[v])]);
    const match=multiQuery(grid.query,grid.exact,grid.exact?searchFields:fields,text);
    let rows=current()?.rows||[];
    const archived=(state.retired||[]).filter(x=>x.branchId===branch.id&&x.baseAt===release.at&&x.version===branch.bound);
    if(archived.length)rows=rows.concat(archived.map(item=>({...item.row,binItem:item})));
    return rows.filter(row=>criteria.every(([field,set])=>field==="linkedBranches"?linkedBranches(row.id).some(b=>set.has(b)):set.has(String(row[field]??"")))
       && (match(row)||row.binItem&&grid.query&&text(row.binItem.ticket).includes(text(grid.query))));
  }
  function candidates(col,add){
    for(const row of results(col)){
      if(col==="linkedBranches")linkedBranches(row.id).forEach(add);
      else add(row[col]);
    }
  }
  function updateSave() {
    const button = el("grid-save");
    if (!button) return;
    const grid = gridState();
    const count = new Set([...Object.keys(grid.edits),...Object.keys(grid.removals ?? {})]).size + previews().reduce((n,p)=>n+p.actions.length,0);
    const blocked = count > 0 && grid.baseAt !== scope().release?.at;
    button.disabled = !count || saving || blocked;
    el("grid-undo").disabled = saving || !grid.undo?.length;
    el("grid-redo").disabled = saving || !grid.redo?.length;
    for (const field of document.querySelectorAll("[data-grid-edit]")) field.readOnly = saving || blocked || field.hasAttribute("data-preview-clear");
    button.textContent = saving ? "正在保存…" : count ? "保存 · " + count + " 条" : "保存";
  }
  function setDraft(key, code, value, original, node) {
    const edits = gridState().edits;
    const edit = edits[key] ??= {before:{},values:{}};
    edit.before[code] ??= original;
    if (edit.before[code] === value) {
      delete edit.values[code];
      delete edit.before[code];
    } else edit.values[code] = value;
    if (!Object.keys(edit.values).length) delete edits[key];
    if (node) {
      if (node.value !== value) node.value = value;
      node.parentElement.classList.toggle("grid-edited",Object.hasOwn(edit.values,code));
    }
    updateSave();
  }
  function stepHistory(undoing) {
    if (saving || activeRole === "reader") return;
    const grid = gridState();
    const from = undoing ? grid.undo : grid.redo;
    const entry = from?.pop();
    if (!entry) return;
    if (entry.preview) {
      const to = undoing ? (grid.redo ??= []) : (grid.undo ??= []);
      to.push(entry);
      grid.checked=[];
      editGroup=undefined;
      update();
      schedulePageSave();
      return;
    }
    if (entry.removed) {
      const to = undoing ? (grid.redo ??= []) : (grid.undo ??= []);
      to.push(entry);
      const removals = grid.removals ??= {};
      for (const [key,signature] of Object.entries(entry.removed)) {
        if (undoing) delete removals[key];
        else removals[key] = signature;
      }
      editGroup = undefined;
      update();
      schedulePageSave();
      return;
    }
    const {key,code,before,after} = entry;
    const row = current()?.rows.find((item) => item.key === key);
    if (!row) { updateSave(); return; }
    editGroup = undefined;
    const to = undoing ? (grid.redo ??= []) : (grid.undo ??= []);
    to.push(entry);
    const node = document.querySelector(`[data-grid-row="${CSS.escape(key)}"] [data-grid-edit="${code}"]`);
    setDraft(key,code,undoing ? before : after,row[code] ?? "",node);
    if (!node) notice((undoing ? "已撤回" : "已恢复") + " " + (row.id || "文言") + " · " + label(code));
  }
  function shortcut(event) {
    if (ui.view !== "work" || el("dialog").open || event.isComposing || !event.ctrlKey || event.altKey || event.metaKey || event.shiftKey) return;
    const key = event.key.toLowerCase();
    const query = el("grid-query");
    if (query && key === "f") {
      event.preventDefault();
      query.focus();
      query.select();
    } else if ((key === "z" || key === "y") && !event.target.matches?.("input, select")) {
      if (!el("grid-save")) return;
      event.preventDefault();
      stepHistory(key === "z");
    }
  }
  let membershipState, membershipBranch, membership;
  function linkedBranches(id){
    if(membershipState!==state || membershipBranch!==ui.workBranch){
      membershipState=state; membershipBranch=ui.workBranch; membership=new Map();
      for(const branch of state.branches){
        const ids=new Set((effectiveRelease(state,branch)?.rows||[]).map(row=>row.id).filter(Boolean));
        for(const key of ids){if(!membership.has(key))membership.set(key,[]);membership.get(key).push(branch.name)}
      }
    }
    return membership.get(id)??[];
  }
  function rowMarkup(row) {
    if(row.binItem){
      const item=row.binItem;
      const cells=[...uxKeys,...displayLanguages].map(code=>'<td><textarea readonly rows="2" dir="auto" aria-label="'+esc(label(code)+" · 废弃只读")+'">'+esc(row[code]??"")+'</textarea></td>').join("");
      return '<tr class="retired-slot"><th scope="row"><div class="grid-id-value" title="'+esc(row.id)+'">废弃：'+esc(item.ticket)+' <button type="button" data-action="jump-bin" data-id="'+esc(item.key)+'" aria-label="查看废弃文言" title="查看废弃文言">↗</button><button type="button" data-action="batch-reuse" data-id="'+esc(item.key)+'" title="复制全部译文到新增文言">复用</button></div></th><td>'+esc(row.module||"—")+'</td><td>'+esc(linkedBranches(row.id).join("、")||"—")+'</td>'+cells+'</tr>';
    }
    const edit = gridState().edits[row.key];
    const clearing = previewRows.get(row.key)==="清空" || Boolean(gridState().removals?.[row.key]);
    const cells = [...uxKeys,...displayLanguages].map((code) => {
      if(pausedFor(row.module,code))return '<td class="scopeOff" title="本模块已停用该语种，历史译文仅供查看"><textarea readonly class="scopeOff" rows="2" dir="auto" aria-label="'+esc(label(code))+' · 已停用">'+esc(row[code]||"")+'</textarea></td>';
      const blank=clearing&&!uxKeys.includes(code);const changed = blank || edit && Object.hasOwn(edit.values,code);
      const value = blank ? "" : changed ? edit.values[code] : row[code] ?? "";
      const classes = [primaryLanguages.includes(code) ? "grid-primary-language" : "",changed ? "grid-edited" : ""].filter(Boolean);
      if(code==="uxType"&&activeRole!=="reader")return '<td class="'+classes.join(" ")+'">'+typeControl('data-grid-edit="uxType" aria-label="文言类型"',value)+'</td>';
      return '<td' + (classes.length ? ' class="' + classes.join(" ") + '"' : '') + '>'
        + (activeRole === "reader" ? '<span dir="auto" class="grid-read-text">' + esc(value || "—") + '</span>'
          : '<textarea rows="2" dir="auto" data-grid-edit="' + esc(code) + '"' + (blank ? " readonly data-preview-clear" : "") + ' aria-label="'
            + esc((row.id || "无 ID") + " " + label(code)) + '">' + esc(value) + '</textarea>') + '</td>';
    }).join("");
    return '<tr data-grid-row="' + esc(row.key) + '"><th scope="row"><div class="grid-id-value">'
      + '<input type="checkbox" data-grid-check aria-label="选择 ' + esc(row.id || "无 ID 文言") + '">'
      + '<span>' + esc(row.id || "—") + '</span>'
      + (row.id ? '<button class="grid-copy-icon" type="button" data-action="grid-copy-id" data-id="' + esc(row.key)
        + '" title="复制此 ID" aria-label="复制 ' + esc(row.id) + '"><span aria-hidden="true"></span></button>' : "")
      + '</div></th><td><span class="grid-module-value" title="'
      + esc(row.module || "—") + '">' + esc(row.module || "—") + '</span></td><td>' + esc(linkedBranches(row.id).join("、")||"—") + '</td>' + cells + '</tr>';
  }
  function renderPageRows(body, unlimited, resetScroll) {
    const scroll = body.closest(".workbench-scroll");
    const topScroll = el("grid-top-scroll");
    const scrollTop = resetScroll ? 0 : scroll.scrollTop;
    let drawVisible = null;
    scroll.drawWindow=null;
    if(resetScroll&&scroll.getBoundingClientRect().top<0)window.scrollTo(0,0);
    scroll.classList.toggle("grid-unlimited",unlimited);
    scroll.scrollTop = 0;
    const sizeIdColumn = () => {
      if (!body.isConnected) return;
      const idWidths = Array.from(body.querySelectorAll(".grid-id-value"), (node) => node.offsetWidth);
      const width = Math.max(0,...idWidths) + 18;
      const style = body.closest(".workbench").style;
      if (width > (parseFloat(style.getPropertyValue("--measured-id-width")) || 0)) {
        style.setProperty("--measured-id-width",width + "px");
      }
    };
    if (!pageRows.length) {
      body.innerHTML = '<tr><td colspan="' + fields.length + '" class="empty">没有匹配的文言。</td></tr>';
    } else if (!unlimited) {
      body.innerHTML = pageRows.map(rowMarkup).join("");
    } else {
      const spacer = '<tr class="grid-spacer" aria-hidden="true"><td colspan="' + fields.length + '"></td></tr>';
      body.innerHTML = spacer + spacer;
      const top = body.firstElementChild;
      const bottom = body.lastElementChild;
      const rowHeight = parseFloat(getComputedStyle(scroll).getPropertyValue("--grid-row-height"));
      const rows = pageRows;
      let start = 0, end = 0;
      const draw = () => {
        const y=Math.max(0,-scroll.getBoundingClientRect().top);
        const first = Math.min(rows.length,Math.max(0,Math.floor(y / rowHeight) - 6));
        const last = Math.min(rows.length,Math.ceil((y + innerHeight) / rowHeight) + 6);
        if (first === start && last === end) return;
        while (start < Math.min(first,end)) { top.nextElementSibling.remove(); start++; }
        while (end > Math.max(last,start)) { bottom.previousElementSibling.remove(); end--; }
        if (start === end) start = end = first;
        top.insertAdjacentHTML("afterend",rows.slice(first,start).map(rowMarkup).join(""));
        bottom.insertAdjacentHTML("beforebegin",rows.slice(end,last).map(rowMarkup).join(""));
        top.firstElementChild.style.height = first * rowHeight + "px";
        bottom.firstElementChild.style.height = (rows.length-last) * rowHeight + "px";
        start = first;
        end = last;
        sizeIdColumn();
      };
      draw();
      if (scrollTop) {
        scroll.scrollTop = scrollTop;
        draw();
      }
      drawVisible = () => {
        draw();
        applyVisibleSelection();
      };
    }
    scroll.drawWindow=drawVisible;
    scroll.onscroll = () => {
      if (topScroll.scrollLeft !== scroll.scrollLeft) topScroll.scrollLeft = scroll.scrollLeft;
      drawVisible?.();
    };
    topScroll.onscroll = () => {
      if (!topScroll.hidden && scroll.scrollLeft !== topScroll.scrollLeft) scroll.scrollLeft = topScroll.scrollLeft;
    };
    sizeIdColumn();
    if (document.fonts.status === "loading") document.fonts.ready.then(() => {
      sizeIdColumn();
      syncTopScroll();
    });
  }
  function syncGridHeader(){
    const scroll=document.querySelector(".workbench-scroll");
    if(!scroll)return;
    const offset=Math.max(0,-scroll.getBoundingClientRect().top+el("grid-top-scroll").offsetHeight);
    scroll.querySelector("thead").style.transform="translateY("+offset+"px)";
    scroll.drawWindow?.();
  }
  window.addEventListener("scroll",syncGridHeader,{passive:true});
  window.addEventListener("resize",syncGridHeader);
  function syncTopScroll() {
    const top = el("grid-top-scroll");
    if (!top) return;
    const scroll = top.nextElementSibling;
    const show = scroll.scrollWidth > scroll.clientWidth;
    top.hidden = !show;
    scroll.classList.toggle("grid-has-top-scroll",show);
    top.firstElementChild.style.width = scroll.scrollWidth + "px";
    top.scrollLeft = scroll.scrollLeft;
    syncGridHeader();
  }
  window.addEventListener("resize",syncTopScroll);
  document.fonts.ready.then(syncTopScroll);
  function update(resetScroll = false) {
    const body = el("grid-rows");
    if (!body) return;
    const grid = gridState();
    previewRows = new Map();
    for(const step of previews()) for(const {name,row} of step.actions){
      if(name===ui.workBranch) previewRows.set(row.key,step.actionName);
    }
    const rows = results();
    const size = pageSize();
    const pages = size ? Math.max(1,Math.ceil(rows.length/size)) : 1;
    grid.page = Math.min(Math.max(1,grid.page),pages);
    const start = (grid.page-1)*size;
    pageRows = size ? rows.slice(start,start+size) : rows;
    const panel = body.closest(".workbench");
    if (!panel.dataset.sized33) {
      panel.dataset.sized33="1";
      const resizeColumns=()=>{
       const scroll=panel.querySelector(".workbench-scroll"),all=panel.querySelectorAll("col");
       const area=Math.max(920,scroll.clientWidth-4);
       const fixed=[.195,.073,.069,.09,.065,.077,.094].map(n=>Math.floor(area*n));if(hideHmi)fixed.fill(0,3);
       const widths=[...fixed,...displayLanguages.map((code,i)=>i<3?Math.floor(area*[.125,.109,.103][i]):160)];
       let total=0;
       all.forEach((col,i)=>{
         col.style.width=widths[i]+"px";
         if(i<7)panel.style.setProperty("--uxLeft"+i,total+"px");
         total+=widths[i];
       });
       scroll.querySelector("table").style.width=total+"px";
       syncTopScroll();
      };
      panel.resizeHmi=resizeColumns;resizeColumns();
      uxObserver?.disconnect();
      uxObserver=new ResizeObserver(resizeColumns);
      uxObserver.observe(panel);
      el("grid-custom-size").onsubmit = (event) => {
        event.preventDefault();
        setPageSize(el("grid-size-number").valueAsNumber);
      };
      el("grid-language-query").onkeydown = (event) => {
        if (event.key !== "Enter" || event.isComposing) return;
        event.preventDefault();
        locateLanguage(event.currentTarget,true);
      };
    }
    renderPageRows(body,!size || pageRows.length > 100,resetScroll);
    const total=(current()?.rows.length??0)+(state.retired||[]).filter(x=>x.branchId===scope().branch?.id&&x.baseAt===scope().release?.at&&x.version===scope().branch?.bound).length;
    const staged = Object.keys(grid.removals ?? {}).length;
    const jump = el("preview-jump");
    el("grid-totals").textContent = (size ? "条 / " : "") + "共 " + rows.length + " 条记录　共 " + pages + " 页";
    function pageButton(label, target, path) {
      const disabled = target < 1 || target > pages || target === grid.page;
      return '<button type="button" title="'+label+'" aria-label="'+label+'" data-action="grid-page" data-id="'+target+'"'+(disabled?' disabled':'')+'>'
        + '<svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="'+path+'"/></svg></button>';
    }
    jump.innerHTML = pageButton("第一页",1,"M4 3v10 M12 3L7 8l5 5")
      + pageButton("上一页",grid.page-1,"M10 3L5 8l5 5")
      + '<label for="grid-page-number">第</label><input type="number" aria-label="页码" inputmode="numeric" id="grid-page-number" min="1" max="'+pages+'" value="'+grid.page+'" required><span>页</span>'
      + pageButton("下一页",grid.page+1,"M6 3l5 5-5 5")
      + pageButton("最后一页",pages,"M12 3v10 M4 3l5 5-5 5")
      + '<button type="submit" title="跳转到指定页"'+(pages===1?' disabled':'')+'>GO</button>';
    jump.onsubmit = event => {
      event.preventDefault();
      grid.page = el("grid-page-number").valueAsNumber;
      update(true);
      el("grid-page-number").focus({preventScroll:true});
      schedulePageSave();
    };
    el("grid-page").innerHTML = previewSummary() + '<div class="comparison-pagination"><div class="actions"><span role="status">匹配 ' + rows.length
      + ' / ' + total + ' 条' + '</span>'
      + (staged ? '<span class="tag warn">待保存清空 ' + staged + ' 行</span>' : "")
      + '<span id="grid-selection-count" role="status"></span>'
      + hmiToggle()
      + '<button type="button" data-action="grid-copy-selected-ids" id="grid-copy-selected-ids">复制选中ID</button>'
      + (activeRole !== "reader" ? '<button type="button" data-action="send-preview" id="grid-send">提交翻译</button><button type="button" data-action="export-selected" id="grid-export">导出</button><button type="button" data-action="grid-remove-selected" id="grid-remove-selected" title="清空所选分支内的全部语种译文，保留 ID 和模块">清空</button><button type="button" class="danger" data-action="retire" title="将所选分支的 ID 和全部译文移入废弃文言管理，可批量恢复">删除</button>' : "")
      + '</div></div>';
    updateSelection();
    updateSave();
    syncTopScroll();
  }
  function selectedRows() {
    const keys = new Set(gridState().checked ?? []);
    return (current()?.rows ?? []).filter((row) => keys.has(row.key) && !gridState().removals?.[row.key]);
  }
  function applyVisibleSelection(keys = new Set(gridState().checked ?? [])) {
    for (const box of el("grid-rows").querySelectorAll("[data-grid-check]")) {
      const row = box.closest("tr");
      box.checked = keys.has(row.dataset.gridRow);
      row.classList.toggle("active",box.checked);
    }
  }
  function updateSelection() {
    const selected = selectedRows();
    const keys = new Set(selected.map(({key}) => key));
    applyVisibleSelection(keys);
    const header = el("grid-check-page");
    const selectable=pageRows.filter(r=>!r.binItem);
    const onPage=selectable.filter(r=>keys.has(r.key)).length;
    header.disabled=!selectable.length;
    header.checked=!!selectable.length&&onPage===selectable.length;
    header.indeterminate=onPage>0&&!header.checked;
    if(el("grid-export"))el("grid-export").disabled=!selected.length||saving;
    if(el("grid-send"))el("grid-send").disabled=!selected.length||saving;
    el("grid-selection-count").textContent = selected.length ? "已选 " + selected.length + " 条" : "";
    el("grid-copy-selected-ids").disabled = !selected.some(({id}) => id?.trim());
    const remove = el("grid-remove-selected");
    const retireButton=document.querySelector('[data-action="retire"]');
    if(retireButton)retireButton.disabled=!selected.length || saving;
    if (remove) remove.disabled = !selected.length || saving || (hasUnsaved() && gridState().baseAt !== scope().release?.at);
  }
  const rowSignature = (row) => JSON.stringify(rowFields.map((field) => row[field] ?? ""));
  function setPageSize(size) {
    if (!Number.isSafeInteger(size) || size < 0) return;
    ui.gridPageSize = size;
    gridState().page = 1;
    update(true);
    schedulePageSave();
  }
  function changeSelection(node) {
    if (node.id === "grid-page-size") {
      const custom = node.value === "custom";
      el("grid-custom-size").hidden = !custom;
      if (custom) el("grid-size-number").focus();
      else setPageSize(Number(node.value));
      return true;
    }
    if (node.id !== "grid-check-page" && !node.hasAttribute("data-grid-check")) return false;
    const keys = new Set(gridState().checked ?? []);
    const selectedKeys = node.id === "grid-check-page" ? pageRows.filter(r=>!r.binItem).map(({key}) => key) : [node.closest("tr").dataset.gridRow];
    const select = node.id === "grid-check-page" ? !selectedKeys.some(key => keys.has(key)) : node.checked;
    for (const key of selectedKeys) {
      if (select) keys.add(key);
      else keys.delete(key);
    }
    gridState().checked = [...keys];
    updateSelection();
    schedulePageSave();
    return true;
  }
  function suggestions(node, popup) {
    const field = node.dataset.gridFilter;
    const term = text(node.value.trim());
    const items = new Set();
    for (const row of current()?.rows ?? []) {
      const value = row[field];
      if (value?.trim() && (!term || text(value).includes(term))) items.add(value);
      if (items.size === 60) break;
    }
    popup.innerHTML = [...items].map((value) => '<button type="button" data-action="grid-select-option" data-id="'
      + esc(value) + '">' + esc(value) + '</button>').join("") || '<p>没有匹配的选项</p>';
  }
  function toggleOptions(value) {
    const popup = el("grid-options");
    const field = el("grid-filter-" + value);
    toggleChoicePopup(popup, field, () => {
      popup.dataset.index = value;
      suggestions(field,popup);
    });
  }
  function input(node, event) {
    const grid = gridState();
    if (node.id === "grid-language-query") {
      if (!event?.isComposing) locateLanguage(node);
    } else if (node.hasAttribute("data-grid-query") || node.id === "grid-exact") {
      if (node.id === "grid-exact") grid.exact = node.checked;
      else grid.query = node.value;
      grid.page = 1;
      cancelAnimationFrame(loadingFrame);
      loadingFrame = requestAnimationFrame(() => update(true));
    } else if (node.dataset.gridFilter) {
      grid.filters[node.dataset.gridFilter] = node.value;
      grid.page = 1;
      const popup = el("grid-options");
      if (popup.matches(":popover-open") && el("grid-filter-" + popup.dataset.index) === node) suggestions(node,popup);
      else if(node.value && !event?.isComposing && document.activeElement===node){
        popup.dataset.index=node.id.slice("grid-filter-".length);
        toggleChoicePopup(popup,node,()=>suggestions(node,popup),false);
      }
      cancelAnimationFrame(loadingFrame);
      loadingFrame = requestAnimationFrame(() => update(true));
    } else if (node.dataset.gridEdit) {
      const key = node.closest("tr").dataset.gridRow;
      const code = node.dataset.gridEdit;
      const row = current().rows.find((entry) => entry.key === key);
      if (!row || saving) return;
      const original = row[code] ?? "";
      const before = grid.edits[key]?.values[code] ?? original;
      const after = node.value;
      if (before === after) return;
      const undo = grid.undo ??= [];
      const type = event?.inputType;
      const typing = ["insertText","deleteContentBackward","deleteContentForward"].includes(type);
      const now = Date.now();
      if (typing && editGroup?.node === node && editGroup.type === type && now - editGroup.at < 800) {
        undo.at(-1).after = after;
      } else {
        undo.push({key,code,before,after});
        if (undo.length > 150 && !undo[0].preview) undo.shift();
      }
      editGroup = typing ? {node,type,at:now} : undefined;
      grid.redo = [];
      setDraft(key,code,after,original,node);
    }
  }
  async function save() {
    if(saving || !hasUnsaved())return;
    if(previews().length && !Object.keys(gridState().edits).length){
      const rev=activeAccess.revision;
      ticketModal("保存清空操作",previewSummary().replace("可撤销，刷新将取消预览","确认后写入工单"),"确认保存",async()=>{await commitTargets([],rev)});
      return;
    }
    const origin=scope().branch,grid=gridState(),src=current(),keys=[...new Set([...Object.keys(grid.edits||{}),...Object.keys(grid.removals||{})])];
    const revision=activeAccess.revision;
    const srcMap=new Map(src.rows.map(r=>[r.key,r]));
    const options=state.branches.map(br=>{
      const same=br.name===origin.name,rows=effectiveRelease(state,br)?.rows||[],ids=new Map();
      for(const r of rows){const arr=ids.get(r.id)||[];arr.push(r);ids.set(r.id,arr)}
      let missing=0,ambiguous=0,different=0;
      const mapping={};
      for(const key of keys){const r=srcMap.get(key),matches=same&&r?[r]:r?.id?(ids.get(r.id)||[]):[];
        if(!matches.length){missing++;continue}if(matches.length!==1){ambiguous++;continue}
        const to=matches[0];mapping[key]=to;
        if(!same&&languageOrder.some(k=>(to[k]||"")!==(r[k]||"")))different++;
      }
      return {br,same,missing,ambiguous,different,mapping};
    });
    const onlyUX=!previews().length&&!Object.keys(grid.removals||{}).length&&Object.values(grid.edits).every(e=>Object.keys(e.values).every(k=>uxKeys.includes(k)));
    (onlyUX?modal:ticketModal)("选择保存到哪些分支",'<p>此处选择手动编辑的目标分支。清空将按已确认的预览一并保存。跨分支按唯一 ID 匹配，只覆盖本次编辑的字段；清空操作涉及全部语种。</p>'+options.map((o,i)=>'<label class="target-option"><input type="checkbox" name="target" value="'+i+'" '+(o.missing||o.ambiguous?'disabled':o.same?'checked':'')+'> <b>'+esc(o.br.name)+'</b> · '+esc(o.br.sheet?'独立词表':o.br.bound)+' · 缺失 '+o.missing+' · 重复 '+o.ambiguous+' · 当前值不同 '+o.different+'</label>').join(""),"保存到所选分支",async form=>{
      const targets=form.getAll("target").map(i=>options[Number(i)]);if(!targets.length)throw Error("请至少选择一个可用分支");
      const different=targets.filter(t=>t.different);
      if(different.length && !confirm("以下分支存在同 ID 不同文言："+different.map(t=>t.br.name+"（"+t.different+" 行）").join("、")+"。确认用本次修改覆盖所选字段？"))throw Error("已取消覆盖，可重新选择分支。");
      await commitTargets(targets,revision);return {title:"保存完成",message:targets.map(o=>o.br.name).join("、")};
    });
  }
  async function commitTargets(targets,revision) {
    if (saving) return;
    const {branch,release} = scope();
    const grid = gridState();
    const edits = structuredClone(grid.edits);
    const removals = {...grid.removals};
    const pending=previews();
    if ((!pending.length && !Object.keys(edits).length && !Object.keys(removals).length) || !release || grid.baseAt !== release.at) return;
    saving = true;
    editGroup = undefined;
    updateSave();
    let ticket;
    try {
      await write((data,access) => {
        if (access.role === "reader") throw new Error("当前账号仅可查询。");
        if(access.revision!==revision)throw Error("工作区已变化，请取消并刷新后重新核对。");
        const summaries=pending.map(step=>{
          if(step.actions.some(a=>targets.some(t=>t.br.name===a.name && Object.values(t.mapping).some(row=>row.key===a.row.key))))
            throw Error("手动修改与预览涉及同一分支的同一行，请调整目标分支或撤销冲突操作。");
          return applyRecycle(data,access,step.operation,step.actions,step.revision);
        });
        for(const target of targets){
        const branch=target.br,release=scope(state,branch.name).release;
        const latest = scope(data,branch.name);
        if (!latest.release || latest.release.version !== release.version || latest.release.at !== release.at) {
          throw new Error("分支绑定版本已变化，请重新打开网页后核对。");
        }
        const actual = new Map(resolved(latest.release,latest.branch).rows.map((row) => [row.key,row]));
        const at = new Date().toISOString();
        const batch = newRecordKey();
        function recordApplied(row, changes, operation) {
          ticket ??= nextTicket(data);
          const id = row.id;
          const module = row.module;
          const originalValues = Object.fromEntries(languageOrder.map((code) => [code,row[code] ?? ""]));
          const values = {...originalValues,...Object.fromEntries(changes.map(({code,after}) => [code,after]))};
          const createdBy = access.user?.name || access.user?.email || "—";
          (data.changeRequests ??= []).push({key:newRecordKey(),batch,ticket,branch:branch.name,
            baseVersion:release.version,baseAt:release.at,id,module,operation,originalKey:row.key,originalValues,values,tickets:{},
            status:"applied",quick:true,createdBy,createdAt:at,appliedAt:at,appliedVersion:release.version});
          record(data,access,{at,version:release.version,branch:branch.name,id,module,
            operation:operation === "delete" ? "清空" : "修改",request:{ticket},changes});
        }
        latest.branch.wordEdits ??= [];
        for (const [key,signature] of Object.entries(target.same?removals:Object.fromEntries(Object.keys(removals).map(k=>[target.mapping[k].key,rowSignature(target.mapping[k])])))) {
          if (access.role === "reader") throw new Error("只读账号不能删除文言。");
          const row = actual.get(key);
          if (!row || rowSignature(row) !== signature) throw new Error("有待删除文言已变化，草稿已保留，请刷新后核对。");
          const changes = languageOrder.filter((code) => !pausedFor(row.module,code)&&row[code]).map((code) => ({code,before:row[code],after:""}));
          if (!changes.length) continue;
          let saved = latest.branch.wordEdits.find((entry) => entry.key === key && entry.version === release.version && entry.baseAt === release.at);
          if (!saved) {
            saved = {key,version:release.version,baseAt:release.at,values:{}};
            latest.branch.wordEdits.push(saved);
          }
          for(const c of changes)saved.values[c.code]="";
          Object.assign(saved,{modifiedAt:at,actor:access.user?.name || access.user?.email || ""});
          recordApplied(row,changes,"delete");
        }
        for (const [sourceKey,edit] of Object.entries(edits)) {
          const key=target.mapping[sourceKey].key;
          if(Object.hasOwn(removals,sourceKey))continue;
          if (Object.hasOwn(removals,key)) continue;
          const row = actual.get(key);
          if (!row) throw new Error("文言已删除。草稿已保留，请刷新后核对。");
          const conflicts = !target.same ? [] : Object.keys(edit.values).filter((code) => (row[code] ?? "") !== edit.before[code]
            && (row[code] ?? "") !== edit.values[code]);
          if (conflicts.length) {
            const details = conflicts.map((code) => ({code,latest:row[code] ?? "",mine:edit.values[code],before:edit.before[code]}));
            throw Object.assign(new Error("同一译文已被修改。"),{details,key,id:row.id});
          }
          const changes = editableKeys.filter((code) => !pausedFor(row.module,code)&&Object.hasOwn(edit.values,code)
            && edit.values[code] !== (row[code] ?? "")).map((code) => ({code,before:row[code] ?? "",after:edit.values[code]}));
          if (!changes.length) continue;
          let saved = latest.branch.wordEdits.find((entry) => entry.key === key && entry.version === release.version && entry.baseAt === release.at);
          if (!saved) {
            saved = {key,version:release.version,baseAt:release.at,values:{}};
            latest.branch.wordEdits.push(saved);
          }
          for(const c of changes)saved.values[c.code]=c.after;
          saved.modifiedAt = at;
          saved.actor = access.user?.name || access.user?.email || "";
          const ux=changes.filter(c=>uxKeys.includes(c.code)),translations=changes.filter(c=>!uxKeys.includes(c.code));
          if(ux.length)summaries.push(uxSummary(branch.name,row,ux));
          if(translations.length)recordApplied(row,translations,"update");
        }
        latest.branch.wordEdits = [...latest.branch.wordEdits];
        }
        if(ticket)summaries.push(ticket+" · 分支译文修改 · "+targets.map(o=>o.br.name).join("、"));
        return summaries.join(" / ") || undefined;
      }, "word.edit");
      cache = null;
      discardPreviews();
      grid.checked=[];
      for (const key of Object.keys(removals)) {
        delete grid.removals[key];
        delete grid.edits[key];
      }
      if (Object.keys(removals).length) {
        grid.undo = (grid.undo ?? []).filter((entry) => !entry.removed && !Object.hasOwn(removals,entry.key));
        grid.redo = (grid.redo ?? []).filter((entry) => !entry.removed && !Object.hasOwn(removals,entry.key));
      }
      for (const [key, edit] of Object.entries(edits)) {
        const draft = grid.edits[key];
        if (!draft) continue;
        for (const code of Object.keys(edit.values)) {
          if (draft.values[code] === edit.values[code]) delete draft.values[code];
          else if (Object.hasOwn(draft.values,code)) draft.before[code] = edit.values[code];
        }
        if (!Object.keys(draft.values).length) delete grid.edits[key];
      }
      update();
      notice(pending.length ? "已保存预览，操作详情可在工单记录中查看。" : ticket ? "已保存 · " + ticket + " · " + branch.name : "已处理页面信息，变更记录见操作日志。");
    } catch (error) {
      throw error;
    }
    finally { saving = false; updateSave(); schedulePageSave(); }
  }
  function nextTicket(data) {
    let last = data.changeTicketSequence ?? 0;
    for (const {ticket} of [...(data.changeRequests ?? []),...(data.wordActivity ?? [])]) {
      const match = new RegExp("^"+ticketPrefix+"(\\d{8})$").exec(ticket ?? "");
      if (match) last = Math.max(last,Number(match[1]));
    }
    if (last >= 99999999) throw new Error("工单编号已用尽。");
    data.changeTicketSequence = last + 1;
    return ticketPrefix + String(last + 1).padStart(8,"0");
  }
  function record(data, access, fields) {
    const {request,changes,...entry} = fields;
    if (!changes.length && !["删除","弃用","清空","删除","恢复","永久删除","翻译合入"].includes(entry.operation)) return;
    const user = access.user?.name || access.user?.email || "—";
    data.wordActivity ??= [];
    data.wordActivity.unshift({...entry,changes,actor:user,ticket:request?.ticket?.trim() ?? "",
      requester:request?.requester?.trim() || user,request:request?.request?.trim() || "文言" + entry.operation,
      comment:request?.comment?.trim() ?? ""});
  }
  function changeLog() {
    const entries = state.wordActivity ?? [];
    const format = new Intl.DateTimeFormat("zh-CN",{year:"numeric",month:"2-digit",day:"2-digit",hour:"2-digit",minute:"2-digit",hourCycle:"h23"});
    const rows = entries.map((item,index) => {
      const key = String(entries.length - index - 1);
      const draft = ui.activityNotes?.[key];
      const comment = draft?.value ?? item.comment ?? "";
      const scopeLabel=item.version==="分支表 · "+item.branch?item.version:[item.version,item.branch].filter(Boolean).join(" · ");
      const langNames=item.changes.map(c=>activityLanguage(c.code));
      if(!matchesColumns("history",[format.format(new Date(item.at)),item.ticket,item.requester,item.request,item.module,
        [scopeLabel,item.operation,item.id,...langNames,...item.changes.flatMap(c=>[c.before,c.after])].join(" "),comment]))return "";
      const note = activeRole === "reader" ? esc(comment || "—") : '<div class="history-note">'
        + '<textarea rows="2" data-activity-note="' + key + '" aria-label="备注 ' + esc(item.id || "无 ID") + '">'
        + esc(comment) + '</textarea><button type="button" data-action="activity-save-note" data-id="' + key + '"'
        + (draft?.value.trim() ? "" : " disabled") + '>保存</button></div>';
      const changes = item.changes;
      const details=changes.map(({code,before,after})=>'<div class="change-line"><b>'+esc(activityLanguage(code))+'</b><span dir="auto">'+esc(before||"—")+'</span><i>→</i><span dir="auto">'+esc(after||"—")+'</span></div>').join("");
      const title='<strong>'+esc(item.id||"无 ID")+'</strong><div class="change-meta">'+esc(scopeLabel)+(changes.length?' · '+changes.length+' 个语种':' · '+esc(item.operation))+'</div>';
      const content=details?'<details'+(changes.length<=2?' open':'')+'><summary>'+title+'</summary><div class="change-listing">'+details+'</div></details>':title;
      return '<tr><td><time>'+esc(format.format(new Date(item.at))).replace(" ","<br>")+'</time></td><td>'+esc(item.ticket||"—")+'</td><td>'+esc(item.requester)+'</td><td>'+esc(item.request)+'</td><td>'+esc(item.module||"—")+'</td><td>'+content+'</td><td>'+note+'</td></tr>';
    }).join("");
    return heading("工单记录","","")+'<section class="panel word-history">'+searchableTable("history",["日期","工单编号","请求负责人","请求事项","模块","更新内容","备注"],rows,"有效文言修改记录")+'</section>';
  }
  const activityNames = new Intl.DisplayNames("zh-CN",{type:"language"});
  const activityLocales = "ko en-US es-MX fr-CA pt-BR zh-Hans ja en-AU en-GB de fr-FR it es-ES pt-PT ro nl da sv no pl cs sk ru uk sl hr bg lt lv el fi et hu tr ar hi bn mr te ta gu kn or ml pa zh-Hant id ms vi th fa he kk uz".split(" ");
  function activityLanguage(code) {
    const index = fullOrder.indexOf(code);
    return index >= 0 ? activityNames.of(activityLocales[index]) : label(code) ?? code;
  }
  function historyRows(release) {
    const ancestry = new Map();
    for (let child = release; child?.parent && !ancestry.has(child.parent); child = versionOf(child.parent)) {
      ancestry.set(child.parent,{branch:child.branch,at:child.at});
    }
    const date = new Intl.DateTimeFormat("sv-SE",{year:"numeric",month:"2-digit",day:"2-digit"});
    return (state.wordActivity ?? []).filter((item) => {
      if (item.version === release.version) return true;
      const source = ancestry.get(item.version);
      return source?.branch && item.branch === source.branch && item.at <= source.at;
    }).map((item) => [
      date.format(new Date(item.at)).replaceAll("-","."), [item.version,item.branch].filter(Boolean).join(" · "),
      item.ticket,item.requester,item.request,item.module,item.changes.map(({code}) => activityLanguage(code)).join("、"),
      item.operation + " · " + (item.id || "无 ID"),item.comment,
    ]);
  }
  function activityEntry(data,key) {
    return (data.wordActivity ?? []).at(-1-Number(key));
  }
  function activitySignature(item) {
    return JSON.stringify([item.at,item.version,item.branch,item.id,item.module,item.ticket,item.actor,item.changes]);
  }
  function inputNote(node) {
    if (!node.hasAttribute("data-activity-note")) return;
    const key = node.dataset.activityNote;
    const item = activityEntry(state,key);
    if (!item) return;
    const drafts = ui.activityNotes ??= {};
    const draft = drafts[key] ?? {signature:activitySignature(item),before:item.comment ?? ""};
    if (node.value === (item.comment ?? "")) delete drafts[key];
    else drafts[key] = {...draft,value:node.value};
    node.nextElementSibling.disabled = !drafts[key]||!node.value.trim();
  }
  async function saveNote(key) {
    const draft = ui.activityNotes?.[key];
    if (!draft) return;
    const button = document.querySelector('[data-action="activity-save-note"][data-id="' + key + '"]');
    button.disabled = true;
    try {
      await write((data,access) => {
        if (access.role === "reader") throw new Error("当前账号仅可查询。");
        const item = activityEntry(data,key);
        if (!item || activitySignature(item) !== draft.signature) throw new Error("记录已变化，草稿已保留。");
        if ((item.comment ?? "") === draft.value) return;
        if ((item.comment ?? "") !== draft.before) throw new Error("备注已被其他人修改。草稿已保留，请复制草稿后刷新核对。");
        if(!draft.value.trim())throw Error("工单备注不能为空。");item.comment = draft.value.trim();
        return "更新操作记录备注 · " + (item.id || "无 ID");
      },"activity.note");
      const current = ui.activityNotes[key];
      if (current === draft) delete ui.activityNotes[key];
      else if (current) current.before = draft.value;
      render();
      notice("备注已保存。");
    } catch (error) { notice(error.message); button.disabled = false; }
  }
  function command(type, value) {
    if (type === "grid-copy-draft") {
      copy(JSON.stringify({edits:gridState().edits,removals:gridState().removals ?? {}},null,2));
      return true;
    }
    if (type === "grid-discard-draft") {
      if (window.confirm("确定清除当前分支的旧版草稿？")) {
        Object.assign(gridState(),{edits:{},removals:{},undo:[],redo:[]});
        open();
        render();
      }
      return true;
    }
    if (type === "grid-page") { gridState().page = Number(value); update(true); schedulePageSave(); }
    else if (type === "grid-clear") {
      Object.assign(gridState(), {filters:{},query:"",exact:false,page:1});
      render();
    }
    else if (type === "grid-save") save();
    else if (type === "grid-remove-selected") recycle("删除");
    else if (type === "grid-undo" || type === "grid-redo") stepHistory(type === "grid-undo");
    else if (type === "grid-options") toggleOptions(value);
    else if (type === "grid-select-option") {
      const popup = el("grid-options");
      const field = el("grid-filter-" + popup.dataset.index);
      field.value = value;
      popup.hidePopover();
      field.focus({preventScroll:true});
      input(field);
    }
    else if (type === "grid-copy-id") {
      const row = current()?.rows.find(({key}) => key === value);
      if (row?.id) copy(row.id);
    } else if (type === "grid-copy-selected-ids") {
      const ids = new Map();
      for (const {id} of selectedRows()) {
        const key = id?.trim().toLowerCase();
        if (key && !ids.has(key)) ids.set(key,id.trim());
      }
      if (ids.size) copy([...ids.values()].join("\n"));
    }
    else return false;
    return true;
  }
  const hasUnsaved = (includePreview=true) => saving || Boolean((includePreview && previews().length) || Object.keys(ui.grid?.edits ?? {}).length || Object.keys(ui.grid?.removals ?? {}).length);
  const hasUnsavedNotes = () => Boolean(Object.keys(ui.activityNotes ?? {}).length);
  return {candidates,stagePreview,withoutPreviews,discardPreviews,selectedRows,view,open,update,input,branchSelected,effectiveRelease,record,changeLog,command,shortcut,hasUnsaved,changeSelection,
    historyRows,inputNote,saveNote,hasUnsavedNotes,nextTicket,emptyTranslations,languageLabel:label};
})();
;
"use strict";
const preferredLanguages = { zh: "简体中文", en: "English US", ko: "한국어", de: "Deutsch" };
const languages = Object.fromEntries(languageOrder.map((field, index) => [field, preferredLanguages[field] ?? columns[index + 2]]));
const tabs = {logs:"操作日志",home:"首页", translations:"多语种翻译",retired:"废弃文言管理", work: "文言预览", addWords:"新增文言", updateWords:"修改文言", modules: "模块明细", versions: "版本管理", branches: "分支管理", activity: "工单记录", guide: "使用说明" };
const ui = { diffType:"", diffModule:"", diffQuery:"", diffPage:1, view: "work", workBranch: "", workVersion: "", base: "", page: 0, target: "" };
const el = (id) => document.getElementById(id);
const moduleFields = {
  customer: "客户负责人", product: "产品经理", hmi: "HMI", developer: "开发", qa: "测试", repository: "文言代码仓库路径",
};
if(configuredIds)moduleFields.moduleCode="模块代号";
function registerModules(data, rows) {
  data.modules ??= [];
  const registered = new Set(data.modules.map((module) => module.name));
  for (const {module} of rows) {
    if (!module || registered.has(module)) continue;
    registered.add(module);
    data.modules.push({ id: newRecordKey(), name: module, customer: "", product: "", hmi: "", developer: "", qa: "", repository: "" });
  }
}
let state;
let activeRole;
let activeUser;
let activeAccess;
const roleLabels = {reader:"可读",editor:"可编辑",manager:"可管理"};
function canManageBranches(access = activeAccess) {
  return access?.role !== "reader" && access?.capabilities?.manageBranches === true;
}
function requireBranchPermission(access) {
  if (!canManageBranches(access)) {
    throw new Error("当前账号没有执行此分支管理操作的权限。");
  }
}
let writeQueue = Promise.resolve();
let queuedWrites = 0;
function write(update, operation) {
  if(activeRole==="reader")throw Error("只读账号无法提交");
  queuedWrites++;
  const ticketNote=el("dialog").open?el("dialog-body").querySelector("[name=reason]")?.value.trim():"";
  const expected=activeAccess.revision;
  const run = writeQueue.then(async () => {
    for (let attempt = 0; ; attempt++) {
      const latest = await workspaceBackend.load();
      if(latest.revision!==expected)throw Error("其他用户已保存，请先刷新数据并核对后重试。");
      if (latest.user?.id !== activeAccess.user?.id) throw new Error("登录账号已变化，请重新打开页面。");
      if (operation?.startsWith("branch.")) requireBranchPermission(latest);
      if (operation?.startsWith("version.") && latest.role !== "manager") throw new Error("当前账号没有导入发布版本的权限。");
      const doc=latest.document,prior=doc.wordActivity?.length||0,seq=doc.changeTicketSequence||0;
      const entry = update(doc, latest);
      const added=(doc.wordActivity?.length||0)-prior;
      if(added>0||doc.changeTicketSequence>seq){
        if(!ticketNote)throw Error("请填写工单备注。");
        for(const item of doc.wordActivity.slice(0,added))item.comment=ticketNote;
      }
      if (!entry) return;
      try {
        useWorkspace(await workspaceBackend.save(latest.revision,latest.document,entry,operation));
        return;
      } catch (error) {
        if (error.status === 409 && operation === "word.edit" && attempt === 0) continue;
        if (error.status === 409) throw new Error("工作区刚刚有新的保存。草稿已保留，请点「刷新数据」核对后重试。");
        if (error.status === 403) throw new Error("当前账号没有执行该更改的权限。");
        throw error;
      }
    }
  }).finally(() => { queuedWrites--; });
  writeQueue = run.catch(() => {});
  return run;
}
let noticeTimer;
function notice(message) {
  clearTimeout(noticeTimer);
  el("notice").textContent = message;
  noticeTimer = setTimeout(() => { el("notice").textContent = ""; }, 4200);
}
const esc = (value = "") => String(value).replace(/[&<>"']/g, (c) => ({ "&":"&amp;", "<":"&lt;", ">":"&gt;", '"':"&quot;", "'":"&#39;" })[c]);
const time = (value) => new Date(value).toLocaleString("zh-CN");
const status = (text, warn = false) => `<span class="tag ${warn ? "warn" : ""}">${esc(text)}</span>`;
const action = (label, type, id = "", kind = "") => `<button type="button" class="${kind}" data-action="${type}" data-id="${esc(id)}">${label}</button>`;
const versionOf = (version, data = state) => version===draftVersion?data.initial:data.releases.find((item) => item.version === version) ?? data.branches.find(b=>b.sheet && b.bound===version)?.sheet;
const versionOptions = (selected) => state.releases.toReversed().map(({version}) => `<option ${version === selected ? "selected" : ""}>${esc(version)}</option>`).join("");
function heading(title, summary, actions = "") {
  return `<div class="heading"><div><h1>${title}</h1>${summary ? `<p>${summary}</p>` : ""}</div><div class="actions">${actions}</div></div>`;
}
function exportSelected(){
  const rows=workbench.selectedRows();
  if(!rows.length)throw Error("请勾选文言");
  const enabled=new Set(languageOrder.filter(k=>rows.some(r=>!pausedFor(r.module,k)))),picked=new Set(maintainedLanguageOrder.filter(k=>enabled.has(k)));
  modal("导出选中文言",'<p>'+esc(ui.workBranch)+' · '+rows.length+' 行，固定导出 ID、模块和四列 HMI 信息。仅导出已保存内容。</p><div id="export-picker"></div>',"确认导出",()=>{
    if(!picked.size)throw Error("请至少选择一个语种");
    const indices=rowFields.map((key,i)=>i<6||picked.has(key)?i:-1).filter(i=>i>=0);
    const project=row=>indices.map(i=>row[i]);
    const book=createTableWorkbook("Master_DB",project(masterHeaders),masterRows(rows).map(project));
    downloadSheet(book,"文言表_"+ui.workBranch+"_"+Date.now()+".xlsx");
  });
  const host=el("export-picker");
  function redraw(){
    host.innerHTML=languageButtons(enabled,picked,languageOrder);
    el("dialog-submit").disabled=!picked.size;
  }
  bindLanguages(host,enabled,picked,redraw);redraw();
}
function languageButtons(enabled,picked,order=maintainedLanguageOrder){
  const buttons=order.map(code=>'<button type="button" data-pick="'+esc(code)+'" aria-pressed="'+picked.has(code)+'" '+(enabled.has(code)?'':'disabled title="已有内容或不在维护范围"')+'>'+esc(workbench.languageLabel(code))+'</button>').join("");
  return '<div class="pickbar"><b>目标语种 · 已选 '+picked.size+' / '+enabled.size+'</b><button type="button" data-pick="all">全选</button><button type="button" data-pick="none">全不选</button></div><div class="langpicks">'+buttons+'</div>';
}
function bindLanguages(host,enabled,picked,refresh){
  host.onclick=e=>{
    const code=e.target.closest("[data-pick]")?.dataset.pick;
    if(!code)return;
    if(code==="none")picked.clear();
    else if(code==="all")enabled.forEach(c=>picked.add(c));
    else if(enabled.has(code))picked.has(code)?picked.delete(code):picked.add(code);
    refresh();
  };
}
function sendPreview(){
  const rows=workbench.selectedRows(),branch=ui.workBranch,revision=activeAccess.revision;
  if(!rows.length)throw Error("请勾选文言");
  if(rows.some(r=>ui.grid.edits[r.key]||(ui.grid.undo||[]).some(step=>step.preview&&step.actions.some(a=>a.name===branch&&a.row.key===r.key))))throw Error("请先保存或撤销所选行的预览修改，再提交翻译。");
  const enabled=new Set(maintainedLanguageOrder.filter(k=>rows.some(r=>!pausedFor(r.module,k)))),picked=new Set();
  modal("提交翻译",'<p>'+esc(branch)+' · 已选 '+rows.length+' 行，自动跳过各模块停用的语种，可重新翻译已有内容。</p><div id="send-picker"></div>',"确认提交",async()=>{
    if(!picked.size)throw Error("请选择语种");
    let count=0;
    await write((data,access)=>{
      if(revision!==access.revision)throw Error("请刷新后重试");
      const br=data.branches.find(b=>b.name===branch),base=versionOf(br.bound,data);
      const groups=changeWorkflow.groupTranslations(data);
      const seen=new Set();
      for(const row of rows){
        const codes=[...picked].filter(code=>{
          if(pausedFor(row.module,code,data))return false;
          const key=changeWorkflow.translationKey(row.id,code,row.key);
          if(seen.has(key)||groups.get(key)?.branches.has(branch))return false;
          seen.add(key);return true;
        });
        if(!codes.length)continue;
        const source=Object.fromEntries(languageOrder.map(c=>[c,row[c]||""]));
        const values={...source},tickets={};
        for(const code of codes){
          values[code]="";
          const g=groups.get(changeWorkflow.translationKey(row.id,code,row.key));
          if(g?.sent)tickets[code]=g.members.find(m=>m.tickets?.[code]).tickets[code];
        }
        (data.changeRequests??=[]).push({key:newRecordKey(),operation:"translation",branch,baseVersion:br.bound,baseAt:base.at,originalKey:row.key,module:row.module,id:row.id,source,values,tickets,sendMissing:true,requested:codes,status:"applied",createdBy:access.user.name,createdAt:new Date().toISOString()});
        count+=codes.length;
      }
      if(!count)throw Error("所选任务均已在翻译流程中，无需重复提交。");
      return "提交翻译 · "+count+" 项";
    },"change.submit");
    for(const step of ui.grid.undo||[])if(step.preview&&step.revision===revision)step.revision=activeAccess.revision;
    ui.grid.checked=[];
    return {title:"提交成功",message:branch+" · 已提交 "+count+" 项，重复任务自动合并。"};
  });
  const host=el("send-picker");
  const refresh=()=>{host.innerHTML=languageButtons(enabled,picked);el("dialog-submit").disabled=!picked.size};
  bindLanguages(host,enabled,picked,refresh);refresh();
}
function jumpBin(key){
  delete columnFilters.bin;
  render("retired");
  const tr=[...document.querySelectorAll("[data-bin]")].find(n=>n.dataset.bin===key)?.closest("tr");
  if(!tr)return notice("记录已恢复或永久删除");
  tr.scrollIntoView({block:"center"});
  tr.classList.add("binflash");
  setTimeout(()=>tr.classList.remove("binflash"),1000);
}
const termsOf=s=>String(s??"").trim().split(/[\s,，;；、]+/).filter(Boolean);
function multiQuery(s,exact,fields,normalize){
  const raw=String(s??"").trim();
  if(!raw)return ()=>true;
  const terms=exact?raw.split(/[,，;；、\n\t]+/).map(t=>t.trim().toLowerCase()).filter(Boolean):termsOf(raw).map(normalize);
  return row=>fields.some(k=>exact?terms.includes(String(row[k]??"").toLowerCase()):terms.some(t=>normalize(row[k]).includes(t)));
}
function multiControl(scope,col,name,value){
  const vals=Array.isArray(value)?value:value?[value]:[];
  const labels=vals.map(v=>v||"（空白）");
  return '<button type="button" class="multi-trigger" aria-label="筛选'+esc(name)+'" data-multi="'+scope+'" data-col="'+esc(col)+'" title="'+esc(labels.join("、"))+'" aria-pressed="'+!!vals.length+'"><span>'+esc(vals.length>1?"已选 "+vals.length+" 项":labels[0]||"")+'</span>▾</button>';
}
function showMulti(trigger){
  const scope=trigger.dataset.multi,col=trigger.dataset.col,grid=scope==="preview",diff=scope==="diff";
  const filters=grid?ui.grid.filters:(columnFilters[scope]??={});
  const raw=filters[col]||[],initial=Array.isArray(raw)?raw:[raw],selected=new Set(initial);
  const counts=new Map();
  function add(v){v=String(v??"");counts.set(v,(counts.get(v)||0)+1)}
  if(grid)workbench.candidates(col,add);
  else if(diff)comparisonData().entries.forEach(({before,after})=>new Set([before,after].filter(Boolean).map(r=>r.module||"")).forEach(add));
  else for(const cells of filterCandidates.get(scope)||[]){
    if(!matchesColumns(scope,cells,false,cells.names,col))continue;
    if(cells.names && Number(col)===branchColumn[scope])cells.names.forEach(add);
    else add(cells[col]);
  }
  if(scope==="returns"&&col===String(4+sourceCodes.length))for(const v of ["已返回","未返回"])if(!counts.has(v))counts.set(v,0);
  selected.forEach(v=>{if(!counts.has(v))counts.set(v,0)});
  const box=document.createElement("div");
  box.className="multibox";box.popover="manual";box.anchorButton=trigger;
  box.innerHTML='<textarea rows="2" aria-label="筛选关键词" placeholder="支持多个关键词，用空格、逗号或换行分隔"></textarea><div class="filterbar"><label><input type="checkbox">全选</label><label><input type="checkbox" class="strict-filter">精准匹配</label><small></small></div><div class="multilist"></div><footer><button type="button">清除</button><button type="button">取消</button><button type="button" class="primary">确认</button></footer>';
  document.body.append(box);
  const search=box.querySelector("textarea"),list=box.querySelector(".multilist"),all=box.querySelector("input");
  const [clear,cancel,ok]=box.querySelectorAll("button");
  let shown=[],limit=0,manual=false;
  const exact=box.querySelector(".strict-filter"),history=[];
  let pos=-1;
  function remember(){
    const prev=history[pos];
    if(prev&&prev.q===search.value&&prev.exact===exact.checked&&prev.manual===manual&&prev.values.length===selected.size&&prev.values.every(v=>selected.has(v)))return;
    history.splice(pos+1);
    history.push({q:search.value,exact:exact.checked,manual,values:[...selected]});
    if(history.length>60)history.shift();
    pos=history.length-1;
  }
  function restore(i){
    if(!history[i])return;
    pos=i;
    const item=history[i];
    search.value=item.q;exact.checked=item.exact;manual=item.manual;
    selected.clear();item.values.forEach(v=>selected.add(v));
    find(true);
  }
  function keys(e){
    if(!box.matches(":popover-open")||e.isComposing)return;
    const key=e.key.toLowerCase();
    if(key==="escape"){e.preventDefault();e.stopImmediatePropagation();box.hidePopover();trigger.focus();return}
    if(!(e.ctrlKey||e.metaKey)||!["z","y"].includes(key))return;
    e.preventDefault();e.stopImmediatePropagation();
    restore(pos+(key==="y"||e.shiftKey?1:-1));
  }
  document.addEventListener("keydown",keys,true);
  function sync(){
    const n=shown.reduce((sum,v)=>sum+Number(selected.has(v)),0);
    all.checked=n>0&&n===shown.length;all.indeterminate=n>0&&!all.checked;all.disabled=!shown.length;
    box.querySelector("small").textContent=shown.length+" 项 · 已选 "+selected.size;
    ok.disabled=!selected.size&&!initial.length;
  }
  function more(){
    const end=Math.min(limit+100,shown.length);
    for(;limit<end;limit++){
      const v=shown[limit],label=document.createElement("label");
      label.innerHTML='<input type="checkbox" '+(selected.has(v)?"checked":"")+'><span>'+esc(v||"（空白）")+'</span><small>'+counts.get(v)+'</small>';
      label.firstChild.onchange=e=>{manual=true;e.target.checked?selected.add(v):selected.delete(v);sync();remember()};
      list.append(label);
    }
  }
  function draw(){
    list.replaceChildren();limit=0;list.scrollTop=0;more();sync();
    if(!shown.length)list.textContent="没有匹配项";
  }
  function find(restoring=false,composing=false){
    const raw=search.value.normalize("NFKC").trim().toLowerCase();
    const terms=exact.checked?raw.split(/[,，;；、\n\t]+/).map(v=>v.trim()).filter(Boolean):termsOf(raw.toLowerCase());
    const wanted=new Set(terms);
    if(exact.checked&&terms.length===1&&!Array.from(counts.keys()).some(v=>v.normalize("NFKC").toLowerCase()===terms[0]))termsOf(raw).forEach(t=>wanted.add(t));
    shown=[...counts.keys()].filter(v=>{
      const normalized=(v||"（空白）").normalize("NFKC");
      return !terms.length||(exact.checked?wanted.has(normalized.toLowerCase()):terms.some(t=>normalized.toLowerCase().includes(t)));
    });
    if(!restoring&&!manual){selected.clear();(terms.length?shown:initial).forEach(v=>selected.add(v))}
    draw();
    if(!restoring&&!composing)remember();
  }
  list.onscroll=()=>{if(list.scrollTop+list.clientHeight+60>=list.scrollHeight)more()};
  all.onchange=()=>{
    manual=true;
    const remove=shown.every(v=>selected.has(v));
    shown.forEach(v=>remove?selected.delete(v):selected.add(v));
    draw();remember();
  };
  search.addEventListener("input",e=>find(false,e.isComposing));
  search.addEventListener("compositionend",()=>find());
  exact.onchange=()=>{manual=false;find()};
  function apply(values){
    if(values.length)filters[col]=values;else delete filters[col];
    box.hidePopover();
    const scroller=trigger.closest(".workbench-scroll,.table-scroll"),left=scroller?.scrollLeft;
    if(grid){ui.grid.page=1;ui.grid.checked=[]}
    if(diff)ui.diffPage=1;
    if(["queue","returns"].includes(scope)){ui.translationPage=0;changeWorkflow.translationSelect("none")}
    if(["add","update"].includes(scope))changeWorkflow.resetRecordPage();
    if(scope==="library")filterKnowledge();else render();
    if(scroller)document.querySelector('[data-multi="'+scope+'"][data-col="'+CSS.escape(col)+'"]')?.closest(".workbench-scroll,.table-scroll")?.scrollTo(left,0);
  }
  clear.onclick=()=>{search.value="";find(true);remember();search.focus()};cancel.onclick=()=>box.hidePopover();ok.onclick=()=>apply(selected.size===counts.size?[]:[...selected]);
  box.ontoggle=e=>{if(e.newState==="closed"){document.removeEventListener("keydown",keys,true);box.remove()}};
  box.showPopover();find();
  const r=trigger.getBoundingClientRect();
  box.style.left=Math.max(6,Math.min(r.left,innerWidth-box.offsetWidth-10))+"px";
  const below=innerHeight-r.bottom-12,above=r.top-12;
  const down=below>=box.offsetHeight||below>=above;
  box.style.maxHeight=Math.max(140,down?below:above)+"px";
  box.style.top=(down?r.bottom+4:Math.max(4,r.top-box.offsetHeight-4))+"px";
  search.focus({preventScroll:true});
}
document.addEventListener("click",event=>{
  const trigger=event.target.closest("[data-multi]");
  const active=document.querySelector(".multibox:popover-open");
  if(active&&!active.contains(event.target)){
    active.hidePopover();
    if(active.anchorButton===trigger)return;
  }
  if(trigger)showMulti(trigger);
});
const columnFilters = Object.create(null);
const optionPanel=document.createElement("div");
optionPanel.id="column-options";
optionPanel.className="grid-options";
optionPanel.popover="auto";
document.body.append(optionPanel);
let filterCandidates=new Map();
const branchColumn={queue:0,returns:0,add:1,update:1,bin:3};
function branchChooser(scope,value,index=0){
  const options=state.branches.map(({name})=>'<option value="'+esc(name)+'"'+(name===value?' selected':'')+'>'+esc(name)+'</option>').join("");
  return '<div class="branch-filter"><select aria-label="筛选分支" data-branch-filter="'+scope+'" data-column="'+index+'"><option value="">全部分支</option>'+options+'</select></div>';
}
function matchesColumns(scope,cells,collect=true,branches=null,skip=null){
  if(collect){
    if(!filterCandidates.has(scope))filterCandidates.set(scope,[]);
    if(branches)cells.names=branches;
    filterCandidates.get(scope).push(cells);
  }
  return Object.entries(columnFilters[scope]||{}).every(([i,value])=>{
    if(i===skip||!value?.length)return true;
    const vals=Array.isArray(value)?value:[value];
    return Number(i)===branchColumn[scope]&&branches?vals.some(v=>branches.has(v)):vals.includes(String(cells[i]??""));
  });
}
function searchableTable(scope,headers,body,label=""){
  const translation=scope==="returns"||scope==="queue";
  const selection=translation?['<input id="translation-all" type="checkbox" aria-label="全选筛选结果">']:[];
  const columns=headers.map((name,i)=>{
    if(scope==="modules" && !["模块名","产品经理","HMI","开发","测试"].includes(name))return name;
    if(scope==="bin" && name==="选择")return '<input type="checkbox" id="bin-all" aria-label="全选废弃记录">';
    return ["选择","操作"].includes(name)?name:name+multiControl(scope,i,name,columnFilters[scope]?.[i]);
  });
  return table([...selection,...columns],body,label);
}
function columnOptions(input){
  const popup=el("column-options");
  const {scope,column}=input.dataset;
  const term=input.value.trim().normalize("NFKC").toLowerCase();
  const values=new Set();
  for(const cells of filterCandidates.get(scope)||[]){
    const value=String(cells[column]??"").trim();
    if(value && value.normalize("NFKC").toLowerCase().includes(term))values.add(value);
    if(values.size===60)break;
  }
  toggleChoicePopup(popup,input,()=>{
    popup.replaceChildren();
    for(const value of values){
      const button=document.createElement("button");
      button.type="button";button.textContent=value;
      button.onclick=()=>{popup.hidePopover();input.value=value;filterColumn(input,false)};
      popup.append(button);
    }
    if(!values.size)popup.innerHTML="<p>没有匹配的选项</p>";
  },false);
}
el("content").addEventListener("click",event=>{
  const button=event.target.closest("[data-choices]");
  if(button)columnOptions(button.previousElementSibling);
});
function table(headers, body, scrollLabel = "") {
  const scrollAttributes = scrollLabel ? ` tabindex="0" role="region" aria-label="${esc(scrollLabel)}"` : "";
  return `<div class="table-scroll"${scrollAttributes}><table><thead><tr>${headers.map((value) => `<th scope="col">${value}</th>`).join("")}</tr></thead><tbody>${body || `<tr><td colspan="${headers.length}" class="empty">暂无数据</td></tr>`}</tbody></table></div>`;
}
function field(label, html) {
  return `<label class="field"><span>${label}</span>${html}</label>`;
}
function toggleChoicePopup(popup, input, fill, focusOptions = true) {
  const button = input.nextElementSibling;
  if (popup.matches(":popover-open")) {
    const same = button.getAttribute("aria-expanded") === "true";
    popup.hidePopover();
    if (same) return;
  }
  const bounds = input.parentElement.getBoundingClientRect();
  const width = Math.min(320, document.documentElement.clientWidth - 16);
  const spaceBelow = window.innerHeight - bounds.bottom - 12;
  popup.style.left = Math.max(8,Math.min(bounds.left,document.documentElement.clientWidth-width-8)) + "px";
  popup.style.top = spaceBelow >= 160 ? (bounds.bottom+4) + "px" : "auto";
  popup.style.bottom = spaceBelow >= 160 ? "auto" : (window.innerHeight-bounds.top+4) + "px";
  popup.style.maxHeight = Math.min(250,spaceBelow >= 160 ? spaceBelow : bounds.top-12) + "px";
  fill();
  popup.onbeforetoggle = (event) => button.setAttribute("aria-expanded", String(event.newState === "open"));
  popup.showPopover({source:button});
  if (focusOptions) popup.querySelector("button")?.focus({preventScroll:true});
}
function sortedModules(data = state) {
  return data.modules.toSorted((left, right) => left.name.localeCompare(right.name, "zh-CN"));
}
function modulePicker(selectedName, optional = false) {
  const empty = optional ? "未分配" : "请选择模块";
  return `<select name="module" ${optional ? "" : "required"}>
    <option value="">${empty}</option>
    ${sortedModules().filter((module) => module.name !== missingIdModule || selectedName === missingIdModule).map((module) => `<option value="${esc(module.id)}" ${selectedName === module.name ? "selected" : ""}>${esc(module.name)}</option>`).join("")}
  </select>`;
}
function resolveModule(data, id, optional = false) {
  if (!id && optional) return "";
  const module = data.modules.find((entry) => entry.id === id);
  if (!module) throw new Error("请选择「模块明细」中已有的功能模块。");
  return module.name;
}
const comparisonFields = {id:"文言 ID", module:"模块", ...languages};
const comparisonCodes = Object.keys(comparisonFields);
const diffTypes = ["新增", "修改", "删除"];
const diffPageSize = 10;
const comparisonText = (value) => String(value ?? "").normalize("NFKC").toLowerCase();
const diffModuleLabel = (value) => value || "未分配";
let comparisonCache;
function rowsByWordId(rows) {
  const byId = new Map();
  for (const row of rows) {
    const id = row.id?.trim().toLowerCase();
    if (!id) continue;
    if (!byId.has(id)) byId.set(id, []);
    byId.get(id).push(row);
  }
  return byId;
}
function diff(base, target) {
  if (base === target) return [];
  const old = rowsByWordId(base.rows);
  const next = rowsByWordId(target.rows);
  const entries = [];
  function add(before, after, type) {
    const fields = comparisonCodes.filter((code) => (before?.[code] ?? "") !== (after?.[code] ?? ""));
    if (before && after && !fields.some((code) => code !== "id" && code !== "module")) return;
    entries.push({key:String(entries.length), before, after, fields, type,
      actor: target.actors?.[(after ?? before).key] ?? ""});
  }
  for (const id of new Set([...old.keys(), ...next.keys()])) {
    const prior = old.get(id) ?? [];
    const current = next.get(id) ?? [];
    if (!prior.length || !current.length) {
      for (const row of prior) add(row, null, "删除");
      for (const row of current) add(null, row, "新增");
      continue;
    }
    const unmatched = new Set(current);
    const sameKeys = new Map(current.map((row) => [row.key,row]));
    const changed = [];
    const unpaired = [];
    for (const before of prior) {
      const after = sameKeys.get(before.key);
      if (after) {
        unmatched.delete(after);
        add(before,after,"修改");
      } else unpaired.push(before);
    }
    for (const before of unpaired) {
      const same = [...unmatched].find((after) => comparisonCodes.every((code) =>
        code === "id" || code === "module" || (before[code] ?? "") === (after[code] ?? "")));
      if (same) unmatched.delete(same);
      else changed.push(before);
    }
    const remaining = [...unmatched];
    for (let index = 0; index < Math.max(changed.length, remaining.length); index++) {
      const before = changed[index], after = remaining[index];
      add(before,after,!before ? "新增" : !after ? "删除" : "修改");
    }
  }
  return entries;
}
function comparisonVersions(){
  return [...state.releases.toReversed().map(release=>({release,key:release.version,label:release.version})),
    ...state.branches.filter(b=>b.sheet).map(b=>({release:b.sheet,key:"sheet:"+b.id,label:"分支表 · "+b.name,owner:b}))];
}
function comparisonOptions(source){
  return comparisonVersions().map(v=>'<option value="'+esc(v.key)+'"'+(v.key===source.key?' selected':'')+'>'+esc(v.label)+'</option>').join("");
}
function comparisonSource({release,key,owner,label}, selection) {
  const branches = owner ? [owner] : state.branches.filter(b=>!b.sheet && b.bound===release.version);
  const branch = selection === "snapshot" ? null : branches.find(({name}) => "branch:" + name === selection)
    ?? branches.find(({name}) => isMainBranch(name)) ?? branches[0];
  return {release,key,owner,label,branch,branches,value:branch ? "branch:" + branch.name : "snapshot"};
}
function comparisonSourceField(id, source) {
  if (!source.branches.length) return "";
  const options = [['snapshot',source.owner?'分支表快照':'发布快照'],...source.branches.map(({name}) => ["branch:" + name,name + "生效数据"])];
  return field(id === "diff-base-source" ? "基线来源" : "目标来源",'<select id="' + id + '">' +
    options.map(([value,label]) => '<option value="' + esc(value) + '"' + (value === source.value ? " selected" : "")
      + '>' + esc(label) + '</option>').join("") + '</select>');
}
function comparisonData() {
  const versions=comparisonVersions();
  const baseSource=comparisonSource(versions.find(v=>v.key===ui.base) ?? versions[Math.max(0,state.releases.length-1)],ui.diffBaseSource);
  const targetSource=comparisonSource(versions.find(v=>v.key===ui.target) ?? versions[0],ui.diffTargetSource);
  const cached = comparisonCache;
  if (cached?.state === state && cached.baseSource.release === baseSource.release && cached.baseSource.value === baseSource.value
    && cached.targetSource.release === targetSource.release && cached.targetSource.value === targetSource.value) return cached;
  const base = baseSource.branch ? workbench.effectiveRelease(state,baseSource.branch) : baseSource.release;
  const target = targetSource.branch ? workbench.effectiveRelease(state,targetSource.branch) : targetSource.release;
  const entries = diff(base, target);
  const modules = new Set();
  const counts = Object.fromEntries(diffTypes.map((type) => [type, 0]));
  for (const {before, after, type} of entries) {
    if (before) modules.add(before.module ?? "");
    if (after) modules.add(after.module ?? "");
    counts[type]++;
  }
  comparisonCache = {state,baseSource,targetSource,base,target,entries,counts,modules: [...modules].sort((a,b) => a.localeCompare(b, "zh-CN"))};
  return comparisonCache;
}
function comparisonFilters({counts, modules, entries}) {
  if (ui.diffModule && !modules.some((module) => "module:" + module === ui.diffModule)) ui.diffModule = "";
  const chip = (value, label, count) => '<button type="button" data-action="diff-type" data-id="' + value
    + '" aria-pressed="' + (ui.diffType === value) + '">' + label + ' <span>' + count + '</span></button>';
  const options = modules.map((module) => {
    const value = "module:" + module;
    return '<option value="' + esc(value) + '"' + (ui.diffModule === value ? " selected" : "") + '>' + esc(diffModuleLabel(module)) + '</option>';
  }).join("");
  return `<div class="diff-controls">
    <div class="diff-type-picker" role="group" aria-label="变更类型">
      ${chip("", "全部", entries.length)}${diffTypes.map((type) => chip(type, type, counts[type])).join("")}
    </div>
    ${field("模块",multiControl("diff","module","模块",columnFilters.diff?.module))}
    ${field("搜索差异", '<input type="search" id="diff-query" placeholder="输入文言 ID 或内容" value="' + esc(ui.diffQuery) + '">')}
    ${action("清空筛选", "diff-clear")}
  </div>`;
}
function filterComparison(entries) {
  const query = comparisonText(ui.diffQuery.trim());
  return entries.filter(({type, before, after, fields}) =>
    (!ui.diffType || type === ui.diffType)
    && (!columnFilters.diff?.module || [before,after].some(row=>row&&columnFilters.diff.module.includes(row.module||"")))
    && (!query || [before?.id, after?.id, ...fields.flatMap((code) => [before?.[code], after?.[code]])]
      .some((value) => termsOf(query).some(term=>comparisonText(value).includes(term)))));
}
function comparisonResults({entries}) {
  if (!entries.length) return '<p class="empty" role="status">两个版本没有文言差异。</p>';
  const filtered = filterComparison(entries);
  if (!filtered.length) return '<p class="empty" role="status">没有符合筛选条件的差异。</p>';
  const totalPages = Math.ceil(filtered.length / diffPageSize);
  ui.diffPage = Math.min(ui.diffPage, totalPages);
  const start = (ui.diffPage - 1) * diffPageSize;
  const rows = filtered.slice(start, start + diffPageSize).map(({key, before, after, fields, type, actor}) => {
    const id = before && after && before.id !== after.id
      ? (before.id || missingIdModule) + " → " + (after.id || missingIdModule) : (after ?? before).id || missingIdModule;
    const module = before && after && before.module !== after.module
      ? diffModuleLabel(before.module) + " → " + diffModuleLabel(after.module) : diffModuleLabel((after ?? before).module);
    const summary = type === "修改" ? fields.length + " 个字段变化" : type === "新增" ? "新增文言" : "删除文言";
    return `<tr><td class="diff-kind"><strong class="${type === "删除" ? "diff-remove" : "diff-add"}">${type}</strong></td>
      <td><strong>${esc(id)}</strong></td><td>${esc(module)}</td><td>${summary}</td><td>${esc(actor || "—")}</td>
      <td>${action("对照", "diff-detail", key)}</td></tr>`;
  }).join("");
  const pages = totalPages > 1 ? `<div class="actions">
    <button type="button" data-action="diff-page" data-id="-1" ${ui.diffPage === 1 ? "disabled" : ""}>上一页</button>
    <label class="diff-page-label">第 <input type="number" id="diff-page" aria-label="差异页码" min="1" max="${totalPages}" value="${ui.diffPage}"> / ${totalPages} 页</label>
    <button type="button" data-action="diff-page" data-id="1" ${ui.diffPage === totalPages ? "disabled" : ""}>下一页</button>
  </div>` : "";
  return `<div class="comparison-pagination">
    <span role="status">显示 ${start + 1}–${Math.min(start + diffPageSize, filtered.length)} 项，共 ${filtered.length} 项</span>
    ${pages}</div>${table(["变更类型","文言 ID","模块","变化摘要","操作人","操作"], rows, "版本差异结果")}`;
}
function updateComparisonResults(focusId) {
  const results = el("comparison-results");
  results.innerHTML = comparisonResults(comparisonData());
  if (focusId) {
    const button = results.querySelector('[data-action="diff-page"][data-id="' + focusId + '"]');
    (button?.disabled ? el("diff-page") : button)?.focus({preventScroll:true});
  }
}
function updateComparisonControls() {
  const comparison = comparisonData();
  el("comparison-count").textContent = comparison.entries.length + " 项";
  const controls = el("comparison-filters");
  controls.innerHTML = comparisonFilters(comparison);
  styleDropdowns(controls);
  updateComparisonResults();
}
function diffDetail(key) {
  const {baseSource, targetSource, entries} = comparisonData();
  const entry = entries.find((candidate) => candidate.key === key);
  if (!entry) return;
  const {before, after, fields, type, actor} = entry;
  const id = (after ?? before).id || missingIdModule;
  const rows = fields.map((code) => `<tr><th scope="row">${esc(comparisonFields[code])}</th>
    <td class="diff-text" dir="auto">${esc(before?.[code] || "—")}</td>
    <td class="diff-text" dir="auto">${esc(after?.[code] || "—")}</td></tr>`).join("");
  modal(type + "文言 · " + id,
    '<div class="comparison-detail"><p class="help">操作人 ' + esc(actor || "—") + '</p>'
      + table(["字段", "修改前 · " + esc(baseSource.label), "修改后 · " + esc(targetSource.label)], rows, "文言差异对照")
      + '</div>', "完成", () => {}, {closeOnly:true});
}
const minuteTime = new Intl.DateTimeFormat("zh-CN", {
  year:"numeric", month:"2-digit", day:"2-digit", hour:"2-digit", minute:"2-digit", hourCycle:"h23",
});
function versionTime(value) {
  return value && Number.isFinite(new Date(value).getTime()) ? minuteTime.format(new Date(value)) : "—";
}
function versionHistoryDetails(release, data = state) {
  const version = release.version;
  const logs = release.publishedAt
    ? (data.log ?? []).filter(({at}) => at >= release.publishedAt)
    : data.log ?? [];
  const overwrite = logs.find(({action}) => action.startsWith("覆盖版本 " + version + " · "));
  const publish = logs.findLast(({action}) => action.startsWith("导入版本 " + version + " · ")
    || action.startsWith("发布 " + version + "，")
    || action.includes(" · 发布并绑定 " + version + " · "));
  return {
    publishedAt: Object.hasOwn(release, "publishedAt") ? release.publishedAt
      : overwrite ? publish?.at ?? null : release.at,
    publishedBy: release.publishedBy ?? publish?.actor ?? null,
    modifiedAt: release.modifiedAt ?? overwrite?.at ?? null,
    modifiedBy: release.modifiedBy ?? overwrite?.actor ?? null,
  };
}
function versionBranchStats(release) {
  return state.branches.filter(({bound}) => bound === release.version)
    .toSorted((a,b) => Number(isMainBranch(b.name)) - Number(isMainBranch(a.name)))
    .map((branch) => {
      const effective = workbench.effectiveRelease(state,branch);
      const lastChange = (branch.wordEdits ?? []).reduce((latest,edit) => {
        if (edit.version !== release.version || edit.baseAt !== release.at || !edit.modifiedAt) return latest;
        return !latest || edit.modifiedAt > latest.modifiedAt ? edit : latest;
      },null);
      return {name:branch.name,count:effective.rows.length,lastChange};
    });
}
function versionLiveDetails(release, stats) {
  const details = versionHistoryDetails(release);
  for (const {name,lastChange} of stats) {
    if (!lastChange?.modifiedAt || lastChange.modifiedAt <= (details.modifiedAt ?? "")) continue;
    const event = state.wordActivity?.find(({at,version,branch}) =>
      at === lastChange.modifiedAt && version === release.version && branch === name);
    details.modifiedAt = lastChange.modifiedAt;
    details.modifiedBy = event?.actor ?? lastChange.actor ?? null;
  }
  return details;
}
function versionDetail(version) {
  const release = versionOf(version);
  const stats = versionBranchStats(release);
  const details = versionLiveDetails(release,stats);
  const fields = [
    ["版本号", release.version],
    ...(stats.length ? stats.map(({name,count}) => [name + "生效条数",count + " 条"]) : []),
    [stats.length ? "发布快照条数" : "文言数量", release.rows.length + " 条"],
    ["初版发布时间", versionTime(details.publishedAt)],
    ["发布人", details.publishedBy || "—"],
    ["最新修改时间", versionTime(details.modifiedAt)],
    ["修改人", details.modifiedBy || "—"],
  ];
  const live = stats.map(({name}) => {
    const branch = state.branches.find((item) => item.name === name);
    const updateLog = changeWorkflow.collectUpdateLog(release,workbench.effectiveRelease(state,branch));
    return updateLog.length ? '<h3>' + esc(name) + ' · 生效变更</h3>' + changeWorkflow.releaseNotes({updateLog}) : "";
  }).join("");
  modal("版本详情", '<dl class="version-details">' + fields.map(([label, value]) =>
    '<dt>' + label + '</dt><dd>' + esc(value) + '</dd>').join("") + '</dl>'
    + (release.updateLog?.length ? "<h3>发布快照更新记录</h3>" + changeWorkflow.releaseNotes(release) : "")
    + live, "完成", () => {}, {closeOnly:true});
}
function versionView() {
  const controls = action("下载空白模板", "template")
    + (activeRole === "manager" ? action("导入新版本", "import-version")
      + (state.branches.some(b=>isMainBranch(b.name)&&versionOf(b.bound)) ? action("发布新版本", "publish-version", "", "primary") : "") : "");
  const available=comparisonVersions();
  if (!available.length) {
    return heading("版本管理","",controls)
      + '<section class="panel"><header class="panel-title"><h2>已发布版本</h2></header><p class="empty">暂无发布版本。</p></section>'
      + '<section class="panel version-comparison"><header class="panel-title"><h2>版本差异</h2></header><p class="empty">导入版本后可比较差异。</p></section>';
  }
  const comparison = comparisonData();
  const {base, target, entries} = comparison;
  const versions = available.map(({release:entry,owner,label,key}) => {
    if(owner){
      const live=workbench.effectiveRelease(state,owner);
      const latest=(owner.wordEdits||[]).reduce((at,e)=>e.baseAt===entry.at && e.modifiedAt>at?e.modifiedAt:at,entry.at);
      return '<tr><td><strong>'+esc(label)+'</strong></td><td>'+live.rows.length+' 条</td><td>'+esc(versionTime(entry.at))+'</td><td>'+esc(versionTime(latest))+'</td><td><div class="actions">'+
        action("详细","sheet-detail",key)+action("导出","branch-export",owner.name)+'</div></td></tr>';
    }
    const stats = versionBranchStats(entry);
    const dates = versionLiveDetails(entry,stats);
    const varies = stats.some(({count}) => count !== stats[0].count);
    const count = stats[0]?.count ?? entry.rows.length;
    const labels = varies ? stats.map(({name,count}) => '<small>' + esc(name) + ' · ' + count + ' 条</small>').join("") : "";
    return `<tr><td><strong>${esc(entry.version)}</strong></td>
      <td>${varies ? labels : count + ' 条'}</td>
      <td><time>${esc(versionTime(dates.publishedAt))}</time></td>
      <td><time>${esc(versionTime(dates.modifiedAt))}</time></td>
      <td><div class="actions">${action("详细", "version-detail", entry.version)}${action("导出", "export", entry.version)}
      ${activeRole === "manager" && !state.branches.some(b=>b.bound===entry.version) ? action("删除", "delete-version", entry.version, "danger") : ""}</div></td></tr>`;
  }).join("");
  return heading("版本管理", "", controls)
    + `<div class="version-grid"><section class="panel released-versions"><header class="panel-title"><h2>已发布版本与分支表</h2>
    ${available.length > 5 ? '<span class="help version-count">' + available.length + ' 个版本 · 列表内滚动</span>' : ""}</header>
    ${table(["版本", "生效文言数量", "发布 / 导入时间", "最新修改时间", "操作"], versions, "已发布版本与分支表")}</section>
    <section class="panel version-comparison" id="version-comparison" aria-labelledby="comparison-heading"><header class="panel-title"><h2 id="comparison-heading">版本差异</h2>
      <span class="tag" id="comparison-count">${entries.length} 项</span></header>
    <div class="comparison-filterbar"><div class="comparison-versions">${field("对比基线",`<select id="base">${comparisonOptions(comparison.baseSource)}</select>`)}
    ${comparisonSourceField("diff-base-source",comparison.baseSource)}
    ${field("目标版本",`<select id="target">${comparisonOptions(comparison.targetSource)}</select>`)}
    ${comparisonSourceField("diff-target-source",comparison.targetSource)}</div>
    <div id="comparison-filters">${comparisonFilters(comparison)}</div></div>
    <div id="comparison-results">${comparisonResults(comparison)}</div></section></div>`;
}
function archivePanel(){
  const rows=(state.archivedBranches||[]).toReversed().map(b=>'<tr><td>'+esc(b.name)+'</td><td>'+esc(b.note||"—")+'</td><td>'+esc(versionTime(b.deletedAt))+'</td><td><div class="actions">'+action("恢复","history-restore",b.id)+action("永久删除","history-purge",b.id,"danger")+'</div></td></tr>').join("");
  return '<section class="panel"><header class="panel-title"><h2>历史分支</h2></header>'+table(["分支名称","用途","删除时间","操作"],rows)+'</section>';
}
function archiveAction(id,purge){
  const archived=state.archivedBranches.find(b=>b.id===id);
  const verb=purge?"永久删除":"恢复";
  modal(verb+"分支","<p>"+esc(archived.name)+"</p>"+(purge?"<p>分支词表和编辑记录将无法恢复，名称可重新使用。已生成的工单保留。</p>":""),"确认"+verb,async()=>{
    await write(data=>{
      const b=data.archivedBranches?.find(b=>b.id===id && b.deletedAt===archived.deletedAt);
      if(!b)throw Error("历史记录已变化，请刷新。");
      data.archivedBranches=data.archivedBranches.filter(x=>x!==b);
      if(!purge){
        branchNameAvailable(data,b.name);
        if(!b.sheet && !versionOf(b.bound,data))throw Error("请先导入原版本 "+b.bound);
        const {deletedAt,moduleIds,...branch}=b;
        data.branches.push(branch);
        const names=new Set(workbench.effectiveRelease(data,branch).rows.map(r=>r.module));
        for(const m of data.modules)if(m.branchNames && (moduleIds?moduleIds.includes(m.id):names.has(m.name))&&!m.branchNames.includes(b.name))m.branchNames.push(b.name);
      }
      for(const t of data.changeRequests||[])if(t.branch===b.name && (!t.archivedId||t.archivedId===id)){
        if(purge)t.archivedId=id;else delete t.archivedId;
      }
      return verb+"分支 "+b.name;
    },purge?"branch.purge":"branch.restore");
    notice("已"+verb+"分支 "+archived.name);
  });
}
function branchView() {
  const main = state.branches.find(({name}) => isMainBranch(name));
  const canManage = canManageBranches();
  const branchRow = (branch) => {
    const release = workbench.effectiveRelease(state,branch);
    const fixed = isMainBranch(branch.name);
    return `<tr><td><strong>${esc(fixed ? mainBranchName : branch.name)}</strong><small>${esc(branch.note)}</small></td>
      <td>${release ? status(branch.bound) + '<small>' + esc(time(release.at)) + ' · ' + release.rows.length + ' 条</small>' : "尚未绑定版本"}</td>
      <td><div class="actions">
        ${release ? action("查库", "branch-lookup", branch.name) : ""}
        ${canManage && !fixed ? action("编辑", "edit-branch", branch.name) : ""}
        ${canManage && fixed && state.releases.length ? action("切换版本", "bind", branch.name) : canManage && !fixed ? action("导入分支词表","sheet-import",branch.name) : ""}
        ${canManage && !fixed ? action("删除", "delete-branch", branch.name, "danger") : ""}
        ${release ? action("下载 Excel", "branch-export", branch.name, "primary") : ""}
      </div></td></tr>`;
  };
  return heading("分支管理", "", canManage ? action(ui.showArchived?"收起历史":"历史分支","history-toggle")+((state.initial||state.releases.length) ? action("新建分支", "new-branch", "", "primary") : ""):"")
    + (canManage && ui.showArchived ? archivePanel():"")
    + `<div class="branch-sections"><section class="panel"><header class="panel-title"><h2>Main分支</h2></header>
      ${table(["分支名称", "当前文言版本 / 发布时间", "操作"], main ? branchRow(main) : "")}</section>
      <section class="panel"><header class="panel-title"><h2>其他分支</h2></header>
      ${table(["分支名称", "当前文言版本 / 发布时间", "操作"], state.branches.filter(({name}) => !isMainBranch(name)).map(branchRow).join(""))}</section></div>`;
}
const moduleScopes = {branch:"当前分支",all:"所有分支",unused:"无主模块"};
const branchModuleWord = (row) => row.module?.trim() && !row.sourceModuleMissing && row.module !== missingIdModule;
function moduleBranchRows() {
  const branches = ui.moduleScope === "branch" || !ui.moduleScope
    ? state.branches.filter(({name}) => name === ui.workBranch) : state.branches;
  return branches.map((branch) => ({branch,release:workbench.effectiveRelease(state,branch)}))
    .filter(({release}) => release);
}
var scopeCache;
function pausedFor(name,k,data=state){
 if(!name||!data)return false;
 scopeCache??=new WeakMap();let map=scopeCache.get(data.modules);
 if(!map){
  map=new Map(data.modules.map(m=>[m.name,new Set(m.paused||[])]));
  scopeCache.set(data.modules,map);
 }
 return !!map.get(name)?.has(k);
}
function scopeDialog(title,body,ok,wide=false){
 const box=document.createElement("dialog");
 box.className="scope34"+(wide?" wide34":"");
 box.innerHTML='<header><strong>'+esc(title)+'</strong><button type="button" aria-label="关闭">×</button></header><div class="scopeBody">'+body+'</div><footer><button type="button">取消</button><button type="button" class="primary">'+ok+'</button></footer>';
 document.body.append(box);
 box.querySelector("header button").onclick=box.querySelector("footer button").onclick=()=>box.close();
 box.addEventListener("close",()=>box.remove());
 box.showModal();
 return box;
}
function confirmScope(name,data,changes,langs){
 const general=changes.find(c=>c.all===true),byModule=new Map(changes.map(c=>[c.name,c]));
 const restoring=!changes.some(c=>c.off.length);
 const affected=c=>restoring?c?.on:c?.off;
 const codes=m=>general?affected(general).filter(k=>!pausedFor(m,k,data)):affected(byModule.get(m))||[];
 let rows=0,filled=0;
 const jobs=new Set();
 {
 for(const b of data.branches){
  for(const row of workbench.effectiveRelease(data,b)?.rows||[]){
   const off=codes(row.module);
   if(off.length){rows++;filled+=off.filter(k=>row[k]?.trim()).length}
  }
 }
 for(const t of data.changeRequests||[]){
  if(t.archivedId||t.quick||t.operation==="delete"||!["applied","pending"].includes(t.status))continue;
  for(const k of codes(t.module)){
   if(t.translationClosed?.[k]||(!restoring&&!langs.includes(k)))continue;
   if(t.tickets?.[k]||(t.sendMissing!==false&&(t.status==="pending"||t.sendMissing)&&(t.requested||langs).includes(k)&&!t.values?.[k]?.trim()))jobs.add(changeWorkflow.translationKey(t.id,k,t.originalKey||t.key));
  }
 }
 }
 const detail=changes.map(c=>c.name+"　"+[c.off.length?"停用 "+c.off.map(langName).join("、"):"",c.on.length?"启用 "+c.on.map(langName).join("、"):""].filter(Boolean).join(" / "));
 return new Promise(resolve=>{
 const box=scopeDialog("确认语种维护范围 · "+name,'<div class="impact34">'+detail.map(d=>'<div>'+esc(d)+'</div>').join("")+'</div><p>全部分支涉及 '+rows+' 行文言，保留 '+filled+' 项译文，'+(restoring?"恢复":"暂停")+' '+jobs.size+' 项翻译任务。</p><p class="hint34">停用期间保留历史译文，暂停编辑、送译与完成度统计。已发布版本保持不变。</p><label>操作备注（必填）<textarea rows="3" placeholder="填写调整原因"></textarea></label>',"确认保存");
 const note=box.querySelector("textarea"),ok=box.querySelector(".primary");
 ok.disabled=true;note.oninput=()=>ok.disabled=!note.value.trim();
 ok.onclick=()=>{resolve(" · "+detail.join("；")+" · "+note.value.trim());box.close()};
 box.addEventListener("close",()=>resolve(null));note.focus();
 });
}
function openScope(){
 const modules=sortedModules().filter(m=>m.name!==missingIdModule);
 if(!modules.length)return notice("请先新增模块");
 const langs=maintainedLanguageOrder,rev=activeAccess.revision;
 const sets=modules.map(m=>new Set(m.paused||[]));
 const check=(i,j,label)=>'<input type="checkbox" data-i="'+i+'" data-j="'+j+'" aria-label="'+esc(label)+'">';
 const box=scopeDialog("模块语种管理 · "+project.name,'<div class="rowFlex"><span>勾选代表维护，适用于所有分支。新增语种默认启用。</span><button type="button" id="inherit34">恢复项目默认</button></div><div class="matrix34"><table><thead><tr><th>'+check(-1,-1,"全部模块和语种")+' 模块</th>'+langs.map((k,j)=>'<th><label>'+check(-1,j,"整列 "+langName(k))+esc(langName(k))+'</label></th>').join("")+'</tr></thead><tbody>'+modules.map((m,i)=>'<tr><th><label>'+check(i,-1,"整行 "+m.name)+esc(m.name)+'</label></th>'+langs.map((k,j)=>'<td><label>'+check(i,j,m.name+" "+langName(k))+'</label></td>').join("")+'</tr>').join("")+'</tbody></table></div><div id="count34"></div>',"预览变更",true);
 const nodes=[...box.querySelectorAll("input")],ok=box.querySelector(".primary");
 let changes;
 function paint(){
 const col=langs.map(()=>0),row=sets.map(set=>langs.reduce((n,k,j)=>{if(set.has(k))return n;col[j]++;return n+1},0)),total=row.reduce((a,b)=>a+b,0);
 for(const n of nodes){
 const i=+n.dataset.i,j=+n.dataset.j;
 const count=i<0?(j<0?total:col[j]):j<0?row[i]:Number(!sets[i].has(langs[j]));
 const max=(i<0?sets.length:1)*(j<0?langs.length:1);
 n.checked=count===max;n.indeterminate=count>0&&count<max;
 }
 changes=modules.map((m,i)=>({name:m.name,id:m.id,off:langs.filter(k=>sets[i].has(k)&&!m.paused?.includes(k)),on:langs.filter(k=>!sets[i].has(k)&&m.paused?.includes(k))})).filter(c=>c.off.length||c.on.length);
 box.querySelector("#count34").textContent=modules.length+" 个模块 · "+langs.length+" 个项目语种 · "+changes.length+" 个模块有变更";
 ok.disabled=!changes.length;
 }
 box.onchange=e=>{
 const n=e.target,i=+n.dataset.i,j=+n.dataset.j;
 sets.forEach((set,r)=>{if(i<0||i===r)langs.forEach((k,c)=>{if(j<0||j===c)n.checked?set.delete(k):set.add(k)})});paint();
 };
 box.querySelector("#inherit34").onclick=()=>{sets.forEach(set=>langs.forEach(k=>set.delete(k)));paint()};
 paint();
 ok.onclick=async()=>{
 const audit=await confirmScope(project.name,state,changes,langs);
 if(!audit)return;
 if(rev!==activeAccess.revision){alert("项目数据已更新，请重新打开语种管理。");return}
 ok.disabled=true;
 try{
 await write((d,a)=>{
 if(a.revision!==rev)throw Error("项目已更新，请刷新后重试。");
 for(const m of d.modules){
 const i=modules.findIndex(v=>v.name===m.name&&v.id===m.id);
 if(i>=0)m.paused=[...sets[i]];
 }
 return "模块语种管理"+audit;
 },"module.languages");
 box.close();render();notice("已保存语种维护范围");
 }catch(e){ok.disabled=false;alert(e.message)}
 };
}
function moduleView() {
  const branch = state.branches.find(({name}) => name === ui.workBranch);
  const scope = ui.moduleScope ?? "branch";
  const options = state.branches.map(({name,bound}) =>
    `<option value="${esc(name)}" ${name === branch?.name ? "selected" : ""}>${esc(name + " · " + bound)}</option>`).join("");
  const usage = new Map();
  let missingIds = 0, missingModules = 0;
  for (const {release} of moduleBranchRows()) {
    for (const row of release.rows) {
      if (!row.id?.trim()) missingIds++;
      if (row.sourceModuleMissing || !row.module?.trim()) missingModules++;
      if (branchModuleWord(row)) usage.set(row.module, (usage.get(row.module) ?? 0) + 1);
    }
  }
  const activeBranches = new Set(state.branches.map(({name}) => name));
  const modules = sortedModules().filter((module) => {
    if (module.name === missingIdModule) return false;
    const assigned = module.branchNames?.filter((name) => activeBranches.has(name));
if(generic&&scope!=="unused"&&(usage.has(module.name)||!assigned?.length))return true;
    if (assigned === undefined) return scope === "unused" ? !usage.has(module.name) : usage.has(module.name);
    if (scope === "branch") return assigned.includes(branch?.name);
    return scope === "unused" ? assigned.length === 0 : assigned.length > 0;
  }).filter(m=>matchesColumns("modules",[m.name,...Object.keys(moduleFields).map(k=>m[k]||"—")]))
    .sort((a,b)=>(usage.get(b.name)||0)-(usage.get(a.name)||0));
  const headers = ["模块名", ...Object.values(moduleFields), "操作"];
  return heading("模块明细", "", activeRole === "reader" ? "" : action("语种管理","scope34")+action("新增模块" , "add-module", "", "primary"))
    + `<section class="panel module-panel"><div class="toolbar module-version">
      <label for="module-branch">当前分支 / 文言版本</label>
      <select id="module-branch" ${options && scope === "branch" ? "" : "disabled"}>${options}</select>
      <label for="module-scope">模块范围</label>
      <select id="module-scope">${Object.entries(moduleScopes).map(([key,label]) =>
        '<option value="' + key + '"' + (scope === key ? " selected" : "") + '>' + label + '</option>').join("")}</select>
      ${scope === "unused" ? '<span class="help">未指定所属分支的模块</span>' : ""}
    ${scope === "unused" ? "" : `<div class="module-markers" aria-label="文言完整性">
      <div class="module-marker"><span class="tag warn">缺少 ID</span><strong>${missingIds} 条</strong></div>
      <div class="module-marker"><span class="tag warn">缺少模块</span><strong>${missingModules} 条</strong></div>
    </div>`}</div>${searchableTable("modules",headers, modules.map((module) => `<tr id="module-row-${esc(module.id)}">
      <td title="${esc(module.name)}"><strong>${esc(module.name)}</strong><small>${usage.get(module.name) ?? 0} 条文言
        ${module.branchNames?.length ? " · " + esc(module.branchNames.join("、")) : ""}</small></td>
      ${Object.keys(moduleFields).map((key) => `<td title="${esc(module[key]||"")}"><span class="${key === "repository" ? "repo-path" : ""}">${esc(module[key] || "—")}</span></td>`).join("")}
      <td><div class="actions">${action("详细","module-detail",module.id)}${action("编辑","edit-module",module.id)}${action("删除","remove-module",module.id,"danger")}</div></td>
    </tr>`).join(""))}</section>`;
}
function moduleDetail(id) {
  const module = state.modules.find((entry) => entry.id === id);
  if (!module) return;
  const acrossBranches = ui.moduleScope === "all";
  const words = moduleBranchRows().flatMap(({branch,release}) => release.rows
    .filter((row) => row.module === module.name && branchModuleWord(row)).map((row) => ({branch,release,row})));
  const rows = words.map(({branch,release,row}) => '<tr>' + [
    ...(acrossBranches ? [branch.name] : []), row.id, ...orderedSources.map(k=>row[k]), versionTime(row.modifiedAt || release.at),
  ].map((value) => '<td class="diff-text">' + esc(value || "—") + '</td>').join("") + '</tr>').join("");
  const columns = [...(acrossBranches ? ["分支"] : []),"ID",...orderedTitles,"最后更改时间"];
  modal("模块文言 · " + module.name, '<div class="module-detail-dialog"><p class="help">' + words.length + ' 条</p>'
    + table(columns,rows,"模块文言")
    + '</div>', "完成", () => {}, {closeOnly:true});
}
function editModule(id) {
  const original = state.modules.find((module) => module.id === id);
  if (id && !original) return;
  const assigned = original?.branchNames ?? (original ? state.branches.filter((branch) =>
    workbench.effectiveRelease(state,branch)?.rows.some((row) => row.module === original.name && branchModuleWord(row)))
    .map(({name}) => name) : []);
  const branches = state.branches.map(({name}) =>
    '<label><input type="checkbox" name="branch" value="' + esc(name) + '"' + (assigned.includes(name) ? " checked" : "")
      + '> ' + esc(name) + '</label>').join("");
  const form = field("模块名称", `<input name="name" required maxlength="100" value="${esc(original?.name)}" ${original?.name === missingIdModule ? "readonly" : ""}>`)
    + (branches ? '<fieldset class="module-branch-options"><legend>所属分支</legend><div>' + branches
      + '</div><p class="help">不选择时归入无主模块。</p></fieldset>' : "")
    + `<div class="module-fields">${Object.entries(moduleFields).map(([key,label]) => field(label,
      `<input name="${key}" maxlength="${key === "repository" ? "500" : "100"}" value="${esc(original?.[key])}" ${key === "repository" ? 'placeholder="例如 packages.apps.EV"' : ""}>`)).join("")}</div>`;
  modal(original ? "编辑模块" : "新增模块", form, "保存模块", async (values) => {
    const name = original && values.get("name")===original.name ? original.name : values.get("name").trim();
    if (!name) throw new Error("请输入模块名称。");
    if (name === missingIdModule && original?.name !== missingIdModule) throw new Error("「缺少ID」由导入自动维护。");
    const updated = Object.fromEntries(Object.keys(moduleFields).map((key) => [key, values.get(key).trim()]));
if(configuredIds&&updated.moduleCode&&!/^[A-Za-z0-9_-]+$/.test(updated.moduleCode))throw Error("请使用字母、数字、下划线或短横线填写模块代号");
    const newId = original ? "" : newRecordKey();
    const branchNames = values.getAll("branch");
    const updateBranches = newId || branchNames.length !== assigned.length || branchNames.some((branch) => !assigned.includes(branch));
    if (updateBranches) updated.branchNames = branchNames;
    await write((data) => {
      const current = data.modules.find((module) => module.id === id);
      if (id && JSON.stringify(current) !== JSON.stringify(original)) throw new Error("模块已更新，请重新打开后再编辑。");
      if(!current||current.name!==name)validateAddedModuleNames(data.modules.filter(m=>m!==current).map(m=>m.name),[name]);
      if (updateBranches && branchNames.some((branch) => !data.branches.some(({name}) => name === branch))) {
        throw new Error("所选分支已变化，请重新打开模块窗口。");
      }
      if (current) {
        if (name !== current.name) assertModuleAvailable(data, current.name);
        Object.assign(current, updated, {name});
      } else {
        data.modules.push({ id: newId, name, ...updated });
      }
      return (original ? "编辑模块 " : "新增模块 ") + name;
    });
    if (ui.module === original?.name) ui.module = name;
    if (newId) {
      ui.moduleScope = branchNames.includes(ui.workBranch) ? "branch" : branchNames.length ? "all" : "unused";
      requestAnimationFrame(() => el("module-row-" + newId)?.scrollIntoView({block:"nearest"}));
    }
  });
}
function assertModuleAvailable(data, name) {
  if (generic&&data.branches.some(b=>workbench.effectiveRelease(data,b)?.rows.some(r=>r.module===name))||data.releases.some(({rows}) => rows.some(({module}) => module === name))
    || (data.changeRequests ?? []).some((task) => task.module === name && task.status === "pending")) {
    throw new Error("该名称仍用于已发布文言或未结变更，可更新负责人等信息。");
  }
}
function removeModule(id) {
  const entry = state.modules.find((module) => module.id === id);
  if (!entry || entry.name === missingIdModule) return;
  modal("删除模块", "<p>" + esc(entry.name) + "</p>", "删除模块", async () => {
    await write((data) => {
      const latest = data.modules.find((module) => module.id === id);
      if (!latest || latest.name !== entry.name) throw new Error("模块已更新，请重新打开后再操作。");
      assertModuleAvailable(data, entry.name);
      data.modules = data.modules.filter((module) => module.id !== id);
      return "删除模块 " + entry.name;
    });
  });
}
function guideView() {
  const lessons = [
    ["打开工作区", "数据仅保存在当前浏览器中，请定期通过「项目导出」保存完整 JSON 备份。使用「版本管理」导入 Excel 和发布新版本。"],
    [tabs.work, "选择分支，使用表头筛选词库。可直接修改译文并保存到该分支当前绑定版本。"],
    ["导出与批量导入","在文言预览中勾选行，点击导出。默认选中 " + maintainedLanguageOrder.length + " 个维护语种，可从 " + languageOrder.length + " 个语种中调整。只导出已保存内容。新增和修改可使用相同的 Master_DB 工作表，保留 ID 和模块两列。修改按 ID 匹配，空白和缺少的语种不会覆盖已有内容。"],
    ["语种管理","项目配置中取消选择语种可暂停全项目维护。在模块明细中点击语种管理，可整行、整列或逐项调整。停用仅冻结译文和翻译任务，恢复后可继续。请在操作日志中查看变更原因。"],
    ["工单备注","每次生成工单前填写备注，同次提交的多条记录共用本次备注。在工单记录里点击文言 ID 展开语种和修改前后内容。"],
    ["清空与删除","清空保留 ID 和模块，可撤销，点击保存后生效。删除需填写工单备注，确认后立即移入废弃文言管理。废弃行在预览末尾只读显示，可查找、筛选或复用译文。点击箭头可定位原记录，支持恢复和永久删除。"],
    ["多值筛选与送译","点击表头下拉框，输入多个关键词或粘贴多行，勾选后确认。同列满足任一项即可，不同列同时生效。清除仅清空输入框，取消全部勾选并确认可解除该列筛选。窗口内支持 Ctrl+Z 撤销和 Ctrl+Y 恢复。勾选文言后点击提交翻译可选择维护语种。"],
    ["多语种翻译","待翻译仅列出 " + maintainedLanguageOrder.length + " 个维护语种的缺译项。全选覆盖筛选结果的所有分页。导出勾选项后，使用翻译返回导入或粘贴译文。撤回可恢复最近的删除或导出，退回待翻译可重新送译。"],
    ["提交与合入", "在「新增文言」或「修改文言」提交时核对分支。勾选提交缺失语种翻译后，核对矩阵并确认送译。确认提交后立即合入所选分支。回译表在多语种翻译中导入，核对后勾选已返回项并点击合入译文，系统写入对应分支并生成工单。清空整行译文可用 Ctrl+Shift+Backspace，合入后保留 ID 和分支版本号。"],
    ["管理模块与责任人", "点击「模块明细」后选择「新增模块」，填写模块名称、相关责任人和仓库路径。以后新增文言时，从功能模块下拉框选择这里的模块。已有模块可编辑或删除。"],
    ["发布新版本", "在「版本管理」导入 Excel 或以 Main 分支当前文言发布新版本，版本号不能与列表内已有版本重复。发布后在「分支管理」手动切换。"],
    ["把版本给开发分支", "进入「分支管理」，找到开发同事给你的分支名称。核对当前版本和发布时间后，点同一行的「下载 Excel」。用「查库」按该分支和版本对照车机文言。"],
  ];
  return heading("使用说明", "第一次使用，可以从查找一条文言开始。")
    + `<ol class="guide-steps">${lessons.map(([title,copy]) => `<li class="panel"><h2>${title}</h2><p>${copy}</p></li>`).join("")}</ol>`;
}
function setupLookup(f){
 const input=f.lang,arrow=input.nextElementSibling,menu=document.getElementById("choices");
const options=languageOrder.map(langName);
 function close(){if(menu.matches(":popover-open"))menu.hidePopover()}
 function show(focus=false){
   close();
   const term=input.value.trim().normalize("NFKC");
   toggleChoicePopup(menu,input,()=>{
     menu.replaceChildren();
     for(const v of options.filter(x=>x.normalize("NFKC").includes(term))){
       const b=document.createElement("button");
       b.type="button";b.textContent=v;
       b.onclick=()=>{input.value=v;close();input.focus()};
       menu.append(b)
     }
     if(!menu.childElementCount)menu.innerHTML="<p>没有匹配的语种</p>";
   },focus);
 }
 arrow.onmousedown=e=>e.preventDefault();
 arrow.onclick=()=>menu.matches(":popover-open")?close():show();
 input.onclick=()=>show();
 input.oninput=e=>{if(!e.isComposing)show()};
 input.oncompositionend=()=>show();
 input.onkeydown=e=>{
   if(e.key==="ArrowDown"){e.preventDefault();show(true)}
   if(e.key==="Escape")close()
 };
 menu.onkeydown=e=>{
   if(["ArrowUp","ArrowDown"].includes(e.key)){e.preventDefault();e.stopPropagation();const b=e.target;(e.key==="ArrowDown"?b.nextElementSibling:b.previousElementSibling)?.focus()}
 };
 document.getElementById("clear").onclick=()=>{close();f.query.value="";f.exact.checked=false;input.value="";f.query.focus()};
}
document.addEventListener("keydown",e=>{
 const f=document.querySelector("form.lookup");
 if(f&&!document.querySelector("dialog[open]")&&e.ctrlKey&&!e.altKey&&!e.shiftKey&&e.key.toLowerCase()==="f"){
   e.preventDefault();const m=document.getElementById("choices");if(m.matches(":popover-open"))m.hidePopover();f.query.focus();f.query.select()
 }
});
function offlineHome(){
 const rows=state.branches.map(b=>{
   const r=workbench.effectiveRelease(state,b);
   return r?'<tr><td><strong>'+esc(r.version)+'</strong></td><td>'+esc(b.name)+'</td><td>'+r.rows.length+' 条</td><td>'+esc(versionTime(r.at))+'</td><td>'+action("查看文言 →","branch-lookup",b.name)+'</td></tr>':""
 }).join("");
 return `<section class="box"><div class="home-title"><h1>文言查库</h1><div class="actions"><button type="button" data-go="addWords">新增文言</button><button type="button" data-go="updateWords">修改文言</button></div></div>
 <form class="lookup">

 <label>当前分支<select name="branch" required></select></label>
 <label>查 ID 或文言<input type="search" name="query" placeholder="Ctrl+F进行输入" autocomplete="off"></label>
 <label class="exact"><input name="exact" value="1" type="checkbox">精准匹配</label>
 <div class="home-lang"><label for="home-language">定位语种</label><div class="grid-filter-control"><input type="search" id="home-language" name="lang" placeholder="输入或选择语种" autocomplete="off"><button type="button" aria-expanded="false" aria-label="展开语种" aria-controls="choices">▾</button></div></div>
 <div id="choices" class="grid-options" popover></div>
 <button type="button" id="clear">清空筛选</button><button type="submit">搜索文言</button>
 </form></section>`+'<section class="panel"><header class="panel-title"><h2>快速进入</h2></header>'+
 (rows?table(["版本 / 词表","分支","文言数量","创建时间","操作"],rows):'<p class="empty">暂无可查的分支词表。可在「版本管理」导入文言表。</p>')+'</section>'
}
function bindHome(){
 const f=document.querySelector('form.lookup');
 for(const b of state.branches)f.branch.add(new Option(b.name,b.name));
 f.branch.value=ui.workBranch||state.branches[0]?.name||"";
 setupLookup(f);
 for(const b of document.querySelectorAll('[data-go]'))b.onclick=()=>render(b.dataset.go);
 f.onsubmit=e=>{
   e.preventDefault();
   if(!f.branch.value){notice("暂无可查的分支词表。");return}
   const lang=f.lang.value;
   if(ui.workBranch!==f.branch.value&&!workbench.branchSelected(f.branch.value))return;
   ui.grid??={edits:{}};
   Object.assign(ui.grid,{filters:{},page:1,query:f.query.value,exact:f.exact.checked,checked:[]});
   render('work');
   if(lang&&el("grid-language-query")){
    const input=el("grid-language-query");input.value=lang;input.dispatchEvent(new Event("input",{bubbles:true}))
   }
 };
}
const renderers = {logs:projectLogs,home:offlineHome,translations:()=>changeWorkflow.translationView(),retired:retiredView, work:workbench.view, addWords:()=>changeWorkflow.view("add"), updateWords:()=>changeWorkflow.view("update"),
  modules: moduleView, versions: versionView, branches: branchView, activity:workbench.changeLog, guide: guideView };
function styleDropdowns(container) {
  for (const select of container.querySelectorAll("select")) {
    const shell = document.createElement("span");
    shell.className = "select-shell";
    const value = document.createElement("span");
    value.className = "select-value";
    value.setAttribute("aria-hidden", "true");
    const arrow = document.createElement("span");
    arrow.className = "select-arrow";
    arrow.setAttribute("aria-hidden", "true");
    const sync = () => { value.textContent = select.selectedOptions[0]?.label ?? ""; };
    sync();
    select.addEventListener("input", sync);
    select.addEventListener("change", sync);
    select.replaceWith(shell);
    shell.append(value, arrow, select);
    // A wrapping label would otherwise forward a text-area click to the select.
    shell.addEventListener("click", (event) => {
      if (event.target !== select) event.preventDefault();
    });
  }
}
function render(view = ui.view) {
  ui.view = view;
  document.querySelectorAll("nav button").forEach((button) => {
    if (button.dataset.view === view) button.setAttribute("aria-current","page");
    else button.removeAttribute("aria-current");
  });
  el("breadcrumb").textContent = tabs[view];
  if (!state) return;
  filterCandidates=new Map();
  el("content").innerHTML = renderers[view]();
if(generic&&view==="modules")el("content").insertAdjacentHTML("beforeend",progressPanel());
  if(view==="home")bindHome();else styleDropdowns(el("content"));
  if(view==="translations")changeWorkflow.syncChecks();
  if(el("batch-all"))el("batch-all").indeterminate=!el("batch-all").checked && Boolean(document.querySelector('[data-action="batch-remove-checked"]'));
  if(el("bin-all"))el("bin-all").disabled=!document.querySelector("[data-bin]");
  if (view === "work") workbench.update();
  for(const input of document.querySelectorAll("#grid-query,#grid-language-query,#diff-query")){
    const list=document.createElement("datalist");
    list.id=input.id+"-suggestions";
    input.setAttribute("list",list.id);
    input.after(list);
    input.addEventListener("input",()=>{
      const query=input.value.trim().toLowerCase();
      const choices=new Set();
      function add(value){
        if(value && String(value).toLowerCase().includes(query))choices.add(value);
      }
      if(input.id==="grid-language-query"){
        for(const code of languageOrder){add(workbench.languageLabel(code));add(languages[code])}
      }else if(input.id==="diff-query"){
        for(const {before,after,fields} of comparisonData().entries){
          add(before?.id);add(after?.id);
          for(const code of fields){add(before?.[code]);add(after?.[code])}
          if(choices.size>=60)break;
        }
      }else{
        const branch=state.branches.find(b=>b.name===ui.workBranch);
        for(const row of workbench.effectiveRelease(state,branch)?.rows||[]){
          for(const code of rowFields)add(row[code]);
          if(choices.size>=60)break;
        }
      }
      list.innerHTML=[...choices].slice(0,60).map(value=>'<option value="'+esc(value)+'"></option>').join("");
    });
  }
  if(activeRole==="reader" && view!=="work"){
    for(const node of el("content").querySelectorAll("textarea,input[type=checkbox],input[type=file],button[data-action]")){
      if(node.matches("[data-choices]") || /^(translation-tab|translation-page|translation-reset|diff-|version-detail|sheet-detail|module-detail|branch-lookup|grid-|.*page$)/.test(node.dataset.action||""))continue;
      node.disabled=true;
    }
  }
  const editActions = ["scope34","add-module", "edit-module", "remove-module"];
  for (const button of el("content").querySelectorAll("[data-action]")) {
    if (activeRole === "reader" && editActions.includes(button.dataset.action)) button.disabled = true;
  }
  schedulePageSave();
}
function showDialogResult(result) {
  const dialog = el("dialog");
  el("dialog-title").textContent = result.title;
  const icon = document.createElement("span");
  icon.className = "dialog-result-icon";
  icon.setAttribute("aria-hidden", "true");
  icon.textContent = "✓";
  const message = document.createElement("p");
  message.textContent = result.message;
  const panel = document.createElement("div");
  panel.className = "dialog-result";
  panel.setAttribute("role", "status");
  panel.append(icon, message);
  el("dialog-body").replaceChildren(panel);
  dialog.querySelector(".cancel").hidden = true;
  const done = el("dialog-submit");
  done.textContent = "完成";
  el("dialog-form").onsubmit = (event) => {
    event.preventDefault();
    dialog.close();
  };
  done.focus();
}
function ticketModal(title,body,submit,callback){
  modal(title,body+'<label class="reason">工单备注（必填）<textarea name="reason" required rows="2" placeholder="请填写本次操作的原因或工单说明"></textarea></label>',submit,form=>{
    if(!String(form.get("reason")||"").trim())throw Error("请填写工单备注。");
    return callback(form);
  });
  const reason=el("dialog-body").querySelector("[name=reason]");
  const validate=()=>el("dialog-submit").disabled=!reason.value.trim()||!!el("dialog").getAttribute("aria-busy");
  reason.addEventListener("input",validate);validate();
}
function modal(title, body, submit, callback, {closeOnly = false, cancelLabel = "取消"} = {}) {
  const dialog = el("dialog");
  const form = el("dialog-form");
  const submitButton = el("dialog-submit");
  const controls = [...dialog.querySelectorAll("footer button, .close")];
  const errorBox = el("dialog-error");
  dialog.querySelector(".cancel").hidden = closeOnly;
  dialog.querySelector(".cancel").textContent = cancelLabel;
  el("dialog-title").textContent = title;
  el("dialog-body").innerHTML = body;
  styleDropdowns(el("dialog-body"));
  submitButton.disabled=false;
  submitButton.textContent = submit;
  errorBox.hidden = true;
  errorBox.textContent = "";
  form.onsubmit = async (event) => {
    event.preventDefault();
    if (submitButton.disabled) return;
    if (closeOnly) { dialog.close(); return; }
    const values = new FormData(form);
    for (const button of controls) button.disabled = true;
    submitButton.textContent = "正在处理…";
    dialog.setAttribute("aria-busy", "true");
    errorBox.hidden = true;
    let result;
    try {
      result = await callback(values);
    } catch (error) {
      errorBox.textContent = error.message || "操作失败，请重试。";
      errorBox.hidden = false;
      return;
    } finally {
      for (const button of controls) button.disabled = false;
      submitButton.textContent = submit;
      dialog.removeAttribute("aria-busy");
    }
    if (result?.next) { result.next(); return; }
    if (!result) dialog.close();
    render();
    if (result) showDialogResult(result);
  };
  if (dialog.open) submitButton.focus();
  else dialog.showModal();
}
function placeholders(text) {
  return (text.match(/%(?:\d+\$)?[sdif]|\{[A-Za-z0-9_]+\}/g) ?? []).sort().join(" ");
}
async function copy(text) {
  const previous = document.activeElement;
  const selection = document.getSelection();
  const ranges = Array.from({length:selection.rangeCount}, (_,index) => selection.getRangeAt(index).cloneRange());
  const input = document.createElement("textarea");
  input.className = "clipboard-copy";
  input.readOnly = true;
  input.value = text;
  (document.querySelector("dialog[open]") ?? document.body).append(input);
  let copied = false;
  try {
    input.focus({preventScroll:true});
    input.select();
    copied = document.execCommand("copy");
  } catch {
    // A managed browser can disable clipboard writes.
  } finally {
    input.remove();
    previous?.focus({preventScroll:true});
    selection.removeAllRanges();
    for (const range of ranges) selection.addRange(range);
  }
  if (!copied && navigator.clipboard?.writeText) {
    try { await navigator.clipboard.writeText(text); copied = true; } catch { /* Offer the text for manual copying. */ }
  }
  if (copied) { notice("已复制"); return; }
  modal("手动复制", '<p>请按 Ctrl+C 复制下面已选中的内容。</p><textarea rows="8" readonly aria-label="待复制内容"></textarea>',
    "完成", () => {}, {closeOnly:true});
  const fallback = el("dialog-body").querySelector("textarea");
  fallback.value = text;
  fallback.focus();
  fallback.select();
}
function branchFields(branch) {
  return field("分支名称", '<input name="name" maxlength="60" required value="' + esc(branch?.name) + '">')
    + field("用途", '<input name="note" maxlength="120" value="' + esc(branch?.note) + '">');
}
function branchNameAvailable(data, name, except) {
  const key = name.toLowerCase();
  if (isMainBranch(name)) throw new Error("Main分支名称已保留。");
  if (data.branches.some((branch) => branch !== except && branch.name.toLowerCase() === key)) {
    throw new Error("已存在同名分支。");
  }
  if ((data.archivedBranches ?? []).some((branch) => branch.name.toLowerCase() === key)) {
    throw new Error("请在「历史分支」中恢复该分支，或永久删除后重新使用名称。");
  }
}
function reconcileBranchSelection(before, after) {
  if (ui.workBranch === before) {
    ui.workBranch = after || "";
    if (!after) workbench.open();
  }
}
function currentBranch(data, expected) {
  const branch = data.branches.find(({name}) => name === expected.name);
  if (!branch || JSON.stringify(branch) !== JSON.stringify(expected)) {
    throw new Error("分支信息已更新，请重新打开页面后重试。");
  }
  return branch;
}
function branchDialog(name, mode) {
  requireBranchPermission(activeAccess);
  const branch = state.branches.find((item) => item.name === name);
  if (mode === "edit" && isMainBranch(name)) throw new Error("Main分支名称固定，不能编辑。");
  if (mode !== "create" && !branch) throw new Error("分支不存在，请重新打开页面。");
  const binding = field(mode==="create"?"初始词表来源（复制后独立保存）":"绑定已发布版本", '<select name="bound">' + (state.initial?'<option value="初始化中">Main 分支 · 初始化中</option>':'')+versionOptions(branch?.bound) + '</select>');
  const edit = mode === "edit", create = mode === "create";
  const title = create ? "新建分支" : edit ? "编辑分支" : "切换分支绑定版本";
  const fields = create ? branchFields() + binding : edit ? branchFields(branch) : '<p>' + esc(branch.name) + '</p>' + binding;
  modal(title, fields, edit ? "保存修改" : "保存绑定", async (form) => {
    const nextName = mode === "bind" ? name : form.get("name").trim();
    const note = mode === "bind" ? branch.note : form.get("note").trim();
    const bound = edit ? branch.bound : form.get("bound");
    if (!nextName) throw new Error("请输入分支名称。");
    let changed = false;
    await write((data) => {
      const existing = create ? null : currentBranch(data, branch);
      if (!versionOf(bound, data)) throw new Error("绑定版本已变化，请重新打开页面。");
      if (create || nextName !== name) branchNameAvailable(data, nextName, existing);
      if (create) {
        const key="分支表 · "+nextName; const sheet={version:key,at:new Date().toISOString(),rows:structuredClone((bound===draftVersion?workbench.effectiveRelease(data,data.branches.find(b=>isMainBranch(b.name))):versionOf(bound,data)).rows)}; data.branches.push({id:newRecordKey(), name:nextName, bound:key, sheet, note});
      } else if (edit && (nextName !== name || note !== (existing.note ?? ""))) {
        existing.name = nextName;
        existing.note = note;
        if (nextName !== name) {
          for (const module of data.modules) {
            if (module.branchNames?.includes(name)) module.branchNames = module.branchNames.map((value) => value === name ? nextName : value);
          }
          for (const entry of data.changeRequests ?? []) {
            if (entry.archivedId || entry.branch !== name) continue;
            entry.branch = nextName;
            entry.revision++;
          }
          for (const release of data.releases) {
            if (release.branch === name) release.branch = nextName;
          }
        }
      } else if (!edit && bound !== existing.bound) {
        existing.history = [...new Set([existing.bound, ...(existing.history ?? [])])];
        existing.bound = bound;
      } else return;
      changed = true;
      if (edit && name !== nextName) return "分支改名 " + name + " → " + nextName;
      return (edit ? "编辑分支 " : "分支 ") + nextName + (edit ? "" : " 绑定 " + bound);
    }, "branch." + mode);
    if (!changed) return;
    if (edit && name !== nextName) reconcileBranchSelection(name, nextName);
    if (mode === "bind" && ui.workBranch === name) workbench.open();
    return {title: edit ? "分支已更新" : create ? "分支已创建" : "版本已切换", message: nextName + " · " + bound};
  });
}
function openBranchTasks(data, name) {
  return (data.changeRequests ?? []).filter((entry) => entry.branch === name
    && !["applied", "published", "cancelled"].includes(entry.status));
}
function deleteBranch(name) {
  requireBranchPermission(activeAccess);
  if (isMainBranch(name)) throw new Error("Main分支不能删除。");
  const branch = state.branches.find((entry) => entry.name === name);
  if (!branch) throw new Error("分支不存在，请重新打开页面。");
  const openTasks = openBranchTasks(state, name).length;
  const details = "<p>" + esc(name + " · " + branch.bound) + "</p>";
  if (openTasks) {
    modal("暂时无法删除分支", details + '<p class="help">还有 ' + openTasks
      + ' 张未结变更单。请先完成发布，或退回后撤销，再删除分支。</p>', "完成", () => {});
    return;
  }
  modal("确认删除分支", details + '<p class="help">分支及其词表将移入「历史分支」，可随时恢复。</p>',
    "删除分支", async () => {
      await write((data) => {
        const existing = currentBranch(data, branch);
        if (openBranchTasks(data, name).length) throw new Error("该分支已有新的待处理变更，请先处理后再删除。");
        (data.archivedBranches??=[]).push({...existing,deletedAt:new Date().toISOString(),
          moduleIds:data.modules.filter(m=>m.branchNames?.includes(name)).map(m=>m.id)});
        for(const task of data.changeRequests||[])if(task.branch===name&&!task.archivedId)task.archivedId=existing.id;
        data.branches = data.branches.filter((entry) => entry !== existing);
        for (const module of data.modules) {
          if (module.branchNames?.includes(name)) module.branchNames = module.branchNames.filter((value) => value !== name);
        }
        return "删除分支 " + name + " · " + existing.bound;
      }, "branch.delete");
      reconcileBranchSelection(name);
      return {title:"分支已删除", message:name + " · 可在「历史分支」恢复。"};
    });
}
function assertVersionDeletable(data, version) {
  const bound = data.branches.filter((branch) => branch.bound === version).map(({name}) => name);
  if (bound.length) throw new Error("请先在「分支管理」为以下分支切换版本：" + bound.join("、"));
}
function deleteVersion(version) {
  if (activeRole !== "manager") throw new Error("当前账号没有删除版本的权限。");
  const release = versionOf(version);
  const expectedRevision = activeAccess.revision;
  const summary = '<p>' + esc(version) + ' · ' + release.rows.length + ' 条文言</p>';
  try {
    assertVersionDeletable(state, version);
  } catch (error) {
    modal("暂时无法删除版本", summary + '<p class="help">' + esc(error.message) + '</p>', "完成", () => {}, {closeOnly:true});
    return;
  }
  modal("确认删除版本", summary + '<p class="help">确认后，该发布快照将从版本管理、查库和对比选项中移除。</p>',
    "确认删除", async () => {
      await write((data, latest) => {
        assertVersionDeletable(data, version);
        if (latest.revision !== expectedRevision || !versionOf(version, data)) {
          throw new Error("工作区已更新，请刷新后重新确认删除。");
        }
        branchChanges.reserve(data, release.rows.map(({id}) => id));
        data.releases = data.releases.filter((item) => item.version !== version);
        for (const item of data.releases) if (item.parent === version) item.parent = null;
        for (const branch of data.branches) {
          if (branch.history) branch.history = branch.history.filter((item) => item !== version);
        }
          return "删除版本 " + version + " · " + release.rows.length + " 条";
      }, "version.delete");
      if (ui.base === version) ui.base = state.releases[0]?.version;
      if (ui.target === version) ui.target = state.releases.at(-1)?.version;
      if (ui.workVersion === version) workbench.open();
      ui.diffPage = 1;
      return {title:"版本已删除", message:version};
    });
}
function addImportedRelease(data,version,filename,rows,actor,at) {
  const imported = rows.map(row => ({...row,modifiedAt:at}));
  registerModules(data,imported);
  data.releases.push({version,parent:null,at,publishedAt:at,publishedBy:actor,rows:imported,
    importedFrom:filename,actors:Object.fromEntries(imported.map(({key}) => [key,actor])),
    updateLog:[]});
  if(data.initial){
 const main=data.branches.find(b=>isMainBranch(b.name));
 if(workbench.effectiveRelease(data,main).rows.length)throw Error("Main 已有初始化文言，请先发布首版，或通过新增文言批量导入。");
 main.bound=version;delete data.initial;return true;
 }
  if (data.releases.length !== 1 || data.branches.length) return false;
  data.branches.push({id:newRecordKey(),name:mainBranchName,note:"",bound:version});
  return true;
}
function importVersion() {
  if (activeRole !== "manager") throw new Error("当前账号没有导入发布版本的权限。");
  modal("导入新版本",
    '<p class="help">选择含 Master_DB 工作表的 .xlsx 文件。发布后可在「分支管理」手动切换版本。</p>'
    + field("Excel 文件", '<input name="file" type="file" accept=".xlsx" required>')
    + field("新版本号", '<input name="version" required maxlength="30" placeholder="例如 V1.0.1">'),
  "确认导入", async (form) => {
    const version = "V" + form.get("version").trim().replace(/^v/i,"");
    if (!/^V\d+(?:\.\d+){0,2}$/.test(version)) throw new Error("请填写数字版本号，例如 V1.0.1。");
    const upload = form.get("file");
    if(versionOf(version))throw Error("版本号已存在，请填写新的版本号。");
    const {rows,missingLanguages,skipped} = await readDemoWorkbook(upload);
    if (!rows.length) throw new Error("Excel 没有可导入的文言。");
    let initializedMain = false;
    await write((data,access) => {
      if (versionOf(version,data)) throw new Error("版本号已存在，请填写新的版本号。");
      const at = new Date().toISOString();
      const actor = access.user?.name || access.user?.email || "";
      carryPaused34(rows,workbench.effectiveRelease(data,data.branches.find(b=>isMainBranch(b.name)))?.rows||[]);
      initializedMain = addImportedRelease(data,version,upload.name,rows,actor,at);
      return "导入新版本 " + version + " · " + upload.name;
    },"version.import");
    ui.target = version;
    if (initializedMain) workbench.open();
    return {title:"新版本已导入",message:version + " · " + rows.length + " 条文言 · 跳过 "+skipped+" 项停用译文"
      + (missingLanguages ? " · " + missingLanguages + " 个缺少的语种已留空" : "")
      + (initializedMain ? " · Main 分支已绑定" : " · 可在分支管理手动切换")};
  });
}
function retiredView(){
  const rows=(state.retired||[]).filter(item=>matchesColumns("bin",["",item.row.id,item.row.module,item.branch,item.version,item.row[sourceCodes[0]],item.ticket])).map(item=>'<tr><td><input type="checkbox" data-bin="'+esc(item.key)+'"></td>'+[item.row.id,item.row.module,item.branch,item.version,item.row[sourceCodes[0]],item.ticket].map(v=>'<td>'+esc(v)+'</td>').join("")+'</tr>').join("");
  return heading(tabs.retired,"",action("恢复所选","bin-restore")+action("永久删除所选","bin-delete","","danger"))+searchableTable("bin",["选择","ID","模块","原分支","词表",sourceTitles[0],"废弃工单"],rows);
}
function applyRecycle(data,access,operation,actions,revision,comment=""){
  const retire=operation==="弃用",deleting=operation==="删除",fromGrid=retire||deleting;
  const actionName=deleting?"清空":retire?"删除":operation;
  if(fromGrid && access.role==="reader")throw Error("只读账号不能清空或弃用。");
      if(access.revision!==revision)throw Error("数据已变化，请刷新后重试");
      const ticket=workbench.nextTicket(data),at=new Date().toISOString();data.retired??=[];
      for(const value of actions){
        const item=fromGrid?null:data.retired.find(x=>x.key===value);
        const branch=fromGrid?data.branches.find(b=>b.name===value.name):data.branches.find(b=>b.id===item.branchId);
        const row=fromGrid?value.row:item.row,version=fromGrid?branch.bound:item.version;
        const changes=[];
        if(fromGrid){
          const base=versionOf(branch.bound,data);branch.wordEdits??=[];
          let edit=branch.wordEdits.find(e=>e.key===row.key && e.version===branch.bound && e.baseAt===base.at);
          if(!edit){edit={key:row.key,version:branch.bound,baseAt:base.at,values:{}};branch.wordEdits.push(edit)}
          if(deleting){
            for(const code of languageOrder){
              if(pausedFor(row.module,code,data))continue;
              if(row[code])changes.push({code,before:row[code],after:""});
              edit.values[code]="";
            }
            edit.modifiedAt=at;
            edit.actor=access.user.name;
          }else{
          data.retired.push({key:newRecordKey(),branchId:branch.id,branch:branch.name,version,baseAt:base.at,row:structuredClone(row),ticket});
          edit.removed=true;
          }
        }else{
          if(operation==="恢复"){
            if(!branch)throw Error("原分支已删除，无法恢复到该分支。");
            const base=versionOf(branch.bound,data);
            const edit=(branch.wordEdits||[]).find(e=>e.key===row.key && e.version===branch.bound && e.baseAt===base?.at && e.removed);
            if(edit && branch.bound===item.version && base.at===item.baseAt)edit.removed=false;
            else{
              if(!base)throw Error("原分支暂无词表");
              const active=workbench.effectiveRelease(data,branch).rows;
              if(active.some(r=>r.key===row.key || row.id && r.id===row.id))throw Error("当前词表已有同一记录，请核对："+row.id);
              (branch.wordEdits??=[]).push({key:row.key,version:branch.bound,baseAt:base.at,values:{},added:{...row,key:row.key},modifiedAt:new Date().toISOString()});
            }
          }
          data.retired=data.retired.filter(x=>x.key!==item.key);
        }
        workbench.record(data,access,{version,branch:branch?.name||item.branch,id:row.id,module:row.module,at,operation:actionName,changes,request:{ticket,comment}});
      }
      return ticket+" · "+actionName+" "+actions.length+" 条";
}
function recycle(operation){
  const retire=operation==="弃用", deleting=operation==="删除", fromGrid=retire||deleting;
  const revision=activeAccess.revision;
  const selected=fromGrid?workbench.selectedRows():Array.from(document.querySelectorAll("[data-bin]:checked"),e=>e.dataset.bin);
  if(!selected.length)throw Error("请先勾选记录");
  const ids=new Set(selected.map(r=>r.id).filter(Boolean)),keys=new Set(selected.map(r=>r.key));
  const choices=fromGrid?state.branches.map(branch=>{
    const current=branch.name===ui.workBranch;
    const rows=(workbench.effectiveRelease(state,branch)?.rows||[]).filter(row=>ids.has(row.id)||(current&&keys.has(row.key)));
    return {branch,rows,current};
  }):[];
  const prompt=fromGrid?'<p>'+(deleting?"清空维护中的语种，保留 ID 和模块。<br>确认后仅预览，点击「保存」才生效。<br>刷新会取消预览。<br>同一 ID 的全部匹配行将一起处理。<br>空 ID 仅处理当前分支选中行。":"删除后对应分支的文言会移入废弃文言管理，点击【确认】生效。<br>同一 ID的全部匹配行将一起处理。")+'</p>'+
    choices.map(({branch,rows,current},i)=>'<label class="target-option"><input type="checkbox" name="target" value="'+i+'" '+
      (current?"checked":"")+(rows.length?"":" disabled")+'> '+esc(branch.name)+' · '+esc(branch.bound)+' · 匹配 '+rows.length+' 行</label>').join("")
    :"<p>"+selected.length+" 条"+(operation==="永久删除"?"，删除后不可恢复。":"")+"</p>";
  const actionName=deleting?"清空":retire?"删除":operation;
  (deleting?modal:ticketModal)(actionName+" · 所选记录",prompt,deleting?"确认预览":retire?"确认":"确认"+actionName,async form=>{
    const actions=fromGrid?form.getAll("target").flatMap(i=>choices[i].rows.map(row=>({name:choices[i].branch.name,row}))):selected;
    if(!actions.length)throw Error("请勾选目标分支");
    if(deleting){
      workbench.stagePreview({preview:true,revision,actionName,operation,actions});
      return;
    }
    const note=String(form.get("reason")||"").trim();
    if(retire&&!note)throw Error("请填写工单备注");
    if(retire){
      const affected=new Set(actions.filter(a=>a.name===ui.workBranch).map(a=>a.row.key));
      if([...affected].some(k=>ui.grid.edits[k]||ui.grid.removals?.[k]))throw Error("所选文言有未保存修改，请先保存或撤销该行编辑。");
    }
    await write((data,access)=>applyRecycle(data,access,operation,actions,revision,note),"word.recycle");
    if(retire){
      const removed=new Set(actions.map(a=>JSON.stringify([a.name,a.row.key])));
      ui.grid.checked=[];
      ui.grid.undo=(ui.grid.undo||[]).filter(step=>{
        if(!step.preview)return !removed.has(JSON.stringify([ui.workBranch,step.key]));
        step.actions=step.actions.filter(a=>!removed.has(JSON.stringify([a.name,a.row.key])));
        if(step.revision===revision)step.revision=activeAccess.revision;
        return step.actions.length>0;
      });
      ui.grid.redo=[];
      return;
    }
    return {title:actionName+"完成",message:actions.length+" 条"};
  });
  if(retire){
    const reason=el("dialog-body").querySelector("[name=reason]");
    const check=()=>el("dialog-submit").disabled=!reason.value.trim()||!el("dialog-body").querySelector("[name=target]:checked");
    reason.oninput=check;
    el("dialog-body").querySelectorAll("[name=target]").forEach(n=>n.onchange=check);
    check();
  }
}
const commands = {
  "sheet-detail"(key){
    const {owner,label,release}=comparisonVersions().find(v=>v.key===key);
    const live=workbench.effectiveRelease(state,owner);
    modal("分支表详情","<h3>"+esc(label)+"</h3><p>建表 / 导入时间　"+esc(versionTime(release.at))+"</p><p>快照 "+release.rows.length+" 条　当前生效 "+live.rows.length+" 条</p>"+
      changeWorkflow.releaseNotes({updateLog:changeWorkflow.collectUpdateLog(release,live)}),"完成",()=>{},{closeOnly:true});
  },
  "history-toggle"(){ui.showArchived=!ui.showArchived;render()},
  "history-restore"(id){archiveAction(id,false)},
  "history-purge"(id){archiveAction(id,true)},
  "export-selected":exportSelected,"send-preview":sendPreview,"jump-bin":jumpBin,retire:()=>recycle("弃用"),"bin-restore":()=>recycle("恢复"),"bin-delete":()=>recycle("永久删除"),
  "translation-tab"(name){ui.translationTab=name;ui.translationPage=0;render()},
  "translation-page"(n){ui.translationPage+=Number(n);render()},
  "translation-export":()=>changeWorkflow.exportPending(),"translation-import":()=>changeWorkflow.importReturns(),
  "translation-reset"(){ui.returnStatus="";ui.translationPage=0;changeWorkflow.translationSelect("none");render()},
  "translation-save":()=>changeWorkflow.saveReturned(),
  "translation-delete":()=>changeWorkflow.changeTranslations("delete"),
  "translation-undo":()=>changeWorkflow.changeTranslations("undo"),
  "translation-recall":()=>changeWorkflow.changeTranslations("recall"),
  "add-module"() { editModule(); },
  scope34(){openScope()},
  "edit-module": editModule,
  "module-detail": moduleDetail,
  "remove-module": removeModule,
  template() { downloadWorkbook({version:"文言表模板",rows:[]}); },
  "sheet-import"(name){
    const old=state.branches.find(b=>b.name===name);
    if(!old?.sheet) throw Error("请选择独立分支");
    if(ui.workBranch===name && workbench.hasUnsaved()) throw Error("请先处理当前分支的未保存修改");
    modal("导入分支词表 · "+name,field("Excel 文件",'<input type="file" accept=".xlsx" name="file" required>')+field("处理方式",'<select name="mode"><option value="part">仅更新指定 ID</option><option value="all">整表替换（移除旧表未包含的行）</option></select>')+field("部分更新的 ID，每行一个",'<textarea name="ids"></textarea>')+'<p>部分更新会替换指定 ID 的整行；缺失或重复 ID 将停止导入。整表替换前建议下载当前分支备份。</p>',"确认导入",async form=>{
      const file=form.get("file"),all=form.get("mode")==="all";
      const ids=[...new Set(form.get("ids").split(/\r?\n/).map(s=>s.trim()).filter(Boolean))];
      if(!all&&!ids.length)throw Error("请输入需要更新的 ID");
      if(all&&!confirm("确认完整替换 "+name+" 的词表？"))throw Error("已取消整表替换");
      const {rows,skipped}=await readDemoWorkbook(file);if(!rows.length)throw Error("词表为空");
      await write(data=>{
        const br=currentBranch(data,old);
        if(openBranchTasks(data,name).length)throw Error("请先处理该分支的未完成工单");
        carryPaused34(rows,workbench.effectiveRelease(data,br).rows);
        let next=rows;
        if(!all){next=structuredClone(workbench.effectiveRelease(data,br).rows);
          for(const id of ids){const hit=rows.filter(r=>r.id===id),target=next.filter(r=>r.id===id);
            if(hit.length!==1||target.length!==1)throw Error("无法唯一匹配 ID："+id);
            if(target[0].module!==hit[0].module)throw Error("部分更新不能跨模块移动文言："+id);
            Object.assign(target[0],hit[0],{key:target[0].key,modifiedAt:new Date().toISOString()});}}
        br.sheet={version:br.bound,at:new Date().toISOString(),rows:next,importedFrom:file.name};br.wordEdits=[];registerModules(data,next);
        return "导入分支词表 "+name+" · "+(all?"整表替换":ids.length+" 个 ID")+" · "+file.name;
      },"branch.import");workbench.open();return {title:"分支词表已更新",message:name+" · "+file.name+" · 跳过 "+skipped+" 项停用译文"};
    });
  },
  "import-version": importVersion,
  "publish-version": changeWorkflow.publish,
  bind(name) { branchDialog(name, "bind"); },
  "new-branch"() { branchDialog("", "create"); },
  "edit-branch"(name) { branchDialog(name, "edit"); },
  "delete-branch": deleteBranch,
  "version-detail": versionDetail,
  "diff-detail": diffDetail,
  "delete-version": deleteVersion,
  "diff-type"(type) {
    ui.diffType = type;
    ui.diffPage = 1;
    for (const button of document.querySelectorAll('[data-action="diff-type"]')) {
      button.setAttribute("aria-pressed", String(button.dataset.id === type));
    }
    updateComparisonResults();
  },
  "diff-page"(step) {
    ui.diffPage = Math.max(1, ui.diffPage + Number(step));
    updateComparisonResults(step);
  },
  "diff-clear"() {
    delete columnFilters.diff;ui.diffType = ui.diffModule = ui.diffQuery = "";
    ui.diffPage = 1;
    updateComparisonControls();
    el("diff-query").focus();
  },
  export(version) {
    const release = versionOf(version);
    if (release) downloadSheet(createVersionWorkbook(release.rows,workbench.historyRows(release)),version + ".xlsx");
  },
  "activity-save-note": workbench.saveNote,
  "branch-lookup"(name) { if (workbench.branchSelected(name)) render("work"); },
  "branch-export"(name) { const branch = state.branches.find((entry) => entry.name === name); downloadWorkbook(workbench.effectiveRelease(state,branch),name); },
};
document.querySelector("nav").addEventListener("click", (event) => {
  const button = event.target.closest("[data-view]");
  if(button && state){
    const view=button.dataset.view;
    if(["versions","branches"].includes(view)){
      const d=state;
      workspaceBackend.expand(d).then(()=>{if(d===state)render(view)}).catch(e=>notice(e.message));
    }else render(view);
  }
});
el("content").addEventListener("click", (event) => {
  const button = event.target.closest("[data-action]");
  if (button) {
    if (button.hasAttribute("popovertarget")) event.preventDefault();
    try { if (!changeWorkflow.click(button) && !workbench.command(button.dataset.action,button.dataset.id)) commands[button.dataset.action](button.dataset.id); }
    catch (error) { notice(error.message); }
  }
});
el("content").addEventListener("paste",event=>{
  if(!event.target.matches("[data-return]"))return changeWorkflow.paste(event);
  const values=event.clipboardData.getData("text/plain").replace(/\r/g,"").replace(/\n$/,"").split("\n");
  if(values.length<2)return;
  event.preventDefault();
  const nodes=[...document.querySelectorAll("[data-return]")],start=nodes.indexOf(event.target);
  if(start+values.length>nodes.length)return notice("粘贴行数超过本页可用行数");
  values.forEach((value,i)=>{nodes[start+i].value=value;changeWorkflow.draftReturn(nodes[start+i])});
});
document.addEventListener("keydown",event=>{
  if(event.isComposing)return;
  const input=event.target.closest(".column-search,[data-grid-filter]");
  const popup=input?.matches(".column-search")?optionPanel:el("grid-options");
  if(input && popup?.matches(":popover-open")){
    if(event.key==="Escape"){
      event.preventDefault();
      popup.hidePopover();
    }else if(event.key==="ArrowDown"){
      event.preventDefault();
      popup.querySelector("button")?.focus({preventScroll:true});
    }
  }
  if(event.target.closest(".grid-options") && ["ArrowDown","ArrowUp"].includes(event.key)){
    event.preventDefault();
    const next=event.key==="ArrowDown"?event.target.nextElementSibling:event.target.previousElementSibling;
    next?.focus();
  }
});
function filterColumn(node,show=true){
  if(optionPanel.matches(":popover-open"))optionPanel.hidePopover();
  const {scope,column}=node.dataset;
  (columnFilters[scope]??={})[column]=node.value;
  if(scope==="queue"||scope==="returns")changeWorkflow.translationSelect("none");
  const cursor=node.selectionStart, left=node.closest(".table-scroll")?.scrollLeft||0;
  ui.translationPage=0;
  changeWorkflow.resetRecordPage();
  render();
  const next=document.querySelector('[data-scope="'+scope+'"][data-column="'+column+'"]');
  next.focus({preventScroll:true});
  next.setSelectionRange(cursor,cursor);
  next.closest(".table-scroll").scrollLeft=left;
  if(show && next.value)columnOptions(next);
}
el("content").addEventListener("compositionend",event=>{
  if(event.target.matches(".column-search"))filterColumn(event.target);
});
el("content").addEventListener("input", (event) => {
  if(event.target.matches(".column-search")){
    if(!event.isComposing && event.target.isConnected)filterColumn(event.target);
    return;
  }
  if(event.target.matches("[data-return]"))changeWorkflow.draftReturn(event.target);
  schedulePageSave();
  changeWorkflow.input(event);
  if (ui.view === "work") workbench.input(event.target,event);
  if (ui.view === "activity") workbench.inputNote(event.target);
  if (event.target.id === "diff-query" && !event.isComposing) {
    ui.diffQuery = event.target.value;
    ui.diffPage = 1;
    updateComparisonResults();
  }
});
el("content").addEventListener("keydown", (event) => {
  if (event.target.id === "diff-page" && event.key === "Enter") event.target.blur();
});
el("content").addEventListener("change", async (event) => {
  const node=event.target;
  if(node.id==="bin-all"){
    const selectAll = !document.querySelector("[data-bin]:checked");
    for(const box of document.querySelectorAll("[data-bin]"))box.checked=selectAll;
    node.checked=selectAll;
    return;
  }
  if(node.hasAttribute("data-bin")){
    const all=el("bin-all"),total=document.querySelectorAll("[data-bin]").length;
    const count=document.querySelectorAll("[data-bin]:checked").length;
    all.checked=count===total;
    all.indeterminate=count>0 && count<total;
    return;
  }
  if(node.hasAttribute("data-branch-filter")){
    const scope=node.dataset.branchFilter;
    if(scope==="preview"){
      ui.grid.filters.linkedBranches=node.value;
      ui.grid.page=1;
      ui.grid.checked=[];
      workbench.update(true);
      schedulePageSave();
    }else{
      (columnFilters[scope]??={})[node.dataset.column]=node.value;
      if(["queue","returns"].includes(scope))changeWorkflow.translationSelect("none");
      ui.translationPage=0;
      changeWorkflow.resetRecordPage();
      render();
    }
    return;
  }
  if(changeWorkflow.translationChange(event.target))return;
  if (changeWorkflow.change(event.target) || workbench.changeSelection(event.target)) return;
  const { id, value } = event.target;
  if (id === "module-branch" || id === "work-branch") {
    workbench.branchSelected(value);
    render();
  } else if (id === "module-scope") {
    ui.moduleScope = value;
    render();
  } else if (id === "base" || id === "target") {
    ui[id] = value;
    ui.diffPage = 1;
    ui[id === "base" ? "diffBaseSource" : "diffTargetSource"] = "";
    render();
  } else if (id === "diff-base-source" || id === "diff-target-source") {
    ui[id === "diff-base-source" ? "diffBaseSource" : "diffTargetSource"] = value;
    ui.diffPage = 1;
    updateComparisonControls();
  } else if (id === "diff-module") {
    ui.diffModule = value;
    ui.diffPage = 1;
    updateComparisonResults();
  } else if (id === "diff-page") {
    ui.diffPage = Math.max(1, Math.trunc(Number(value)) || 1);
    updateComparisonResults();
    el("diff-page")?.focus({preventScroll:true});
  }
});
el("dialog").addEventListener("cancel", (event) => {
  if (el("dialog").getAttribute("aria-busy") === "true") event.preventDefault();
});
el("dialog").querySelectorAll(".close,.cancel").forEach((button) => button.onclick = () => el("dialog").close());
const draftStorageKey = () => scope+"view:"+project.id+":" + (activeAccess?.user?.id ?? "local-v5");
let pageSaveTimer;
function schedulePageSave() {
  clearTimeout(pageSaveTimer);
  pageSaveTimer = setTimeout(savePageState,250);
}
function savePageState() {
  if (!state) return;
  try {
    sessionStorage.setItem(draftStorageKey(), JSON.stringify({
      ui:{...ui,grid:workbench.withoutPreviews(ui.grid)}, changes:changeWorkflow.snapshot(),columns:columnFilters, scroll:window.scrollY
    }));
  } catch {
    try{sessionStorage.setItem(draftStorageKey(),JSON.stringify({ui:{view:ui.view,workBranch:ui.workBranch}}))}catch{}
  }
}
window.addEventListener("pagehide", savePageState);
window.addEventListener("beforeunload", (event) => {
  if(navigating||!project)return;if (workbench.hasUnsaved(false) || workbench.hasUnsavedNotes() || changeWorkflow.hasUnsaved() || queuedWrites) {
    event.preventDefault();
    event.returnValue = true;
  }
  savePageState();
});
document.addEventListener("keydown", workbench.shortcut);
document.addEventListener("keydown", changeWorkflow.shortcut);
function useWorkspace(shared) {
  state = shared.document;
  activeRole = shared.role;
  activeUser = shared.user;
  activeAccess = shared;
}
function spinRefresh(control){
 if(!control||matchMedia("(prefers-reduced-motion: reduce)").matches)return;
 const svg=control.querySelector("svg");
 svg.getAnimations().forEach(a=>a.cancel());
 svg.animate([{transform:"rotate(0deg)"},{transform:"rotate(360deg)"}],{duration:550,easing:"ease-in-out"});
}
async function refreshWorkspace(auto=false) {
  const button = el("refresh-workspace");
  if (!state || queuedWrites || button.disabled || el("dialog").open) return;
  if(auto!==true)spinRefresh(button);
  const discarded=auto!==true && workbench.discardPreviews();
  if(discarded){render();savePageState()}
  const initial = activeAccess;
  button.disabled = true;
  try {
    const latest = await workspaceBackend.load();
    if(auto===true && (workbench.hasUnsaved()||workbench.hasUnsavedNotes()||changeWorkflow.hasUnsaved()))return;
    if (queuedWrites || activeAccess !== initial || el("dialog").open) return;
    if (latest.user?.id !== initial.user?.id) throw new Error("登录账号已变化，请重新打开页面。");
    if (latest.revision !== initial.revision || latest.role !== initial.role) {
      const scroll = window.scrollY;
      useWorkspace(latest);
      workbench.open();
      changeWorkflow.refreshDrafts();
      render();
      window.scrollTo(0,scroll);
    }
    notice(discarded?"未保存的清空预览已取消。":"已检查最新数据，当前草稿已保留。");
  } catch (error) {
    notice(error.message || "刷新失败，当前草稿已保留。");
  } finally { button.disabled = false; }
}
el("refresh-workspace").onclick = refreshWorkspace;
document.addEventListener("visibilitychange", () => {
  if (document.hidden) savePageState();
});
async function openWorkspace() {
  const shared = await workspaceBackend.load();
  useWorkspace(shared);
  const entry=sessionStorage.getItem(projectEntryKey);
  const openAddition=entry==="add:"+project.id;
  const enteredProject=openAddition||entry===project.id;
  sessionStorage.removeItem(projectEntryKey);
  let restored;
  try {
    if(performance.getEntriesByType("navigation")[0]?.type==="reload")
      restored = JSON.parse(sessionStorage.getItem(draftStorageKey()));
    if (["changes","summary"].includes(restored?.ui?.view)) {
      restored.ui.view = {update:"updateWords",delete:"updateWords"}[restored.changes?.inputs?.find((row) => row.operation)?.operation] ?? "addWords";
    }
    if (restored?.ui?.view === "deleteWords") restored.ui.view = "updateWords";
    if (restored?.ui && Object.hasOwn(renderers,restored.ui.view)) {
      Object.assign(ui,restored.ui);Object.assign(columnFilters,restored.columns||{});
      if(activeRole!=="reader")changeWorkflow.restore(restored.changes);
    }
  } catch { /* Ignore an unavailable or invalid saved view. */ }
  if(enteredProject || !restored?.ui || !Object.hasOwn(renderers,ui.view))ui.view=openAddition?"addWords":"home";
  workbench.open();
  el("session-actions").hidden = false;
  el("session-label").textContent = "V3.5 · 开源版";
  render();
  if(enteredProject)window.scrollTo(0,0);
  else if(restored?.scroll)requestAnimationFrame(()=>window.scrollTo(0,restored.scroll));
}
function projectLogs(){
 return heading("操作日志","")+table(["时间","操作人","操作内容"],(state.log||[]).map(e=>"<tr><td>"+esc(time(e.at))+"</td><td>"+esc(e.actor)+"</td><td>"+esc(e.action)+"</td></tr>").join(""),"操作日志");
}
function progressPanel(){
 const rows=workbench.effectiveRelease(state,state.branches.find(b=>isMainBranch(b.name)))?.rows||[];
 const second=maintainedLanguageOrder.filter(k=>!mainCodes.includes(k));
 const data=sortedModules().filter(m=>m.name!==missingIdModule).map(m=>{
 const list=rows.filter(r=>r.module===m.name);
 const pct=keys=>{const c=keys.filter(k=>!pausedFor(m.name,k));return !c.length?null:list.length?list.reduce((n,r)=>n+c.filter(k=>r[k]?.trim()).length,0)/(list.length*c.length):0;};
 const bar=n=>n===null?"—":'<progress max="1" value="'+n+'"></progress> '+Math.floor(n*100)+'%';
 return "<tr><td>"+esc(m.name)+"</td><td>"+esc(m.product||"—")+"</td><td>"+list.length+"</td><td>"+bar(pct(mainCodes))+"</td><td>"+bar(pct(second))+"</td><td>"+(!list.length?"未录入":(pct(mainCodes)??1)<1?"录入中":(pct(second)??1)<1?"待翻译":"已完成")+"</td></tr>";
 });
 return '<section class="panel progressPane"><header class="panel-title"><h2>Main 分支 · '+(state.initial?"初始化进度":"语种完成度")+'</h2><div class="actions">'+action("下载空白模板","template")+(state.initial?action("发布首版","publish-version","","primary"):"")+'</div></header>'+table(["模块","产品经理","文言数量","主语种","次语种","状态"],data.join(""),"模块进度")+'</section>';
}
const hub=el("content");
function checkedWorkspace(w){
 const d=w?.document;
 if(!Number.isSafeInteger(w?.revision)||!w.user?.id||![d?.modules,d?.branches,d?.releases].every(Array.isArray)||!d.branches.some(b=>isMainBranch(b.name))||d.releases.some(r=>!Array.isArray(r.rows))||d.branches.some(b=>!Array.isArray((b.sheet||versionOf(b.bound,d))?.rows)))throw Error("工作空间结构不完整，请检查备份文件。");
 return w;
}
const button=(a,t,id="",cls="")=>'<button type="button" class="'+cls+'" data-hub="'+a+'" data-pid="'+esc(id)+'">'+esc(t)+'</button>';
let tab="active",cfg,mods,step,busy=false;
const groups={active:"项目",archived:"已归档",deleted:"回收站"};
const group=k=>catalog.filter(p=>p.status===k);
function platformMenu(active){
 const links=[
 ["cancel","文言项目管理","管理项目、版本与分支",'<path d="M20 31Q20 25 26 25H50L59 34H94Q100 34 100 40V81H20Z" fill="currentColor"/><rect x="29" y="39" width="62" height="38" rx="4" fill="white" transform="rotate(-7 60 58)"/><path d="M20 82L30 49Q31 45 36 45H106Q111 45 109 51L100 82Q99 86 94 86H25Q19 86 20 82Z" fill="url(#grad0)"/><path d="M43 58h28M40 66h17" stroke="white" stroke-width="3"/>'],
 ["library","文言知识库","跨项目检索、复用译文",'<path d="M18 33L60 40L102 33V84L60 90L18 84Z" fill="currentColor"/><path d="M23 26Q43 24 60 34Q77 24 97 26V77Q76 75 60 85Q44 75 23 77Z" fill="url(#grad1)"/><path d="M60 34V84M32 40L50 44M32 50L50 54M32 60L44 63" stroke="white" stroke-width="3"/><circle cx="85" cy="53" r="16" fill="white" stroke="currentColor" stroke-width="5"/><path d="M97 65L110 80" stroke="currentColor" stroke-width="7"/>'],
 ["terms","术语参考&功能模块","查阅多语种术语，维护功能模块",'<g transform="rotate(11 68 54)"><rect x="41" y="18" width="58" height="69" rx="8" fill="currentColor"/></g><rect x="25" y="25" width="61" height="69" rx="8" fill="url(#grad2)"/><path d="M38 45H70M38 56H62M38 67H50" stroke="white" stroke-width="4"/><circle cx="85" cy="74" r="19" fill="white" stroke="currentColor" stroke-width="3"/><path d="M76 74L82 80L94 67" stroke="currentColor" stroke-width="4"/>']];
 return '<div class="hubTop brandBar"><h1><span class="brand-icon">Aa</span>文言管理平台</h1><span>开源版 V3.5</span></div><nav class="platformMenu" aria-label="平台功能">'+links.map(([a,label,desc,art],i)=>'<button type="button" aria-label="'+esc(label)+'" data-hub="'+a+'" '+(active===a?'aria-current="page"':'')+'><strong>'+esc(label)+'</strong><small>'+desc+'</small><svg viewBox="0 0 128 108" aria-hidden="true" stroke-linecap="round" stroke-linejoin="round"><defs><linearGradient id="grad'+i+'" x2=".35" y2="1"><stop stop-color="var(--light)"/><stop offset="1" stop-color="var(--mid)"/></linearGradient></defs><circle cx="64" cy="56" r="51" fill="currentColor" opacity=".07"/>'+art+'</svg></button>').join("")+'</nav>';
}
function pager(prefix){
 const arrow=(key,title,path)=>'<button id="'+prefix+key+'" title="'+title+'" aria-label="'+title+'"><svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-linecap="round" stroke-linejoin="round" stroke-width="1.5"><path d="'+path+'"/></svg></button>';
 return '<div class="libraryPager">每页显示<select aria-label="每页显示" id="'+prefix+'Size">'+
 [10,20,25,50,100].map(n=>'<option>'+n+'</option>').join("")+'</select><span id="'+prefix+'Total"></span>'+
 arrow("First","第一页","M3 2v12M12 3L7 8l5 5")+arrow("Prev","上一页","M10 3L5 8l5 5")+
 '第<input type="number" value="1" min="1" aria-label="页码" id="'+prefix+'Page">页'+
 arrow("Next","下一页","M6 3l5 5-5 5")+arrow("End","最后一页","M13 2v12M4 3l5 5-5 5")+
 '<button class="primary" id="'+prefix+'Jump">GO</button></div>';
}
function bindPager(prefix,model,draw){
 const get=key=>el(prefix+key);
 get("Size").value=model.size;
 get("Size").onchange=()=>{
   model.size=Number(get("Size").value);
   draw(1);
 };
 get("First").onclick=()=>draw(1);
 get("Prev").onclick=()=>draw(model.page-1);
 get("Next").onclick=()=>draw(model.page+1);
 get("End").onclick=()=>draw(model.pages);
 get("Jump").onclick=()=>draw(get("Page").valueAsNumber);
 get("Page").onkeydown=e=>{if(e.key==="Enter")get("Jump").click()};
}
function pageSlice(prefix,model,page){
 const get=key=>el(prefix+key);
 model.pages=Math.max(1,Math.ceil(model.results.length/model.size));
 model.page=Math.min(model.pages,Math.max(1,Math.trunc(page)||1));
 get("Total").textContent="条 / 共 "+model.results.length+" 条记录　共 "+model.pages+" 页";
 get("Page").value=model.page;
 get("Page").max=model.pages;
 get("First").disabled=get("Prev").disabled=model.page===1;
 get("Next").disabled=get("End").disabled=model.page===model.pages;
 return model.results.slice((model.page-1)*model.size,model.page*model.size);
}
let scrollObserver;
function twinScroll(prefix){
 const body=el(prefix+"Scroll"),rail=document.createElement("input");
 rail.type="range";
 rail.min="0";
 rail.className="libraryRail";
 rail.setAttribute("aria-label","横向滚动条");
 el(prefix+"Top").replaceWith(rail);
 rail.oninput=()=>body.scrollLeft=Number(rail.value);
 body.onscroll=()=>rail.value=body.scrollLeft;
 rail.onwheel=e=>{
   if(!e.shiftKey&&!e.deltaX)return;
   e.preventDefault();
   body.scrollLeft+=e.deltaX||e.deltaY;
 };
 const resize=()=>{
   if(!body.isConnected)return;
   rail.max=body.scrollWidth-body.clientWidth;
   rail.hidden=Number(rail.max)<=0;
   if(rail.hidden)return;
   rail.value=body.scrollLeft;
   rail.style.setProperty("--handle",Math.max(32,body.clientWidth**2/body.scrollWidth)+"px");
   const tall=body.parentElement.getBoundingClientRect().top+window.scrollY+body.parentElement.offsetHeight>window.innerHeight;
   if(tall&&body.previousElementSibling!==rail)body.before(rail);
   if(!tall&&body.nextElementSibling!==rail)body.after(rail);
 };
 scrollObserver?.disconnect();
 const observer=new ResizeObserver(resize);
 observer.observe(body);
 observer.observe(body.querySelector("table"));
 observer.observe(body.parentElement);
 window.addEventListener("resize",resize);
 scrollObserver={disconnect(){observer.disconnect();window.removeEventListener("resize",resize)}};
 resize();
}
let termFields,termLabels;
function glossaryLanguages(){
 const initial=[...new Set(["zh","en","ko",...fullOrder])];
 const config=glossary.languages;
 return config||initial.map(key=>({key,label:key==="zh"?"中文":langName(key),role:["zh","en"].includes(key)?1:key==="ko"?2:0}));
}
function languagePicker(rows,projectMode=false,source=""){
 const host=el("languagePicker");
 let expanded=false;
 const draw=()=>{
 const primary=rows.filter(l=>l.role===1);
 const chip=(l,i,role)=>'<button type="button" class="choice32" data-role="'+role+'" data-index="'+i+'" aria-pressed="'+(l.role===role)+'" '+((role===2&&l.role===1)||(!projectMode&&l.key==="zh")?'disabled':'')+'>'+esc(l.label)+(role===2&&l.role===1?' · 主':'')+'</button>';
 host.innerHTML='<div class="rowFlex"><h3>主语种 · '+primary.length+'</h3>'+(projectMode?'<label class="src32">默认翻译源语种<select name="source" required><option value="" disabled '+(source?'':'selected')+'>请选择翻译源</option>'+rows.filter(l=>l.role).map(l=>'<option value="'+esc(l.key)+'" '+(l.key===source?'selected':'')+'>'+esc(l.label)+'</option>').join("")+'</select></label>':'')+'</div><div class="chips32">'+rows.map((l,i)=>l.role===1?chip(l,i,1):"").join("")+'<button type="button" data-more="1" aria-expanded="'+expanded+'">'+(expanded?"收起":"＋ 选择主语种")+'</button></div>'+
 (expanded?'<div class="choices32 more32">'+rows.map((l,i)=>chip(l,i,1)).join("")+'</div>':'')+
 '<h3>次语种 · '+rows.filter(l=>l.role===2).length+'</h3><div class="choices32">'+rows.map((l,i)=>chip(l,i,2)).join("")+'</div>';
 if(projectMode){
 const stopped=[...new Set([...(cfg.paused||[]),...(catalog.find(p=>p.id===cfg.id)?.langs||[])])].filter(k=>!rows.some(r=>r.key===k&&r.role));
 host.insertAdjacentHTML("afterbegin",'<p class="hint34">取消选择即可停止维护，历史译文保留。再次选择可恢复维护。</p>');
 if(stopped.length)host.insertAdjacentHTML("beforeend",'<h3>已停用 · '+stopped.length+'</h3><div class="chips32">'+stopped.map(k=>'<button type="button" class="choice32" data-role="2" data-index="'+rows.findIndex(r=>r.key===k)+'">'+esc(langName(k))+'　恢复</button>').join("")+'</div>');
 }
 if(projectMode)host.querySelector("select").onchange=e=>source=e.target.value;
 };
 host.onclick=e=>{
 const b=e.target.closest("button");
 if(!b)return;
 if(b.dataset.more)expanded=!expanded;
 else{
 const l=rows[+b.dataset.index],role=+b.dataset.role;
 l.role=l.role===role?0:role;
  if(!rows.some(l=>l.key===source&&l.role))source="";
 }
 draw();
 };
 host.rowsData=rows;
 draw();
}
function configureTerms(){
 const languages=glossaryLanguages().map(l=>({...l}));
 const body='<p>中文用于文言推荐，停用其他语种会保留已有译文。</p><div id="languagePicker" class="termLanguages"></div><p>新增自定义语种，多个名称用逗号分隔，默认设为次语种。</p>'+input("custom","语种名称","","text",'maxlength="300"');
 modal("语种配置",body,"保存",form=>{
   const next=languages.map(l=>({...l}));
   for(const name of form.get("custom").split(/[,，、]/).map(t=>t.trim()).filter(Boolean)){
     const existing=next.find(l=>[l.label,l.key,langName(l.key)].some(v=>termKey(v)===termKey(name)));
     if(existing){existing.role=existing.role||2;continue}
     next.push({key:"custom_"+crypto.randomUUID(),label:name,role:2});
   }
   saveGlossary(glossary.items,next);
 });
 languagePicker(languages);
}
const termKey=text=>String(text||"").normalize("NFKC").trim().toLowerCase();
const glossaryKey=scope+"company-terms-v3";
function readGlossary(includeHidden=false){
 const data=localStorage.getItem(glossaryKey);
 const result=data?JSON.parse(data):{revision:0,items:[]};
 if(result.languages&&!includeHidden){
   const hidden=result.languages.filter(l=>!l.role);
   for(const row of result.items)for(const l of hidden)delete row[l.key];
 }
 return result;
}
let glossary;
function saveGlossary(items,languages=glossary.languages){
 if(readGlossary().revision!==glossary.revision)throw Error("术语已在其他窗口更新，请刷新术语参考后重试。");
 localStorage.setItem(glossaryKey,JSON.stringify({revision:glossary.revision+1,items,languages}));
 openTerms();
}
function editTerm(previous){
 const form=termLabels.slice(0,-1).map((label,i)=>input(termFields[i],label,previous?.[termFields[i]]||"","text",i===0?"required":"")).join("");
 modal(previous?"编辑参考术语":"新增参考术语",'<div class="termForm">'+form+'</div>',"保存",values=>{
   const term={...previous,...Object.fromEntries(termFields.slice(0,-1).map(k=>[k,values.get(k).trim()]))};
   if(!term.zh)throw Error("请填写中文术语。");
   if(glossary.items.some(item=>item!==previous&&termKey(item.zh)===termKey(term.zh)))throw Error("该中文术语已存在，请编辑已有记录。");
   term.source="人工维护";
   saveGlossary([term,...glossary.items.filter(item=>item!==previous)]);
 });
}
const moduleStorage=scope+"standard-modules-32";
function moduleLibrary(){
 return JSON.parse(localStorage.getItem(moduleStorage)||"[]");
}
function standardTabs(mod){
 return '<div class="switchTabs standards32">'+button("terms","术语参考","",mod?"":"chosen")+button("standards","功能模块","",mod?"chosen":"")+'</div>';
}
function openStandards(){
 scrollObserver?.disconnect();
 const list=moduleLibrary();
 hub.innerHTML=platformMenu("terms")+standardTabs(true)+'<section class="panel box32"><div class="rowFlex"><p>项目配置仅推荐下列功能模块。编辑或删除推荐项不会更改已有项目。</p><button id="newStandard" class="solid">＋ 新增模块</button></div><div class="std32">'+list.map(([name,code],i)=>'<article><strong>'+esc(name)+'</strong><small>'+esc(code)+'</small><div class="actions"><button data-editmod="'+i+'">编辑</button><button class="danger" data-delmod="'+i+'">删除</button></div></article>').join("")+'</div></section>';
 function save(next){
 if(JSON.stringify(moduleLibrary())!==JSON.stringify(list))throw Error("模块库已更新，请重新打开后再试。");
 localStorage.setItem(moduleStorage,JSON.stringify(next));openStandards();
 }
 function edit(i){
 modal(list[i]?"编辑模块":"新增模块",'<div class="moduleEdit32">'+input("name","模块名称",list[i]?.[0],"text",'required placeholder="例如：负一屏"')+input("code","模块代号",list[i]?.[1],"text",'required placeholder="例如：MinusOne"')+'<small>代号可使用英文字母、数字、短横线和下划线。</small></div>' ,"保存",form=>{
 const name=form.get("name").trim(),code=form.get("code").trim();
 if(name)validateAddedModuleNames([], [name]);
 if(!name||! /^[A-Za-z0-9_-]+$/.test(code))throw Error("请填写有效名称，代号仅使用字母、数字、短横线或下划线。");
 if(list.some(([n,c],j)=>i!==j&&(termKey(n)===termKey(name)||termKey(c)===termKey(code))))throw Error("模块名称或代号已存在。");
 const next=list.slice();next[i]=[name,code];save(next);
 });
 }
 el("newStandard").onclick=()=>edit(list.length);
 hub.querySelector(".std32").onclick=e=>{
 const {editmod,delmod}=e.target.dataset;
 if(editmod!=null)edit(+editmod);
 if(delmod!=null&&confirm("从功能模块移除「"+list[delmod][0]+"」？已有项目将保留此模块。"))try{save(list.filter((_,i)=>i!==+delmod))}catch(err){notice(err.message)}
 };
 window.scrollTo(0,0);
}
function openTerms(){
 scrollObserver?.disconnect();
 knowledge=null;
 filterCandidates.delete("library");
 glossary={...readGlossary(true),page:1,size:10};
 const active=glossaryLanguages().filter(l=>l.role).sort((a,b)=>a.role-b.role);
 termFields=[...active.map(l=>l.key),"category","note","source"];
 termLabels=[...active.map(l=>l.label),"分类","使用说明","来源"];
 hub.innerHTML=platformMenu("terms")+standardTabs(false)+'<section class="panel kb"><div class="kbTools"><label class="kbQuery">查找术语<input type="search" id="termQuery" placeholder="各语种译文、分类或来源 ID"></label>'+
   '<label class="kbExact"><input type="checkbox" id="termExact">精准匹配</label><button id="termConfig">语种配置</button><button id="termNew" class="primary">新增术语</button><button type="button" data-hub="terms" class="refreshIcon" title="刷新数据" aria-label="刷新数据"><svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M21 4v6h-6M3 20v-6h6M21 10a9.2 9.2 0 0 0-16.9-3M3 14a9.2 9.2 0 0 0 16.9 3"/></svg></button></div>'+
   '<div class="kbTools">'+pager("term")+'</div><div class="libraryTop" id="termTop"><div></div></div>'+
   '<div class="table-scroll" id="termScroll"><table><thead><tr>'+termLabels.concat("操作").map(s=>"<th>"+esc(s)+"</th>").join("")+
   '</tr></thead><tbody id="termBody"></tbody></table></div></section>';
 el("termConfig").onclick=configureTerms;
 el("termNew").onclick=()=>editTerm();
 const search=()=>{
   const match=multiQuery(el("termQuery").value,el("termExact").checked,[...termFields,"id"],termKey);
   glossary.results=glossary.items.filter(term=>match({...term,id:term.source.split(" · ").at(-1)}));
   termPage(1);
 };
 el("termQuery").oninput=el("termExact").onchange=search;
 bindPager("term",glossary,termPage);
 el("termBody").onclick=e=>{
   const b=e.target.closest("button");
   if(!b)return;
   const term=glossary.items[Number(b.closest("tr").dataset.term)];
   if(b.dataset.field)return copy(term[b.dataset.field]);
   if(b.dataset.edit)return editTerm(term);
   if(confirm("从术语参考中删除「"+term.zh+"」？")){
     try{saveGlossary(glossary.items.filter(v=>v!==term))}catch(error){notice(error.message)}
   }
 };
 search();
 twinScroll("term");
 window.scrollTo(0,0);
}
function termPage(page){
 const rows=pageSlice("term",glossary,page);
 el("termBody").innerHTML=rows.map(t=>'<tr data-term="'+glossary.items.indexOf(t)+'">'+
  termFields.map((key,i)=>'<td>'+(i<termFields.length-3&&t[key]?'<button class="termCopy" title="点击复制" data-field="'+key+'">'+esc(t[key])+'</button>':esc(t[key]||"—"))+'</td>').join("")+
  '<td><div class="actions"><button data-edit="1">编辑</button><button class="danger">删除</button></div></td></tr>').join("")||'<tr><td colspan="'+(termFields.length+1)+'" class="empty">暂无匹配的术语</td></tr>';
 el("termScroll").scrollTop=0;
}
let memoryCache;
async function translationMemory(){
 const projects=(await readStore("projects")).filter(p=>["active","archived"].includes(p.status));
 const key=JSON.stringify(projects.map(p=>[p.id,p.revision,p.status]));
 if(memoryCache?.key===key)return memoryCache.rows;
 const rows=[];
 for(const info of projects){
   const workspace=await readStore("workspaces",info.id);
   if(workspace?.revision!==info.revision)throw Error("项目刚刚更新，请重新输入。");
   for(const branch of workspace.document.branches){
     const release=workbench.effectiveRelease(workspace.document,branch);
     for(const row of release?.rows||[]){
       if(row.zh?.trim())rows.push({row,text:termKey(row.zh),source:[info.name,branch.name,release.version,row.module,row.id].filter(Boolean).join(" · ")});
     }
   }
 }
 memoryCache={key,rows};
 return rows;
}
function similarity(q,text){
 if(q===text)return 1;
 if(!text||Math.min(q.length,text.length)<2)return 0;
 if(text.includes(q)||q.includes(text))return .5+.48*Math.min(q.length,text.length)/Math.max(q.length,text.length);
 if(Math.min(q.length,text.length)*3<Math.max(q.length,text.length))return 0;
 const pairs=new Set();
 for(let i=1;i<q.length;i++)pairs.add(q.slice(i-1,i+1));
 let hits=0;
 for(let i=1;i<text.length;i++)if(pairs.delete(text.slice(i-1,i+1)))hits++;
 return 2*hits/(q.length+text.length-2);
}
let recommendationTimer,requestNumber=0,lastChineseCell,recEnabled=true;
document.addEventListener("change",event=>{
 if(event.target.id!=="recEnabled")return;
 recEnabled=event.target.checked;
 el("batchExact").disabled=!recEnabled;
 clearTimeout(recommendationTimer);
 requestNumber++;
 const host=el("recommendations");
 if(!host)return;
 host.hidden=true;
 host.replaceChildren();
 host.onclick=null;
 if(recEnabled)recommendFor(lastChineseCell?.isConnected?lastChineseCell:document.querySelector('textarea[data-batch-key="zh"]'));
});
function recommendFor(node){
 const host=el("recommendations");
 if(!host||!node)return;
 lastChineseCell=node;
 if(!recEnabled)return;
 clearTimeout(recommendationTimer);
 const query=termKey(node.value),request=++requestNumber;
 host.hidden=!query;
 if(!query)return;
 host.textContent="正在检索参考术语和历史译文…";
 recommendationTimer=setTimeout(async()=>{
   try{
     const terms=readGlossary().items.map(row=>({row,text:termKey(row.zh),standard:true,source:["参考术语",row.category,row.source].filter(Boolean).join(" · ")}));
     const memory=await translationMemory();
     if(request!==requestNumber||!node.isConnected||!host.isConnected)return;
     const candidates=[];
     const rowIndex=node.dataset.batchRow;
     const cells=[...node.closest("tr").querySelectorAll("textarea[data-batch-key]")].filter(c=>c!==node&&languageOrder.includes(c.dataset.batchKey));
     const moduleName=node.closest("tr").querySelector('[data-batch-key="module"]').value;
     for(const entry of [...terms,...memory]){
       const score=similarity(query,entry.text);
       if(score<.4)continue;
       const exact=query===entry.text;
       const available=cells.filter(c=>!c.disabled&&entry.row[c.dataset.batchKey]?.trim()&&!c.value.trim()&&placeholders(node.value)===placeholders(entry.row[c.dataset.batchKey]));
       candidates.push({...entry,score,exact,available});
     }
     candidates.sort((a,b)=>b.score-a.score||Number(!!b.standard)-Number(!!a.standard)||Number(b.row.module===moduleName)-Number(a.row.module===moduleName)||b.available.length-a.available.length);
     const unique=new Set(),best=[];
     const hasExact=candidates.some(item=>item.exact);
     for(const item of candidates){
       if(hasExact&&!item.exact)continue;
       const key=JSON.stringify([item.text,...cells.map(c=>item.row[c.dataset.batchKey]||"")]);
       if(unique.has(key))continue;
       unique.add(key);best.push(item);
       if(best.length===5)break;
     }
     host.innerHTML='<div class="rowFlex"><strong>智能文言推荐</strong><button type="button" aria-label="关闭推荐">×</button></div>'+
      (best.map((item,i)=>{
        const preview=[...new Set(["en","ko",...languageOrder])].filter(k=>k!=="zh"&&item.row[k]?.trim()).slice(0,2).map(k=>esc(langName(k)+"　"+item.row[k])).join("　");
        return '<div class="suggestion"><span class="tag">'+(item.exact?"完全匹配":"相似")+'</span><div><strong>'+esc(item.row.zh)+'</strong>　'+preview+'<small>'+esc(item.source)+(item.row.note?" · "+esc(item.row.note):"")+'</small></div><button type="button" data-adopt="'+i+'" '+(item.available.length?"":"disabled")+'>复用</button></div>';
      }).join("")||'<p class="help">暂无匹配的术语或译文</p>');
     host.onclick=e=>{
       const b=e.target.closest("button");
       if(!b)return;
       if(!b.hasAttribute("data-adopt")){host.hidden=true;return}
       const item=best[Number(b.dataset.adopt)];
       if(!node.isConnected||termKey(node.value)!==query)return;
       let count=0;
       for(const cell of item.available){
         if(cell.value.trim())continue;
         cell.value=item.row[cell.dataset.batchKey];
         cell.dispatchEvent(new Event("input",{bubbles:true}));
         count++;
       }
       host.hidden=true;
       notice("已填入 "+count+" 项译文，请核对后提交。");
     };
   }catch(error){if(request===requestNumber&&host.isConnected)host.textContent=error.message}
 },180);
}
document.addEventListener("focusin",event=>{
 const node=event.target;
 if(node.matches('textarea[data-batch-key="zh"]'))recommendFor(node);
 else if(node.matches("[data-batch-row]")&&el("recommendations")){
   const current=node.closest("tr").querySelector('[data-batch-key="zh"]');
   if(current)recommendFor(current);
 }
});
let knowledge = null;
function importProject(){
 const instructions = '<p>选择 Aa文言管理平台导出的项目 JSON。导入后将创建独立副本。</p>'+
   '<p class="help">如需导入 Excel 文言表，请进入项目的「版本管理」。</p>'+
   field("项目文件",'<input type="file" name="file" accept=".json,application/json" required>');
 modal("项目导入",instructions,"确认导入",async form=>{
   const file=form.get("file");
   if(!/\.json$/i.test(file.name))throw Error("请选择 .json 项目文件。");
   let obj;
   try{obj=JSON.parse((await file.text()).replace(/^\uFEFF/,""))}
   catch{throw Error("无法读取 JSON，请重新选择完整的项目文件。")}
   if(!obj || typeof obj!=="object")throw Error("项目文件格式无效。");
   const p=obj.project;
   if(!obj.workspace||obj.format!=="WordWorkbench-1"||p?.legacy||typeof p?.code!=="string"||!p.name||
      !Array.isArray(p.langs)||!p.langs.length||p.langs.some(k=>!fullOrder.includes(k))||
      !Array.isArray(p.primary)||!p.primary.length||!p.primary.every(k=>p.langs.includes(k))||
      !p.langs.includes(p.source)||!/^[\w-]+$/.test(p.prefix))throw Error("项目配置无效，请检查所选文件。");
   const w=checkedWorkspace(obj.workspace);
   const id=newRecordKey();
   p.status="active";
   p.origin="项目导入";
   p.name+=" · 副本";
   p.code+="-"+id.slice(0,5);
   await commitProject(id,null,()=>[p,w]);
   tab="active";
   await center();
   notice("已导入 "+p.name);
 });
}
function templateCodes(p){
 return orderedCodes.filter(k=>(p.langs.includes(k))&&!p.paused?.includes(k));
}
async function openKnowledge(){
 window.scrollTo(0,0);hub.innerHTML=platformMenu("library")+'<p class="empty">正在读取项目和已归档项目的分支文言…</p>';
 catalog=await readStore("projects");
 const records=[], enabled=new Set();
 for(const info of catalog.filter(p=>["active","archived"].includes(p.status))){
   const w=await readStore("workspaces",info.id);
   if(!w||w.revision!==info.revision)throw Error("项目数据有更新，请重新进入文言知识库。");
   const codes=[...templateCodes(info),...(info.paused||[])];
   codes.forEach(k=>enabled.add(k));
   for(const branch of w.document.branches){
     const release=workbench.effectiveRelease(w.document,branch);
     if(!release)continue;
     for(const row of release.rows){
       if(!codes.some(k=>row[k]?.trim()))continue;
       records.push({info,branch:branch.name,version:release.version,row});
     }
   }
 }
 const languages=[...new Set(["zh","en","ko",...fullOrder])].filter(k=>enabled.has(k));
 const labels=["项目","分支","版本 / 词表","模块","文言 ID",...languages.map(langName)];
 for(const record of records){
   const {info,branch,version,row}=record;
   const source=info.name+" · "+info.code+(info.status==="archived"?"（已归档）":"");
   record.cells=[source,branch,version,row.module||"",row.id||"",...languages.map(k=>row[k]||"")];
 }
 knowledge={records,languages,labels,page:1,size:10,selected:new Set(),results:[]};
 columnFilters.library={};
 hub.innerHTML=platformMenu("library")+'<section class="panel kb"><div class="kbTools"><label class="kbQuery">查 ID 或文言<input id="kbQuery" type="search" placeholder="Ctrl+F 进行输入"></label>'+
  '<label class="kbExact"><input id="kbExact" type="checkbox"> 精准匹配</label>'+
  '<label>定位语种<select id="kbLang"><option value="">选择语种</option>'+languages.map((k,i)=>'<option value="'+i+'">'+esc(langName(k))+'</option>').join("")+'</select></label>'+
  '<button id="kbReset">清空筛选</button><button type="button" data-hub="library" class="refreshIcon" title="刷新数据" aria-label="刷新数据"><svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M21 4v6h-6M3 20v-6h6M21 10a9.2 9.2 0 0 0-16.9-3M3 14a9.2 9.2 0 0 0 16.9 3"/></svg></button></div><div class="kbTools">'+
  '<label>复用到项目<select id="kbTarget">'+group("active").map(p=>'<option value="'+esc(p.id)+'">'+esc(p.name+" · "+p.code)+'</option>').join("")+'</select></label>'+
  '<button id="kbCopy" class="primary">复制所选译文</button><button id="kbGo">前往新增文言 →</button>'+
  '<span id="kbCount"></span>'+pager("kb")+'</div>'+
  '<div id="kbTip" role="status"></div><div class="libraryTop" id="kbTop"><div></div></div><div class="table-scroll" id="kbScroll"><table><thead><tr id="kbHead"></tr></thead><tbody id="kbBody"></tbody></table></div></section>';
 el("kbQuery").oninput=el("kbExact").onchange=()=>filterKnowledge();
 el("kbReset").onclick=()=>{
   columnFilters.library={};
   el("kbQuery").value=el("kbLang").value="";
   el("kbExact").checked=false;
   el("kbScroll").scrollLeft=0;
   filterKnowledge();
 };
 el("kbLang").onchange=()=>{
   const col=el("kbLang").value;
   const scroller=el("kbScroll");
   scroller.scrollLeft=col===""?0:el("kbHead").children[6+Number(col)].offsetLeft-48;
 };
 bindPager("kb",knowledge,knowledgePage);
 el("kbTarget").onchange=()=>{el("kbTip").textContent="";syncKnowledge()};
 el("kbGo").onclick=()=>enterProject(el("kbTarget").value,"addWords");
 el("kbCopy").onclick=()=>copyKnowledge(knowledge.results.filter(i=>knowledge.selected.has(i)));
 el("kbBody").onchange=e=>{
   const index=Number(e.target.dataset.check);
   if(e.target.checked)knowledge.selected.add(index);else knowledge.selected.delete(index);
   syncKnowledge();
 };
 el("kbBody").onclick=e=>{
   const cell=e.target.closest("[data-value]");
   if(cell)copy(knowledge.records[Number(cell.closest("tr").dataset.index)].cells[Number(cell.dataset.value)]);
   const row=e.target.closest("[data-reuse]");
   if(row)copyKnowledge([Number(row.dataset.reuse)]);
 };
 filterKnowledge();
 twinScroll("kb");
 window.scrollTo(0,0);
}
function filterKnowledge(){
 const kb=knowledge;
 const normalize=v=>String(v??"").normalize("NFKC").toLowerCase();
 const match=multiQuery(el("kbQuery").value,el("kbExact").checked,["id",...kb.languages],normalize);
 kb.selected.clear();
 kb.results=[];
 filterCandidates.set("library",[]);
 kb.records.forEach((r,i)=>{
   if(match(r.row)&&matchesColumns("library",r.cells))kb.results.push(i);
 });
 el("kbHead").innerHTML='<th><input type="checkbox" id="kbAll" aria-label="选择本页"></th>'+
  kb.labels.map((label,i)=>'<th>'+esc(label)+multiControl("library",i,label,columnFilters.library[i])+'</th>').join("");
 el("kbAll").onchange=()=>{
   const clear=kb.visible.some(i=>kb.selected.has(i));
   for(const i of kb.visible)if(clear)kb.selected.delete(i);else kb.selected.add(i);
   knowledgePage(kb.page);
 };
 knowledgePage(1);
}
function knowledgePage(page){
 const kb=knowledge;
 kb.visible=pageSlice("kb",kb,page);
 el("kbBody").innerHTML=kb.visible.map(i=>{
   const r=kb.records[i];
   return '<tr data-index="'+i+'"><td><input type="checkbox" aria-label="选择文言" data-check="'+i+'" '+(kb.selected.has(i)?"checked":"")+'></td>'+
    r.cells.map((v,j)=>{
      if(j===0)return '<td>'+esc(v)+'<br><button data-reuse="'+i+'">复制此行译文</button></td>';
      if(j<4||!v)return '<td>'+esc(v||"—")+'</td>';
      return '<td><button class="kbText" title="点击复制 · '+esc(kb.labels[j])+'" data-value="'+j+'">'+esc(v)+'</button></td>';
    }).join("")+'</tr>';
 }).join("")||'<tr><td colspan="6" class="empty">暂无匹配的文言</td></tr>';
 el("kbScroll").scrollTop=0;
 syncKnowledge();
}
function syncKnowledge(){
 const kb=knowledge;
 const count=kb.visible.filter(i=>kb.selected.has(i)).length;
 el("kbAll").disabled=!kb.visible.length;
 el("kbAll").checked=count>0&&count===kb.visible.length;
 el("kbAll").indeterminate=count>0&&count<kb.visible.length;
 el("kbCopy").disabled=!kb.selected.size||!el("kbTarget").value;
 el("kbGo").disabled=!el("kbTarget").value;
 el("kbCount").textContent="已选 "+kb.selected.size+" 条";
}
async function copyKnowledge(indices){
 const target=catalog.find(p=>p.id===el("kbTarget").value);
 if(!target)return notice("请先创建或恢复目标项目");
 if(indices.length>500)return notice("一次最多复制 500 行，请分批选择。");
 const codes=templateCodes(target);
 const rows=indices.map(i=>codes.map(k=>knowledge.records[i].row[k]||""));
 if(rows.some(row=>row.every(v=>!v.trim())))return notice("所选记录中有文言缺少目标项目的全部语种，请检查后再复制。");
 const quote=v=>/[\t\r\n"]/.test(v)?'"'+v.replaceAll('"','""')+'"':v;
 const text=rows.length===1&&codes.length===1&&!/[\r\n\t]/.test(rows[0][0])?rows[0][0]:rows.map(row=>row.map(quote).join("\t")).join("\n");
 await copy(text);
 el("kbTip").textContent="共 "+rows.length+" 行 · 请在「"+target.name+"」的新增文言页，从「"+langName(codes[0])+"」列粘贴，并选择目标模块。";
}
document.addEventListener("keydown",e=>{
 if(!el("kbQuery")||el("dialog").open||document.querySelector(".multibox:popover-open"))return;
 if((e.ctrlKey||e.metaKey)&&e.key.toLowerCase()==="f"){
   e.preventDefault();
   el("kbQuery").select();
 }
});
const topBar='<div class="hubTop">'+document.querySelector(".brand-icon").outerHTML+'<span>开源版 V3.5</span></div>';
async function center(){
 scrollObserver?.disconnect();
 knowledge=null;
 filterCandidates.delete("library");
 catalog=await readStore("projects");
 cfg=null;
 const tabs=Object.entries(groups).map(([key,label])=>
   button("tab",label+"  "+group(key).length,key,key===tab?"chosen":"")).join("");
 window.scrollTo(0,0);hub.innerHTML=platformMenu("cancel")+'<section class="projectTools"><div class="switchTabs">'+tabs+'</div><div class="actions">'+button("import","项目导入")+button("new","＋ 新建项目","","solid")+'</div></section><div class="cards">'+(group(tab).map(p=>{
 const id=p.id,s=p.stats;
 return '<article class="pCard"><div class="rowFlex"><span class="pCode">'+esc(p.code)+'</span><span class="tag">'+esc(s.version===draftVersion?"初始化中":s.version)+'</span></div><h2>'+esc(p.name)+'</h2><p>'+esc([p.customer,p.owner,p.market,p.sop].filter(Boolean).join(" · ")||"未填写项目信息")+'</p><div class="numbers">'+[["Main 文言",s.count],["模块",s.modules],["维护语种",p.langs.length],["版本",s.versions],["分支",s.branches]].map(([n,v])=>'<div><strong>'+v+'</strong>'+n+'</div>').join("")+'</div><p>'+esc(p.origin||"本机项目")+' · '+esc(time(p.updated))+'</p><div class="actions">'+(tab==="active"?button("open","进入项目 →",id,"solid")+button("edit","配置",id)+button("archive","归档",id):button("restore","恢复",id,"primary"))+button("backup","项目导出",id)+button(tab==="deleted"?"purge":"delete",tab==="deleted"?"永久删除":"删除",id,"danger")+'</div></article>';
 }).join("")||'<p class="empty firstRun">'+(tab==="active"?"暂无项目。点击「新建项目」从空白开始，或导入项目 JSON。<br>数据仅保存在当前浏览器，请定期导出备份。":"此处暂无项目")+'</p>')+'</div>';
}
function input(k,label,v="",type="text",attrs=""){
 return '<label>'+esc(label)+'<input name="'+k+'" type="'+type+'" value="'+esc(v)+'" '+attrs+'></label>';
}
const stages=["基本信息","语种配置","模块配置","文言规则","确认创建"];
const projectModuleFields=["moduleCode",...Object.keys(moduleFields).filter(k=>k!=="moduleCode")];
const projectModuleLabels=["模块代号",...Object.entries(moduleFields).filter(([k])=>k!=="moduleCode").map(([,label])=>label)];
function selectedModuleCode(module,index){
 return module.moduleCode||"M"+String(index+1).padStart(3,"0");
}
let recommendModules;
function wizard(){
 let body="";
 const c=cfg;
 if(step===0)body='<div class="pGrid">'+[["name","项目名称 *"],["code","项目代号 *"],["customer","所属客户"],["owner","项目负责人"],["market","目标市场"],["sop","SOP 时间","date"]].map(([k,n,t])=>input(k,n,c[k],t)).join("")+'</div><label>项目描述<textarea name="description" rows="3">'+esc(c.description)+'</textarea></label>';
 if(step===1)body='<div id="languagePicker"></div>';
 if(step===2){
 const existing=mods.filter(m=>m.existing);
 body=(existing.length?'<details class="existing32"><summary>当前模块 · '+existing.length+'　查看已有模块</summary><input id="moduleSearch" placeholder="搜索已有模块"><div class="chips32">'+existing.map(m=>'<span>'+esc(m.name)+'</span>').join("")+'</div></details>':'')+
 '<h3>功能模块</h3><div class="choices32">'+recommendModules.map(([name,code],i)=>{
 const found=mods.find(m=>m.name===name);
 return '<label class="pick32"><input type="checkbox" name="mod" value="'+i+'" '+(found?"checked ":"")+(found?.existing?"disabled":"")+'><span>'+esc(name)+'<small>'+esc(code)+'</small></span></label>';
 }).join("")+'</div><label>自定义模块<textarea name="custom" rows="4" placeholder="每行一个模块，可批量粘贴">'+esc(mods.filter(m=>!m.existing&&!recommendModules.some(([n])=>n===m.name)).map(m=>m.name).join("\n"))+'</textarea></label>';
 }
 if(step===3)body='<div class="pGrid">'+input("prefix","ID 前缀",c.prefix||c.code)+input("digits","流水号位数",c.digits,"number",'min="1" max="12"')+input("start","起始编号",c.start,"number",'min="0" max="999999999999"')+input("suffix","末尾标识（可留空）",c.suffix)+'</div><p>留空 ID 可按「前缀_模块代号_流水号_末尾标识」推荐。同代号共用序列，Excel 或手填外部 ID 优先保留。</p><div class="modScroll"><table><thead><tr>'+["模块",...projectModuleLabels].map(x=>"<th>"+x+"</th>").join("")+'</tr></thead><tbody>'+mods.map((m,i)=>'<tr><td>'+esc(m.name)+'</td>'+projectModuleFields.map(k=>'<td><input aria-label="'+esc(m.name+" "+k)+'" name="'+k+i+'" value="'+esc(m[k])+'"></td>').join("")+'</tr>').join("")+'</tbody></table></div>';
 if(step===4){
 const secondary=c.langs.filter(k=>!c.primary.includes(k));
 const tags=keys=>keys.map(k=>'<span>'+esc(langName(k))+'</span>').join("")||"—";
 const example=[c.prefix||c.code||"前缀",mods[0]?.moduleCode||"M001",String(c.start??0).padStart(Math.min(12,c.digits),"0"),c.suffix].filter(Boolean).join("_");
 const modules=mods.length?'<details class="reviewModules" '+(mods.length<=6?"open":"")+'><summary>项目模块 <b>'+mods.length+'</b></summary><div>'+mods.map(m=>'<span>'+esc(m.name)+'<small>'+esc(m.moduleCode)+'</small></span>').join("")+'</div></details>':'<div>项目模块　暂未配置</div>';
 body='<div class="review32"><header><strong>'+esc(c.name||"未填写项目名称")+'</strong><span>'+esc(c.code||"未填写代号")+'</span></header>'+
 '<dl>'+[["所属客户",c.customer],["项目负责人",c.owner],["目标市场",c.market],["SOP 时间",c.sop]].map(([label,value])=>'<div><dt>'+label+'</dt><dd>'+esc(value||"—")+'</dd></div>').join("")+'</dl>'+
 (c.description?'<div class="reviewLine"><span>项目描述</span><div class="reviewDesc">'+esc(c.description)+'</div></div>':'')+
 '<section><div class="reviewLine"><span>主语种 · '+c.primary.length+'</span><div class="reviewTags mainTags">'+tags(c.primary)+'</div></div>'+
 '<div class="reviewLine"><span>次语种 · '+secondary.length+'</span><div class="reviewTags">'+tags(secondary)+'</div></div>'+
 '<div class="reviewLine"><span>默认翻译源</span><div>'+esc(langName(c.source)||"—")+'</div></div></section>'+
 modules+'<section><div class="reviewLine"><span>编号示例</span><div><code>'+esc(example)+'</code>'+'</div></div></section>'+
 (c.id?'':'<small>创建空白 Main 分支 · 0 条文言 · 暂未发布版本</small>')+'</div>';
 }
 hub.innerHTML=topBar+'<div class="hubHead"><h1>'+(c.id?"编辑项目配置":"新建项目")+'</h1>'+button("cancel","取消")+'</div><div class="steps">'+stages.map((n,i)=>button("config-step",(i+1)+"　"+(i===4&&c.id?"预览与保存":n),String(i),step===i?"configStep here":"configStep")).join("")+'</div><form id="wizard">'+body+'<footer>'+(step?button("prev","上一步"):"")+button("next",step===4?(c.id?"保存配置":"创建项目"):"下一步","","solid")+'</footer></form>';
 if(step===1)languagePicker(fullOrder.map(key=>({key,label:langName(key),role:c.primary.includes(key)?1:c.langs.includes(key)?2:0})),true,c.source);
 if(el("moduleSearch"))el("moduleSearch").oninput=e=>hub.querySelectorAll(".existing32 span").forEach(sp=>sp.hidden=!termKey(sp.textContent).includes(termKey(e.target.value)));
 el("wizard").onsubmit=e=>e.preventDefault();window.scrollTo(0,0);
}
async function advance(back,destination){
 const f=new FormData(el("wizard")),c=cfg,get=k=>String(f.get(k)??"").trim();
 if(step===0){
 Object.assign(c,Object.fromEntries([...f].map(([k,v])=>[k,v.trim()])));
 }
 if(step===1){
 const rows=el("languagePicker").rowsData;
 c.langs=rows.filter(l=>l.role).map(l=>l.key);
 c.primary=[...new Set([...c.primary,...c.langs])].filter(k=>rows.some(l=>l.key===k&&l.role===1));
 c.source=get("source");
 }
 if(step===2){
 const retained=mods.filter(m=>m.existing);
 const names=[...f.getAll("mod").map(i=>recommendModules[i][0]),...get("custom").split(/\r?\n/).map(s=>s.trim()).filter(Boolean)];
 validateAddedModuleNames(retained.map(m=>m.name),names);
 mods=retained.concat(names.map((name,i)=>mods.find(m=>!m.existing&&m.name===name)||{name,id:newRecordKey(),moduleCode:recommendModules.find(([n])=>n===name)?.[1]||"M"+String(retained.length+i+1).padStart(3,"0"),branchNames:[mainBranchName]}));
 }
 if(step===3){
 Object.assign(c,{prefix:get("prefix"),digits:+get("digits"),start:get("start")===""?null:+get("start"),suffix:get("suffix")});
 mods.forEach((m,i)=>{for(const k of projectModuleFields)m[k]=get(k+i)});
 }
 if(destination!==undefined||step!==4||back){
 step=destination??step+(back?-1:1);
 wizard();
 return;
 }
 function invalid(index,text){step=index;wizard();throw Error(text)}
 if(!c.name||!/^[\w-]+$/.test(c.code))invalid(0,"请填写项目名称，代号使用字母、数字、下划线或短横线。");
 if(catalog.some(p=>p.id!==c.id&&p.code.toLowerCase()===c.code.toLowerCase()))invalid(0,"项目代号已存在");
 if(!c.primary.length)invalid(1,"请至少保留一个主语种。");if(!c.langs.includes(c.source))invalid(1,"请重新指定启用中的默认翻译源语种。");
 c.prefix=c.prefix||c.code;
 if(!Number.isInteger(c.digits)||c.digits<1||c.digits>12||!Number.isInteger(c.start)||c.start<0||c.start>999999999999||!/^[\w-]+$/.test(c.prefix)||!/^[\w-]*$/.test(c.suffix)||mods.some(m=>!/^[\w-]+$/.test(m.moduleCode)))invalid(3,"请检查编号设置、前缀和模块代号。");
 const id=c.id||newRecordKey();
 let audit="";
 if(c.id){
 const prior=catalog.find(p=>p.id===c.id),off=prior.langs.filter(k=>!c.langs.includes(k)),on=c.langs.filter(k=>!prior.langs.includes(k));
 c.paused=[...new Set([...(prior.paused||[]),...off])].filter(k=>!c.langs.includes(k));
 if(off.length||on.length){
 const w=await readStore("workspaces",c.id);
 if(w.revision!==c.revision)throw Error("项目已更新，请刷新后再配置。");
 audit=await confirmScope(c.name,w.document,[{name:"全部模块",off,on,all:true}],prior.langs);
 if(!audit)return;
 }
 }
 await commitProject(id,c.revision??null,(old,w)=>{
 if(!w){
 w=basicWorkspace([]);w.document.initial={version:draftVersion,at:new Date().toISOString(),rows:[],actors:{},updateLog:[]};
 w.document.branches=[{id:newRecordKey(),name:mainBranchName,note:"",bound:draftVersion}];
 }
 const retained=mods.filter(m=>m.existing).map(({existing,...m})=>m);
 let position=0;
 w.document.modules=[...w.document.modules.map(m=>m.name===missingIdModule?m:retained[position++]),...mods.filter(m=>!m.existing).map(({existing,...m})=>m)];
 logEvent(w,old?"修改项目配置"+audit:"创建项目");
 return [{...c,configKey:newRecordKey()},w];
 });
 cfg=null;tab="active";await center();
}
async function handleHub(b){
 const a=b.dataset.hub,id=b.dataset.pid,p=catalog.find(x=>x.id===id);
 if(a==="tab"){tab=id;return center()}
 if(a==="open")return enterProject(id);
 if(a==="cancel")return center();
 if(a==="import")return importProject();
 if(a==="standards")return openStandards();
 if(a==="terms")return openTerms();
 if(a==="library"){
   try{await openKnowledge()}catch(error){await center();throw error}
   return;
 }
 if(a==="new"||a==="edit"){
 const d=p?(await readStore("workspaces",id)).document:null;
 cfg=p?structuredClone(p):{primary:["zh","en"],langs:["zh","en"],source:"zh",digits:8,start:1,suffix:"00",status:"active"};
 cfg.hasData=!!(d?.releases.length||d?.branches.some(b=>b.sheet||b.wordEdits?.length)||d?.retired?.length||d?.changeRequests?.length);
 mods=(d?.modules||[]).filter(m=>m.name!==missingIdModule)
  .map((m,i)=>({...m,existing:true,moduleCode:selectedModuleCode(m,i)}));
 recommendModules=moduleLibrary();
 step=0;return wizard();
 }
 if(a==="config-step")return advance(false,Number(id));
 if(a==="next"||a==="prev")return advance(a==="prev");
 if(a==="backup"){
 const w=await readStore("workspaces",id);
 if(p.revision!==w.revision)throw Error("项目已更新，请刷新后导出。");
 downloadSheet(new Blob([JSON.stringify({format:"WordWorkbench-1",project:p,workspace:w})],{type:"application/json"}),p.code+"_"+a+"_"+Date.now()+".json");return;
 }
 if(!p||!["archive","restore","delete","purge"].includes(a))return;
 if(!confirm(b.textContent+"「"+p.name+"」？"+(a==="purge"?"该操作不可撤销。":"")))return;
 if(a==="purge"&&prompt("请再次输入项目代号 "+p.code+" 确认永久删除")!==p.code)return;
 await commitProject(id,p.revision,(info,w)=>{
 if(a==="purge")return null;
 info.status={archive:"archived",restore:"active",delete:"deleted"}[a];
 logEvent(w,b.textContent+"项目");return [info,w];
 });
 if(a==="purge")sessionStorage.removeItem(scope+"view:"+id+":local-v5");
 if(a==="restore")tab="active";await center();
}
if(project){
 el("backHub").onclick=()=>enterProject("");
 el("switcher").innerHTML=group("active").map(p=>'<option value="'+esc(p.id)+'" '+(p.id===project.id?"selected":"")+'>'+esc(p.name)+'</option>').join("");
 el("switcher").onchange=e=>{const id=e.target.value;e.target.value=project.id;enterProject(id)};
 await openWorkspace();
}else{
 document.body.classList.add("center");
 await center();
 hub.addEventListener("click",async e=>{
 const b=e.target.closest("[data-hub]");if(!b||busy)return;
 busy=true;try{await handleHub(b);if(b.matches(".refreshIcon"))spinRefresh(hub.querySelector(".refreshIcon"))}catch(err){alert(err.message)}finally{busy=false}
 });
}
})().catch(error=>{console.error(error);document.getElementById("content").textContent="打开失败 · "+error.message;});
