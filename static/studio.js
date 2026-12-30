"use strict";
const $ = id => document.getElementById(id);
const metadata = ["project_title","student_name","enrollment","organization","guide","department","year"];
const inputs = Object.fromEntries(metadata.map(key => [key, document.querySelector('[name="'+key+'"]')]));
const drafts = new Map();
let profiles = {}, year = "", type = "", draft = null, section = "cover", contentPages = [], rendered = null;
let pageIndex = 0, revision = 0, previewSeq = 0, previewTimer = 0, previewAbort = null, ready = false, busy = false;
const opts = () => [{id:"cover",title:"Document details"}].concat(profiles[type].sections.filter(item=>item.editable));
function message(text, error=false) {
  $("action-status").textContent=text;
  $("action-status").classList.toggle("error",error);
  $("action-status").hidden=!text;
}
function createDraft() {
  return Object.assign(Object.fromEntries(metadata.map(k=>[k,""])), {department:"Computer Science and Engineering",year,sections:{}});
}
function formData() {
  const data = new FormData();
  data.append("document_type",type);
  metadata.forEach(key=>data.append(key,draft[key]||""));
  data.append("sections_json",JSON.stringify(draft.sections));
  return data;
}
async function request(path, data, signal) {
  const response=await fetch(path,{method:"POST",body:data,signal});
  if(!response.ok){
    let err="Request failed. Please try again.";
    try { const payload=await response.json(); if(typeof payload.error==="string") err=payload.error; }catch{}
    throw new Error(err);
  }
  return response;
}
function switchMobile(view) {
  $("workspace-grid").dataset.mobile=view;
  $("tab-edit").setAttribute("aria-pressed",String(view==="edit"));
  $("tab-preview").setAttribute("aria-pressed",String(view==="preview"));
}
function setSection(id, selectPreview=true) {
  section=id;
  $("section-select").value=id;
  const cover=id==="cover";
  $("metadata").hidden=!cover;
  $("section-editor").hidden=cover;
  if(!cover){
    const s=opts().find(x=>x.id===id);
    $("section-label").textContent=s.title;
    $("guidance").textContent=s.guidance;
    $("section-text").value=draft.sections[id]||"";
    $("text-count").textContent=$("section-text").value.length.toLocaleString()+" / 25,000 characters";
  }
  const i=opts().findIndex(s=>s.id===id);
  $("prev-section").disabled=i===0;
  $("next-section").disabled=i===opts().length-1;
  if(selectPreview&&!rendered){
    const target=contentPages.findIndex(p=>p.id===id||p.field===id);
    if(target>=0){pageIndex=target;drawPreview();}
  }
}
function refreshProgress() {
  const total=opts().length;
  const cover=Boolean(draft.project_title.trim()&&draft.student_name.trim());
  const completed=opts().slice(1).filter(s=>(draft.sections[s.id]||"").trim()).length+Number(cover);
  $("progress").textContent=completed+" / "+total+" filled";
}
function change() {
  revision++;
  const hadRendered=Boolean(rendered);
  rendered=null;
  if(hadRendered)drawPreview();
  $("download-pdf").hidden=true;
  $("render-pdf").textContent=busy?"Rendering…":"Render PDF";
  $("preview-note").textContent="Updating content preview…";
  message("");
  refreshProgress();
  clearTimeout(previewTimer);
  if(previewAbort)previewAbort.abort();
  previewTimer=setTimeout(refreshPreview,230);
}
function showIssues(issues) {
  $("review-summary").textContent=issues.length ? issues.length+" item"+(issues.length===1?"":"s")+" to review":"Document checklist complete";
  const list=$("issues");
  list.replaceChildren();
  for(const item of issues){const li=document.createElement("li");li.textContent=item.message;list.append(li);}
}
function drawPreview() {
  const pages=rendered?rendered.pages:contentPages;
  const area=$("preview-area");
  area.replaceChildren();
  if(!pages.length){const p=document.createElement("p");p.className="muted";p.textContent="Preparing preview…";area.append(p);return;}
  pageIndex=Math.max(0,Math.min(pages.length-1,pageIndex));
  const item=pages[pageIndex];
  $("prev-page").disabled=pageIndex===0;
  $("next-page").disabled=pageIndex===pages.length-1;
  $("page-counter").textContent=(rendered?"PDF page":profiles[type].kind==="presentation"?"Slide":"Content section")+" "+(pageIndex+1)+" of "+pages.length;
  if(rendered){
    const img=document.createElement("img");img.className="preview-image";img.alt="Rendered PDF page "+(pageIndex+1);img.src="data:image/png;base64,"+item.image;area.append(img);
    $("preview-note").textContent=rendered.notice;
  }else{
    const paper=document.createElement("article");
    paper.className=(profiles[type].kind==="report"?"paper":"slide")+(item.kind==="cover"?" cover":"");
    const title=document.createElement("h3");title.textContent=item.title;paper.append(title);
    if(item.lines.length){for(const line of item.lines){const p=document.createElement("p");p.textContent=line;paper.append(p);}}
    else {const p=document.createElement("p");p.textContent=item.body;paper.append(p);}
    area.append(paper);
  }
}
async function refreshPreview() {
  if(!type)return;
  const seq=++previewSeq, active=type, previousId=contentPages[pageIndex]?.id;
  if(previewAbort)previewAbort.abort();
  previewAbort=new AbortController();
  try{
    const response=await request("/api/preview",formData(),previewAbort.signal);
    const result=await response.json();
    if(seq!==previewSeq||active!==type)return;
    contentPages=result.pages;
    showIssues(result.issues);
    if(!rendered){
      const next=contentPages.findIndex(p=>p.id===(previousId||section)||p.field===(previousId||section));
      if(next>=0)pageIndex=next;
      drawPreview();
      $("preview-note").textContent="Content preview · render to review actual PDF pages.";
    }
  }catch(error){
    if(error.name!=="AbortError"&&seq===previewSeq&&active===type){
      $("preview-note").textContent="Content preview unavailable: "+error.message;
    }
  }
}
function openProfile(key) {
  if(!ready){$("load-error").textContent="Profiles are loading. Please try again shortly."; $("load-error").hidden=false;return;}
  const p=profiles[key];
  if(!p)return;
  revision++;previewSeq++;
  clearTimeout(previewTimer);if(previewAbort)previewAbort.abort();
  type=key;
  if(!drafts.has(key))drafts.set(key,createDraft());
  draft=drafts.get(key);
  rendered=null;contentPages=[];pageIndex=0;
  $("dashboard").hidden=true;$("workspace").hidden=false;
  $("profile-title").textContent=p.label;
  $("profile-source").textContent=p.source;
  $("org-field").hidden=!p.organization;
  metadata.forEach(k=>inputs[k].value=draft[k]);
  $("section-select").replaceChildren();
  for(const item of opts()){
    const option=document.createElement("option");option.value=item.id;option.textContent=item.title;$("section-select").append(option);
  }
  $("download-editable").textContent=p.kind==="report"?"Download DOCX":"Download PPTX";
  $("download-pdf").hidden=true;
  $("preview-note").textContent="Content preview · render to review actual PDF pages.";
  setSection("cover",false);switchMobile("edit");refreshProgress();message("");
  drawPreview();refreshPreview();window.scrollTo({top:0});
}
function dashboard() {
  revision++;previewSeq++;
  clearTimeout(previewTimer);if(previewAbort)previewAbort.abort();
  type="";rendered=null;
  $("workspace").hidden=true;$("dashboard").hidden=false;window.scrollTo({top:0});
}
function checkRequired() {
  for(const key of ["project_title","student_name"]){
    if(!draft[key].trim()){
      setSection("cover");switchMobile("edit");
      message("Enter the project title and student/presenter name first.",true);
      inputs[key].focus();return false;
    }
  }
  return true;
}
function download(blob,name){
  const link=document.createElement("a"),url=URL.createObjectURL(blob);
  link.href=url;link.download=name;document.body.append(link);link.click();link.remove();
  setTimeout(()=>URL.revokeObjectURL(url),1000);
}

document.querySelectorAll("[data-profile]").forEach(button=>button.addEventListener("click",()=>openProfile(button.dataset.profile)));
$("home-link").addEventListener("click",e=>{if(type){e.preventDefault();dashboard();}});
$("back").addEventListener("click",dashboard);
$("reset").addEventListener("click",()=>{if(confirm("Clear the current document draft?")){drafts.delete(type);openProfile(type);}});
$("tab-edit").addEventListener("click",()=>switchMobile("edit"));
$("tab-preview").addEventListener("click",()=>switchMobile("preview"));
$("section-select").addEventListener("change",e=>setSection(e.target.value));
$("prev-section").addEventListener("click",()=>setSection(opts()[opts().findIndex(s=>s.id===section)-1].id));
$("next-section").addEventListener("click",()=>setSection(opts()[opts().findIndex(s=>s.id===section)+1].id));
metadata.forEach(key=>inputs[key].addEventListener("input",()=>{draft[key]=inputs[key].value;change();}));
$("section-text").addEventListener("input",()=>{
  draft.sections[section]=$("section-text").value;
  $("text-count").textContent=$("section-text").value.length.toLocaleString()+" / 25,000 characters";
  change();
});
$("prev-page").addEventListener("click",()=>{pageIndex--;drawPreview();});
$("next-page").addEventListener("click",()=>{pageIndex++;drawPreview();});
$("render-pdf").addEventListener("click",async()=>{
  if(busy||!checkRequired())return;
  const rev=revision, active=type;
  busy=true;$("render-pdf").disabled=true;$("render-pdf").textContent="Rendering…";
  $("preview-area").setAttribute("aria-busy","true");
  $("preview-note").textContent="Rendering actual PDF pages. This may take a moment.";
  try{
    const response=await request("/api/render",formData());
    const result=await response.json();
    if(type!==active||revision!==rev)return;
    rendered=result;pageIndex=0;drawPreview();$("download-pdf").hidden=false;
  }catch(error){
    if(type===active&&revision===rev)$("preview-note").textContent="PDF not generated: "+error.message;
  }finally{
    busy=false;$("render-pdf").disabled=false;$("render-pdf").textContent="Render PDF";
    $("preview-area").setAttribute("aria-busy","false");
  }
});
$("download-pdf").addEventListener("click",()=>{
  if(!rendered)return;
  const raw=atob(rendered.pdf), bytes=new Uint8Array(raw.length);
  for(let i=0;i<raw.length;i++)bytes[i]=raw.charCodeAt(i);
  download(new Blob([bytes],{type:"application/pdf"}),"Slow-Steady-"+type+".pdf");
});
$("edit-form").addEventListener("submit",async(e)=>{
  e.preventDefault();
  if(!checkRequired())return;
  const button=$("download-editable"),active=type;
  button.disabled=true;message("Preparing editable file…");
  try{
    const response=await request("/generate",formData());
    const filename=profiles[active].kind==="report"?"Slow-Steady-"+active+"-Report.docx":"Slow-Steady-"+active.replaceAll("_","-")+".pptx";
    download(await response.blob(),filename);
    if(type===active)message("Download ready. Review the file before submitting.");
  }catch(error){if(type===active)message(error.message,true);}
  finally{button.disabled=false;}
});
(async()=>{
  try{
    const response=await fetch("/api/profiles");
    if(!response.ok)throw new Error("Unable to load document profiles.");
    const result=await response.json();profiles=result.profiles;year=result.default_year;ready=true;
    $("load-error").hidden=true;
  }catch(error){$("load-error").textContent="Unable to load profiles. Refresh to try again.";$("load-error").hidden=false;}
})();
