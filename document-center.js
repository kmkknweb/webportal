"use strict";
(()=>{
const $=id=>document.getElementById(id);
const esc=s=>String(s??"").replace(/[&<>"']/g,x=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[x]));
const norm=s=>String(s??"").normalize("NFKC").toLowerCase().replace(/\s+/g," ").trim();
const localLink=id=>"?manual="+encodeURIComponent(id);
const safeUrl=(value)=>{try{const u=new URL(value,location.href);return u.protocol==="https:"||u.origin===location.origin?esc(u.href):"#"}catch{return "#"}};
const available=Array.isArray(window.MANUALS_DATA?.manuals)&&Array.isArray(window.MANUALS_DATA?.categories);
const data=available?window.MANUALS_DATA:{manuals:[],categories:[],pending:[]};
const legacy=JSON.parse($("legacyDocs").textContent);
const groups=[
 {id:"system",title:"คู่มือการใช้งานระบบ"},
 {id:"document",title:"เอกสารและระเบียบศาลเจ้า"},
 {id:"history",title:"ประวัติและข้อมูลศาลเจ้า"},
 {id:"ritual",title:"พิธีกรรมและกิจกรรม"},
 {id:"admin",title:"คู่มือสำหรับผู้ดูแลระบบ"}
];
const titleOf=id=>groups.find(g=>g.id===id)?.title||"ทั้งหมด";
const subcats=[...data.categories,{id:"pdf",title:"คู่มือระบบฉบับ PDF"}];
const catTitle=id=>subcats.find(c=>c.id===id)?.title||"คู่มือระบบ";
const online=data.manuals.map(m=>({...m,group:"system",kind:"guide",sub:m.category}));
const items=[
 ...online,
 ...legacy.filter(x=>x.status==="published").map((x,i)=>({...x,id:"pdf-"+i,group:x.category,sub:x.category==="system"?"pdf":"",kind:"pdf",url:x.file})),
 {id:"history-shrine",group:"history",kind:"page",title:"ประวัติศาลเจ้า",summary:"ข้อมูลและประวัติของศาลเจ้าปึงเถ่ากงม่า ขอนแก่น",url:"about.html"},
 {id:"beliefs",group:"history",kind:"page",title:"ความเชื่อและข้อมูลเกี่ยวกับศาลเจ้า",summary:"ข้อมูลด้านความเชื่อที่เผยแพร่ไว้ใน Web Portal",url:"beliefs.html"},
 {id:"handover",group:"admin",kind:"admin",title:"คู่มือสำหรับผู้ดูแลระบบ (Handover)",summary:"เอกสารส่งมอบงานและคู่มือทางเทคนิคสำหรับดูแลระบบต่าง ๆ ของศาลเจ้า",url:"https://kmkknweb.github.io/handover/"}
];
const byId=new Map(online.map(m=>[m.id,m]));
const validGroup=id=>id==="all"||groups.some(g=>g.id===id);
const params=new URLSearchParams(location.search);
const state={category:validGroup(params.get("category"))?params.get("category"):"all",sub:"",query:"",manual:""};
const searchable=new Map(items.map(m=>[m.id,norm([m.title,m.summary,m.role,titleOf(m.group),m.sub&&catTitle(m.sub),...(m.sections||[]).flatMap(s=>[s.title,...(s.steps||[])]),...(m.problems||[]),m.caution].join(" "))]));
function count(id){return id==="all"?items.length:items.filter(m=>m.group===id).length}
function meta(m){return '<div class="meta"><span>'+esc(m.group==="system"?catTitle(m.sub):titleOf(m.group))+'</span>'+(m.role?'<span class="role">· '+esc(m.role)+'</span>':'')+(m.kind==="pdf"?'<span class="role">· PDF</span>':'')+(m.status==="limited"?'<span class="limited">รอตรวจขั้นตอนภายใน</span>':'')+'</div>'}
function card(m){
 const isGuide=m.kind==="guide", url=isGuide?localLink(m.id):safeUrl(m.url);
 const action=isGuide?"อ่านคู่มือ":m.kind==="pdf"?"เปิด PDF":m.kind==="admin"?"เปิดคู่มือผู้ดูแลระบบ":"เปิดอ่านข้อมูล";
 const attrs=isGuide?' data-manual="'+esc(m.id)+'"':m.kind==="page"?"":' target="_blank" rel="noopener noreferrer"';
 return '<article class="card">'+meta(m)+'<h3><a href="'+url+'"'+attrs+'>'+esc(m.title)+'</a></h3><p>'+esc(m.summary)+'</p><div class="actions"><a class="action" href="'+url+'"'+attrs+'>'+action+'</a>'+(isGuide?'<a class="action secondary" href="'+safeUrl(m.url)+'" target="_blank" rel="noopener noreferrer">เข้าสู่ระบบ ↗</a>':'')+'</div></article>';
}
function renderCategories(){
 $("categories").innerHTML=[{id:"all",title:"ทั้งหมด"},...groups].map(g=>'<button type="button" class="category" data-category="'+g.id+'" aria-pressed="'+(state.category===g.id)+'"><span>'+esc(g.title)+'</span><small>'+count(g.id)+' รายการ</small></button>').join("");
 $("filterRow").hidden=state.category!=="system";
 $("subcategory").innerHTML='<option value="">ทุกหมวดย่อย</option>'+subcats.map(c=>'<option value="'+esc(c.id)+'">'+esc(c.title)+' ('+items.filter(m=>m.group==="system"&&m.sub===c.id).length+')</option>').join("");
 $("subcategory").value=state.sub;
}
function matching(){
 const words=norm(state.query).split(" ").filter(Boolean);
 return items.filter(m=>(state.category==="all"||m.group===state.category)&&(!state.sub||m.sub===state.sub)&&words.every(w=>searchable.get(m.id).includes(w)));
}
function render(){
 const list=matching(), preview=state.category==="all"&&!norm(state.query);
 $("clearSearch").hidden=!state.query;
 $("resultTitle").textContent=state.category==="all"?"ทุกหมวดหมู่":titleOf(state.category);
 $("resultCount").textContent=preview?list.length+" รายการ · เลือกหมวดเพื่อดูทั้งหมด":"พบ "+list.length+" รายการ";
 $("pending").hidden=!(state.category==="system"&&data.pending?.length);
 $("pendingList").innerHTML=(data.pending||[]).map(m=>'<li><strong>'+esc(m.title)+'</strong> — '+esc(m.note)+'</li>').join("");
 if(!list.length){$("results").innerHTML='<div class="empty">ไม่พบรายการที่ตรงกับคำค้น ลองใช้คำสั้น ๆ หรือเลือกหมวดทั้งหมด</div>';return}
 const grid=ms=>'<div class="grid">'+ms.map(card).join("")+'</div>';
 if(state.category==="all"){
  $("results").innerHTML=groups.map(g=>{const ms=list.filter(m=>m.group===g.id);return ms.length?'<section class="group"><div class="group-head"><h3>'+esc(g.title)+' ('+ms.length+')</h3>'+(preview&&ms.length>3?'<button type="button" data-category="'+g.id+'">ดูทั้งหมด →</button>':'')+'</div>'+grid(preview?ms.slice(0,3):ms)+'</section>':''}).join("");
 }else if(state.category==="system"&&!state.sub&&!norm(state.query)){
  $("results").innerHTML=subcats.map(c=>{const ms=list.filter(m=>m.sub===c.id);return ms.length?'<section class="group"><div class="group-head"><h3>'+esc(c.title)+' ('+ms.length+')</h3></div>'+grid(ms)+'</section>':''}).join("");
 }else $("results").innerHTML=grid(list);
}
function catalogUrl(){return "manuals.html"+(state.category!=="all"?"?category="+encodeURIComponent(state.category):"")}
function setCategory(id){if(!validGroup(id))return;state.category=id;state.sub="";history.replaceState(null,"",catalogUrl());renderCategories();render();document.getElementById("categories").scrollIntoView({block:"nearest"});}
function showCatalog(push){
 if(push)history.pushState(null,"",catalogUrl());
 state.manual="";$("reader").hidden=true;$("catalog").hidden=false;$("sourceWarning").hidden=available;
 document.title="คู่มือและเอกสาร | สมาคมปึงเถ่ากงม่าขอนแก่น";
 renderCategories();render();window.scrollTo(0,0);
}
function openManual(id,push){
 const m=byId.get(id);
 if(!m){showCatalog(false);if(id)toast("ไม่พบคู่มือที่ระบุ กรุณาค้นหาจากรายการ");return}
 state.manual=id;if(push)history.pushState(null,"",localLink(id));
 $("catalog").hidden=true;$("reader").hidden=false;$("backCatalog").href=catalogUrl();
 document.title=m.title+" | คู่มือและเอกสาร";
 const sections=m.sections||[];
 $("article").innerHTML=meta(m)+'<h1 tabindex="-1">'+esc(m.title)+'</h1><p class="lede">'+esc(m.summary)+'</p><div class="actions"><a class="action" href="'+safeUrl(m.url)+'" target="_blank" rel="noopener noreferrer">เข้าสู่ระบบ ↗</a>'+(m.existing?'<a class="action secondary" href="'+safeUrl(m.existing)+'" target="_blank" rel="noopener noreferrer">ดูคู่มือเดิม</a>':'')+'</div><p class="date">คู่มือ v'+esc(data.version)+' · '+esc(data.updated)+'</p>'+(m.status==="limited"?'<aside class="callout"><strong>คู่มือเบื้องต้น — รอยืนยันขั้นตอนภายใน</strong><p>แสดงเฉพาะวิธีเข้าถึงระบบและแนวทางที่ยืนยันได้ ไม่ถือเป็นขั้นตอนที่ผ่านการทดสอบจริง</p></aside>':'')+'<nav class="toc" aria-label="หัวข้อคู่มือ">'+sections.map((s,i)=>'<a href="#step-'+i+'">'+esc(s.title)+'</a>').join("")+'</nav>'+sections.map((s,i)=>'<section id="step-'+i+'"><h2>'+esc(s.title)+'</h2><ol>'+s.steps.map(t=>'<li>'+esc(t)+'</li>').join("")+'</ol></section>').join("")+((m.problems||[]).length?'<section><h2>ปัญหาที่พบบ่อยและวิธีแก้ไข</h2><ul>'+m.problems.map(t=>'<li>'+esc(t)+'</li>').join("")+'</ul></section>':'')+(m.caution?'<aside class="callout"><strong>ข้อควรทราบ</strong><p>'+esc(m.caution)+'</p></aside>':'');
 const rel=(m.related||[]).map(id=>byId.get(id)).filter(Boolean);
 $("related").innerHTML=rel.length?'<div class="related"><h2>คู่มือที่เกี่ยวข้อง</h2><div class="grid">'+rel.map(card).join("")+'</div></div>':"";
 window.scrollTo(0,0);$("article").querySelector("h1").focus({preventScroll:true});
}
let toastTimer;
function toast(msg){$("toast").textContent=msg;$("toast").hidden=false;clearTimeout(toastTimer);toastTimer=setTimeout(()=>$("toast").hidden=true,4000)}
document.addEventListener("click",e=>{
 const b=e.target.closest("[data-category]");if(b){setCategory(b.dataset.category);return}
 const a=e.target.closest("[data-manual]");if(a&&!e.metaKey&&!e.ctrlKey&&!e.shiftKey&&!e.altKey&&e.button===0){e.preventDefault();openManual(a.dataset.manual,true)}
});
$("searchInput").addEventListener("input",e=>{state.query=e.target.value;render()});
$("clearSearch").addEventListener("click",()=>{$("searchInput").value="";state.query="";render();$("searchInput").focus()});
$("subcategory").addEventListener("change",e=>{state.sub=e.target.value;render()});
$("backCatalog").addEventListener("click",e=>{e.preventDefault();showCatalog(true)});
$("printManual").addEventListener("click",()=>window.print());
$("copyLink").addEventListener("click",async()=>{const url=new URL(localLink(state.manual),location.href).href;try{await navigator.clipboard.writeText(url);toast("คัดลอกลิงก์คู่มือแล้ว")}catch{window.prompt("คัดลอกลิงก์คู่มือ",url)}});
window.addEventListener("popstate",()=>{const p=new URLSearchParams(location.search);if(p.has("manual"))openManual(p.get("manual"),false);else{const c=p.get("category")||"all";if(validGroup(c)&&c!==state.category){state.category=c;state.sub=""}showCatalog(false)}});
if(params.has("manual"))openManual(params.get("manual"),false);else showCatalog(false);
})();
