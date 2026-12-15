const $ = (s, root=document) => root.querySelector(s);
const $$ = (s, root=document) => [...root.querySelectorAll(s)];
const DB = { admissions: "bf_school_admissions_v1", interviews: "bf_school_interviews_v1" };
const ADMIN_USER = "admin";
const ADMIN_PASS = "School@123"; // Demo only. Never use client-side credentials for a live school website.
let activeTab = "admissions";

function getRows(key){ try{return JSON.parse(localStorage.getItem(key)||"[]")}catch{return []} }
function saveRows(key, rows){ localStorage.setItem(key, JSON.stringify(rows)); }
function formObject(form){ return Object.fromEntries(new FormData(form).entries()); }
function showToast(message){ const el=$("#toast"); el.textContent=message; el.classList.add("show"); setTimeout(()=>el.classList.remove("show"),2800); }
function submitResponse(form, key, messageEl, label){
  form.addEventListener("submit", e=>{
    e.preventDefault();
    const data=formObject(form);
    data.submittedAt=new Date().toLocaleString("en-IN");
    data.responseId="BF"+Date.now().toString().slice(-9);
    const rows=getRows(key); rows.push(data); saveRows(key,rows);
    form.reset(); messageEl.textContent="Thank you! Your "+label+" has been submitted successfully.";
    showToast(label+" submitted successfully.");
    if($("#dashboardPanel") && !$("#dashboardPanel").hidden) renderDashboard();
  });
}
submitResponse($("#admissionForm"),DB.admissions,$("#admissionMessage"),"admission enquiry");
submitResponse($("#interviewForm"),DB.interviews,$("#interviewMessage"),"interview request");

$("#year").textContent=new Date().getFullYear();
$("#menuToggle").addEventListener("click",()=>$("#mainNav").classList.toggle("open"));
$$('#mainNav a').forEach(a=>a.addEventListener("click",()=>$("#mainNav").classList.remove("open")));
const today=new Date(); $("#preferredDate").min=new Date(today.getTime()-today.getTimezoneOffset()*60000).toISOString().slice(0,10);

const modal=$("#adminModal");
function openModal(){modal.classList.add("show");modal.setAttribute("aria-hidden","false");document.body.style.overflow="hidden";}
function closeModal(){modal.classList.remove("show");modal.setAttribute("aria-hidden","true");document.body.style.overflow="";}
$("#openAdmin").addEventListener("click",openModal);
$("#footerAdmin").addEventListener("click",e=>{e.preventDefault();openModal();});
$$("[data-close]").forEach(b=>b.addEventListener("click",closeModal));
modal.addEventListener("click",e=>{if(e.target===modal)closeModal();});
document.addEventListener("keydown",e=>{if(e.key==="Escape")closeModal();});

$("#loginForm").addEventListener("submit",e=>{
  e.preventDefault(); const data=formObject(e.currentTarget);
  if(data.username===ADMIN_USER && data.password===ADMIN_PASS){
    $("#loginPanel").hidden=true; $("#dashboardPanel").hidden=false; $("#loginMessage").textContent="";
    renderDashboard();
  }else $("#loginMessage").textContent="Incorrect username or password. Please try again.";
});
$("#logoutBtn").addEventListener("click",()=>{
  $("#dashboardPanel").hidden=true; $("#loginPanel").hidden=false; $("#loginForm").reset(); $("#tableSearch").value="";
});
$$(".tab").forEach(btn=>btn.addEventListener("click",()=>{
  activeTab=btn.dataset.tab; $$(".tab").forEach(x=>x.classList.toggle("active",x===btn)); renderDashboard();
}));
$("#tableSearch").addEventListener("input",renderDashboard);
$("#exportBtn").addEventListener("click",exportExcel);
$("#clearBtn").addEventListener("click",()=>{
  const label=activeTab==="admissions"?"admission":"interview";
  if(!confirm(`Delete ALL ${label} responses stored in this browser? This cannot be undone.`))return;
  saveRows(DB[activeTab],[]); renderDashboard(); showToast("Responses cleared.");
});

function renderDashboard(){
  const admissions=getRows(DB.admissions), interviews=getRows(DB.interviews);
  $("#admissionCount").textContent=admissions.length; $("#interviewCount").textContent=interviews.length;
  const rows=getRows(DB[activeTab]); const q=$("#tableSearch").value.trim().toLowerCase();
  const filtered=rows.filter(r=>Object.values(r).join(" ").toLowerCase().includes(q));
  const fields=activeTab==="admissions"
    ? ["responseId","studentName","dob","classApplying","parentName","phone","email","address","previousSchool","submittedAt"]
    : ["responseId","studentName","parentName","phone","classApplying","preferredDate","preferredTime","notes","submittedAt"];
  $("#tableHead").innerHTML="<tr>"+fields.map(f=>`<th>${escapeHtml(pretty(f))}</th>`).join("")+"</tr>";
  $("#tableBody").innerHTML=filtered.length?filtered.map(r=>"<tr>"+fields.map(f=>`<td>${escapeHtml(r[f]||"—")}</td>`).join("")+"</tr>").join("")
    : `<tr><td class="empty-row" colspan="${fields.length}">No responses found.</td></tr>`;
}
function pretty(s){return s.replace(/([A-Z])/g," $1").replace(/^./,c=>c.toUpperCase());}
function escapeHtml(value){return String(value??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));}
function exportExcel(){
  const isAdmission=activeTab==="admissions";
  const rows=getRows(DB[activeTab]);
  if(!rows.length){showToast("There are no responses to export yet.");return;}
  const sheetRows=rows.map(r=>({...r}));
  const name=isAdmission?"Admission_Responses":"Interview_Responses";
  if(window.XLSX){
    const ws=XLSX.utils.json_to_sheet(sheetRows);
    const wb=XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb,ws,name.slice(0,31));
    XLSX.writeFile(wb,`${name}_${new Date().toISOString().slice(0,10)}.xlsx`);
  }else{
    const keys=[...new Set(rows.flatMap(r=>Object.keys(r)))];
    const csv=[keys.join(","),...rows.map(r=>keys.map(k=>`"${String(r[k]??"").replace(/"/g,'""')}"`).join(","))].join("\r\n");
    const blob=new Blob(["\ufeff"+csv],{type:"text/csv;charset=utf-8;"});
    const url=URL.createObjectURL(blob); const a=document.createElement("a");a.href=url;a.download=name+".csv";a.click();URL.revokeObjectURL(url);
  }
  showToast("Excel export started.");
}