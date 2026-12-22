let currentPlan = null;
const $ = (id) => document.getElementById(id);
function toast(msg){const t=$("toast");t.textContent=msg;t.classList.add("show");setTimeout(()=>t.classList.remove("show"),2800)}
function readForm(){
  const cards=[...document.querySelectorAll(".day-card")];
  return {
    instructor:$("instructor").value.trim(),week_label:$("week").value.trim(),
    date_range:$("dates").value.trim(),duration:$("duration").value.trim(),
    lessons:cards.map(c=>({day:c.dataset.day,topic:c.querySelector(".topic").value.trim(),examples:c.querySelector(".examples").value.trim()}))
  };
}
function escapeHtml(s){return String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));}
function list(items){return `<ul>${(items||[]).map(x=>`<li>${escapeHtml(x)}</li>`).join("")}</ul>`}
function renderPlan(plan){
  $("resultPanel").hidden=false;
  $("preview").innerHTML=plan.lessons.map(l=>`
    <article class="preview-day">
      <div class="preview-head"><strong>${escapeHtml(l.day)} — ${escapeHtml(l.topic)}</strong><span>Grade 6 Mathematics</span></div>
      <div class="preview-grid">
        <div class="preview-block"><h4>Learning objectives</h4>${list(l.objectives)}</div>
        <div class="preview-block"><h4>Materials & methods</h4><p><b>Materials:</b> ${(l.materials||[]).map(escapeHtml).join(" • ")}</p><p><b>Methods:</b> ${(l.methods||[]).map(escapeHtml).join(" • ")}</p></div>
        <div class="preview-block"><h4>Instructional sequence</h4><p><b>A. Introduction</b></p>${list(l.introduction)}<p><b>B. Direct instruction</b></p>${list(l.direct_instruction)}<p><b>C. Guided practice</b></p>${list(l.guided_practice)}</div>
        <div class="preview-block"><h4>Assessment & evaluation</h4>${list(l.assessment)}<h4>Closure & homework</h4>${list(l.closure)}</div>
      </div>
    </article>`).join("");
  $("resultPanel").scrollIntoView({behavior:"smooth",block:"start"});
}
$("generate").addEventListener("click",async()=>{
  const data=readForm();
  if(!data.week_label||!data.date_range){toast("Enter the week and date range first.");return}
  if(data.lessons.some(x=>!x.topic)){toast("Please enter a topic for all five days.");return}
  const btn=$("generate");btn.disabled=true;btn.textContent="Creating your five lessons…";
  try{
    const res=await fetch("/api/generate",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify(data)});
    const json=await res.json();if(!res.ok)throw new Error(json.error||"Could not generate the plan.");
    currentPlan={...data,...json.plan};renderPlan(currentPlan);$("saveMessage").textContent="";toast("Your weekly plan is ready.");
  }catch(e){toast(e.message)}finally{btn.disabled=false;btn.textContent="✦ Generate my weekly plan"}
});
$("download").addEventListener("click",async()=>{
  if(!currentPlan)return;
  try{const res=await fetch("/api/export-preview",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify(currentPlan)});
    const j=await res.json();if(!res.ok)throw new Error(j.error||"Export failed.");
    window.location.href=j.url;
  }catch(e){toast(e.message)}
});
$("save").addEventListener("click",async()=>{
  if(!currentPlan)return;
  try{const res=await fetch("/api/save",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify(currentPlan)});
    const j=await res.json();if(!res.ok)throw new Error(j.error||"Save failed.");
    $("saveMessage").textContent=j.message;toast(j.message);loadHistory();
  }catch(e){toast(e.message)}
});
$("clear").addEventListener("click",()=>{
  document.querySelectorAll(".topic,.examples").forEach(x=>x.value="");
  ["week","dates"].forEach(id=>$(id).value="");
  $("resultPanel").hidden=true;currentPlan=null;toast("Daily topics and week details cleared.");
});
async function loadHistory(){
  try{const r=await fetch("/api/plans");const j=await r.json();
    $("history").innerHTML=j.plans.length?j.plans.map(p=>`<div class="history-item"><div><strong>${escapeHtml(p.week)}</strong><small>${escapeHtml(p.dates)} · Saved ${escapeHtml(p.created)}</small></div><a href="/download/${p.id}">Download .docx ↓</a></div>`).join(""):'<p class="muted">No saved plans yet. Generate and save your first week.</p>';
  }catch(e){$("history").innerHTML='<p class="muted">Could not load history.</p>'}
}
$("refresh").addEventListener("click",loadHistory);
loadHistory();
