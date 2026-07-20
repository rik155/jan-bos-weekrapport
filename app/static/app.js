const employees = document.querySelector('#employees');
const form = document.querySelector('#reportForm');
const msg = document.querySelector('#message');
let signatureDirty = false;

function addEmployee(name=''){
  const row=document.createElement('div'); row.className='employee';
  row.innerHTML=`<div class="employee-top"><label>Werknemer<input class="emp-name" value="${name}"></label><button type="button" class="remove">Verwijder</button></div><div class="days">${['Ma','Di','Wo','Do','Vr','Za'].map(d=>`<label>${d}<input class="hours" type="number" min="0" max="24" step="0.25" value="0"></label>`).join('')}</div>`;
  row.querySelector('.remove').onclick=()=>{row.remove();calculate()};
  row.querySelectorAll('.hours').forEach(i=>i.addEventListener('input',calculate));
  employees.appendChild(row);
}
function calculate(){
  let total=0; document.querySelectorAll('.hours').forEach(i=>total+=Number(i.value)||0);
  document.querySelector('#weekTotal').textContent=total.toFixed(2).replace('.00','');
  const prev=Number(form.uren_vorige_week.value)||0;
  document.querySelector('#grandTotal').textContent=(total+prev).toFixed(2).replace('.00','');
}
document.querySelector('#addEmployee').onclick=()=>addEmployee();
form.uren_vorige_week.addEventListener('input',calculate); addEmployee();

const canvas=document.querySelector('#signature'), ctx=canvas.getContext('2d');
function resize(){const r=canvas.getBoundingClientRect(),d=window.devicePixelRatio||1;const old=signatureDirty?canvas.toDataURL():null;canvas.width=r.width*d;canvas.height=r.height*d;ctx.setTransform(d,0,0,d,0,0);ctx.lineWidth=2;ctx.lineCap='round';ctx.strokeStyle='#111';if(old){const im=new Image();im.onload=()=>ctx.drawImage(im,0,0,r.width,r.height);im.src=old}}
window.addEventListener('resize',resize); resize();
let drawing=false;
function point(e){const r=canvas.getBoundingClientRect(),t=e.touches?.[0]||e;return [t.clientX-r.left,t.clientY-r.top]}
function start(e){e.preventDefault();drawing=true;signatureDirty=true;const [x,y]=point(e);ctx.beginPath();ctx.moveTo(x,y)}
function move(e){if(!drawing)return;e.preventDefault();const [x,y]=point(e);ctx.lineTo(x,y);ctx.stroke()}
function stop(){drawing=false}
['mousedown','touchstart'].forEach(n=>canvas.addEventListener(n,start,{passive:false}));
['mousemove','touchmove'].forEach(n=>canvas.addEventListener(n,move,{passive:false}));
['mouseup','mouseleave','touchend'].forEach(n=>canvas.addEventListener(n,stop));
document.querySelector('#clearSignature').onclick=()=>{ctx.clearRect(0,0,canvas.width,canvas.height);signatureDirty=false};

form.addEventListener('submit',async e=>{
  e.preventDefault(); msg.textContent='';
  if(!signatureDirty){msg.className='error';msg.textContent='Zet eerst een handtekening.';return}
  const fd=new FormData(form);
  const werknemers=[...document.querySelectorAll('.employee')].map(el=>{const h=[...el.querySelectorAll('.hours')].map(i=>Number(i.value)||0);return {naam:el.querySelector('.emp-name').value,ma:h[0],di:h[1],wo:h[2],do:h[3],vr:h[4],za:h[5]}}).filter(w=>w.naam.trim());
  const body={opdrachtgever:fd.get('opdrachtgever'),opdrachtnummer:fd.get('opdrachtnummer'),object:fd.get('object'),weeknummer:fd.get('weeknummer'),datum:fd.get('datum'),voorman:fd.get('voorman'),betreft:fd.getAll('betreft'),materiaal:fd.get('materiaal'),werknemers,uren_vorige_week:Number(fd.get('uren_vorige_week'))||0,opmerkingen:fd.get('opmerkingen'),handtekening:canvas.toDataURL('image/png')};
  const btn=form.querySelector('.submit');btn.disabled=true;btn.textContent='Bezig met verzenden...';
  try{const res=await fetch('/api/weekrapporten',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(body)});const out=await res.json();if(!res.ok)throw new Error(out.detail||'Onbekende fout');msg.className='success';msg.innerHTML=`Verzonden! <a href="/api/weekrapporten/${out.id}/download">Excel downloaden</a>`;form.reset();employees.innerHTML='';addEmployee();document.querySelector('#clearSignature').click();calculate()}
  catch(err){msg.className='error';msg.textContent=err.message}
  finally{btn.disabled=false;btn.textContent='Weekrapport verzenden'}
});
if('serviceWorker' in navigator) navigator.serviceWorker.register('/static/sw.js');
