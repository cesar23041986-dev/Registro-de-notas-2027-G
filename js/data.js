const SUBJECTS={7:['LL','LE','TAC','CV','DDM','EEFF','AEP','CCSS','CCNN','MAT'],8:['LL','LE','TAC','CV','DDM','EEFF','AEP','CCSS','CCNN','MAT'],9:['LL','LE','TAC','CV','DDM','EEFF','AEP','CCSS','CCNN','MAT'],10:['LL','LE','CV','DDM','EEFF','AEP','CCSS','QUI','FIS','MAT'],11:['LL','LE','CV','DDM','EEFF','AEP','CCSS','BIO','FIS','MAT']};
const QUAL=['TAC','CV','DDM','EEFF','AEP']; const NAMES={LL:'Lengua y Literatura',LE:'Lengua Extranjera',CCSS:'Ciencias Sociales',CCNN:'Ciencias Naturales',MAT:'Matemática',TAC:'TAC',CV:'Creciendo en Valores',DDM:'Derecho y Dignidad de la Mujer',EEFF:'Educación Física',AEP:'E.A.E.P',QUI:'Química',FIS:'Física',BIO:'Biología'};
const PERIODS=['I Corte','II Corte','I Semestre','III Corte','IV Corte','II Semestre','Nota Final'];
function qual(v){if(v===''||v==null)return'O';v=+v;return v>=90?'AA':v>=76?'AS':v>=60?'AF':'AI'}
function norm(s){return (s||'').toUpperCase().replace(/[\.\s]/g,'')}
let DB=JSON.parse(localStorage.getItem('sisatema_db')||'null')||{users:[{id:1,user:'admin',pass:'admin123',name:'Admin TIC',role:'Admin TIC',assign:[]}],students:[],grades:{},logo:'',sections:['A','B','C','D','E','F']};
function save(sync=true){localStorage.setItem('sisatema_db',JSON.stringify(DB));if(sync&&CONFIG.APPS_SCRIPT_URL){fetch(CONFIG.APPS_SCRIPT_URL,{method:'POST',mode:'no-cors',headers:{'Content-Type':'text/plain'},body:JSON.stringify({action:'save',data:DB})}).catch(()=>{})}}
async function loadCloud(){try{let r=await fetch(CONFIG.APPS_SCRIPT_URL+'?action=load');let j=await r.json();if(j.data){DB=j.data;localStorage.setItem('sisatema_db',JSON.stringify(DB))}}catch(e){}}
function gradeVal(st,subj,period){let g=DB.grades[st.id]||{};let get=p=>(g[p]||{})[subj];
 if(period==='I Semestre'){let a=get('I Corte'),b=get('II Corte');return avg(a,b,subj)}
 if(period==='II Semestre'){let a=get('III Corte'),b=get('IV Corte');return avg(a,b,subj)}
 if(period==='Nota Final'){ // I+II+III+IV
   if(QUAL.includes(subj)){let vals=['I Corte','II Corte','III Corte','IV Corte'].map(p=>get(p)).filter(Boolean);return vals.length?vals[vals.length-1]:''}
   let vals=['I Corte','II Corte','III Corte','IV Corte'].map(p=>get(p)); if(vals.some(v=>v===''||v==null))return''; return vals.reduce((s,v)=>s+ +v,0)/4; // promedio de la suma de cortes para escala 0-100; suma disponible en reports
 }
 return get(period)??''}
function avg(a,b,subj){if(QUAL.includes(subj))return b||a||'';if(a===''||a==null||b===''||b==null)return'';return (+a+ +b)/2}
function sumCortes(st,subj){let g=DB.grades[st.id]||{};return ['I Corte','II Corte','III Corte','IV Corte'].reduce((s,p)=>s+(+((g[p]||{})[subj])||0),0)}
