
const FILL=c=>({type:'pattern',pattern:'solid',fgColor:{argb:c}});
const GREEN=FILL('FF00B050'),PINK=FILL('FFF2DCDB'),YEL=FILL('FFFFFF00'),BLUE=FILL('FFBDD7EE');
function style(ws){ws.eachRow(r=>r.eachCell(c=>{c.border={top:{style:'thin'},left:{style:'thin'},bottom:{style:'thin'},right:{style:'thin'}};c.alignment={horizontal:'center',vertical:'center',wrapText:true}}))}
async function addLogo(wb,ws){try{let b=await fetch('assets/logo-inggl.png').then(r=>r.arrayBuffer());ws.addImage(wb.addImage({buffer:b,extension:'png'}),{tl:{col:0,row:0},ext:{width:85,height:85}})}catch(e){}}
async function saveWb(wb,n){saveAs(new Blob([await wb.xlsx.writeBuffer()]),n)}
const failCount=(st,g,p)=>SUBJECTS[g].filter(s=>{let v=gradeVal(st,s,p);return QUAL.includes(s)?v==='AI':v!==''&&v<60}).length;
const approved=(st,s,p)=>{let v=gradeVal(st,s,p);return QUAL.includes(s)?!!v&&v!=='AI':v>=60};
async function exportSabana(){let turno=val('turno'),g=+val('grado'),sec=val('seccion'),per=val('periodo'),sts=studentsFiltered(turno,g,sec),subs=SUBJECTS[g];
const wb=new ExcelJS.Workbook(),ws=wb.addWorksheet('Sabana');await addLogo(wb,ws);
ws.mergeCells(1,2,1,20);ws.getCell(1,2).value=CONFIG.INSTITUTO;ws.getCell(1,2).font={bold:true,size:16};
ws.mergeCells(2,2,2,20);ws.getCell(2,2).value=`Prof. Guía:  Grado ${g}° "${sec}" Turno ${turno}`;
let F=sts.filter(s=>s.sexo==='F').length;ws.mergeCells(3,1,3,20);let c=ws.getCell(3,1);c.value=`Matricula Inicial: ${sts.length} F: ${F} M: ${sts.length-F}   Matricula Actual: ${sts.length} F: ${F} M: ${sts.length-F}   ${per.toUpperCase()} 2026`;c.fill=BLUE;c.font={bold:true};
let h1=['N°','NOMBRES Y APELLIDOS','F','Cod Único Per'],h2=['','','',''];subs.forEach(s=>QUAL.includes(s)?(h1.push(s),h2.push('CUAL')):(h1.push(s,''),h2.push('CUAN','CUAL')));h1.push('PORCENTAJE','','Reprobados','APROBADO/REPROBADO');h2.push('CUAN','CUAL','','');
ws.addRow(h1);ws.addRow(h2);
sts.forEach((st,i)=>{let r=[i+1,st.nombre,st.sexo,st.codigo],vals=[];subs.forEach(s=>{let v=gradeVal(st,s,per);r.push(v);if(!QUAL.includes(s)){r.push(qual(v));if(v!=='')vals.push(+v)}});let prom=vals.length?+(vals.reduce((a,b)=>a+b,0)/vals.length).toFixed(2):'';let f=failCount(st,g,per);r.push(prom,qual(prom),f,f?'REPROBADO':'APROBADO');ws.addRow(r)});
ws.columns.forEach((col,i)=>col.width=i==1?38:11);style(ws);await saveWb(wb,`Sabana_${g}${sec}_${per}.xlsx`)}
const ORDER=['MAT','LL','LE','TAC','DDM','CV','EEFF','AEP','CCNN','QUI','FIS','BIO','CCSS'];
async function exportConsolidado(){const wb=new ExcelJS.Workbook();for(let per of PERIODS){const ws=wb.addWorksheet(per.slice(0,31));await addLogo(wb,ws);
ws.mergeCells(1,2,1,19);ws.getCell(1,2).value='CONSOLIDADO DE RENDIMIENTO ACADEMICO POR ASIGNATURA Y PORCENTAJES DE EDUCACIÓN SECUNDARIA';ws.getCell(1,2).font={bold:true};
ws.mergeCells(2,1,2,19);ws.getCell(2,1).value=`ESCUELA: INSTITUTO GASPAR GARCIA LAVIANA  MES:  EVALUACIÓN: ${per.toUpperCase()}`;
ws.addRow(['ASIGNATURA/GRADO','SEPTIMO','','','OCTAVO','','','NOVENO','','','DECIMO','','','UNDECIMO','','','TOTAL','','']);
ws.addRow(['','EVAL.','APROB.','%','EVAL.','APROB.','%','EVAL.','APROB.','%','EVAL.','APROB.','%','EVAL.','APROB.','%','EVAL.','APROB.','%']);
[3,4].forEach(r=>ws.getRow(r).eachCell(c=>{c.fill=GREEN;c.font={bold:true}}));
ORDER.forEach(sub=>{let row=[(NAMES[sub]||sub).toUpperCase()],te=0,ta=0;[7,8,9,10,11].forEach(g=>{if(!SUBJECTS[g].includes(sub)){row.push('','','');return}let sts=studentsFiltered('',g,''),ev=sts.filter(st=>gradeVal(st,sub,per)!==''),ap=ev.filter(st=>approved(st,sub,per));te+=ev.length;ta+=ap.length;row.push(ev.length,ap.length,ev.length?+(ap.length/ev.length*100).toFixed(1):0)});row.push(te,ta,te?+(ta/te*100).toFixed(2):0);let r=ws.addRow(row);r.getCell(1).fill=GREEN;r.getCell(1).font={bold:true};[7,8,9,10,11].forEach((g,i)=>{if(!SUBJECTS[g].includes(sub))for(let k=0;k<3;k++)r.getCell(2+i*3+k).fill=GREEN})});
ws.columns.forEach((col,i)=>col.width=i==0?34:10);style(ws)}await saveWb(wb,'Consolidado_Todos_Cortes_Grados.xlsx')}
async function exportCategoria(){let per=val('periodo');const wb=new ExcelJS.Workbook(),ws=wb.addWorksheet('Categoria');await addLogo(wb,ws);
ws.mergeCells(1,2,1,29);ws.getCell(1,2).value='INFORME DE RENDIMIENTO ACADEMICO POR CATEGORIA EDUCACIÓN PRIMARIA O SECUNDARIA';ws.getCell(1,2).font={bold:true};
ws.mergeCells(2,1,2,29);ws.getCell(2,1).value=`ESCUELA: INSTITUTO NACIONAL GASPAR GARCIA LAVIANA  MES:  EVALUACIÓN: ${per.toUpperCase()} 2026`;
ws.addRow(['GRADOS','MAT. INICIAL','','MAT. ACTUAL','','% DE RETENCIÓN','','EVALUADOS','','PROMOVIDOS','','','','CATEGORIA DE PROMOCIÓN','','','','','','','','NO PROMOVIDOS','','','','','','','']);
ws.addRow(['','AS','F','AS','F','AS','F','AS','F','AS','%','F','%','AA (100-90)','','AS (76-89)','','AF (60-75)','','AI (0-59)','','1 DISCIPLINA','','2 DISCIPLINA','','3 DISCIPLINA','','MAS DE 3 DISC','']);
ws.addRow(['','','','','','','','','','','','','','AS','F','AS','F','AS','F','AS','F','AS','F','AS','F','AS','F','AS','F']);
[3,4,5].forEach(r=>ws.getRow(r).eachCell(c=>{c.fill=PINK;c.font={bold:true,size:9}}));
[7,8,9,10,11].forEach(g=>{let sts=studentsFiltered('',g,'');
let calc=list=>{let ev=list.filter(st=>SUBJECTS[g].some(s=>gradeVal(st,s,per)!=='')),prom=ev.filter(st=>failCount(st,g,per)===0);
let cat=q=>ev.filter(st=>{let v=SUBJECTS[g].filter(s=>!QUAL.includes(s)).map(s=>gradeVal(st,s,per)).filter(x=>x!=='');return v.length&&qual(v.reduce((a,b)=>a+ +b,0)/v.length)===q}).length;
let np=n=>ev.filter(st=>failCount(st,g,per)===n).length;
return{mat:list.length,ev:ev.length,prom:prom.length,aa:cat('AA'),as:cat('AS'),af:cat('AF'),ai:cat('AI'),n1:np(1),n2:np(2),n3:np(3),nm:ev.filter(st=>failCount(st,g,per)>3).length}};
let A=calc(sts),Fm=calc(sts.filter(s=>s.sexo==='F'));
let r=ws.addRow([g+'°',A.mat,Fm.mat,A.mat,Fm.mat,100,100,A.ev,Fm.ev,A.prom,A.ev?Math.round(A.prom/A.ev*100):0,Fm.prom,Fm.ev?Math.round(Fm.prom/Fm.ev*100):0,A.aa,Fm.aa,A.as,Fm.as,A.af,Fm.af,A.ai,Fm.ai,A.n1,Fm.n1,A.n2,Fm.n2,A.n3,Fm.n3,A.nm,Fm.nm]);r.eachCell(c=>c.fill=YEL)});
ws.columns.forEach(col=>col.width=8);ws.getColumn(1).width=14;style(ws);await saveWb(wb,'Rendimiento_por_Categoria_'+per+'.xlsx')}
async function exportRendAsignatura(){let per=val('periodo');const wb=new ExcelJS.Workbook(),ws=wb.addWorksheet('RendAsignatura');await addLogo(wb,ws);
ws.mergeCells(1,2,1,35);ws.getCell(1,2).value='RENDIMIENTO ACADEMICO POR ASIGNATURA DE SECUNDARIA';ws.getCell(1,2).font={bold:true};
ws.mergeCells(2,1,2,35);ws.getCell(2,1).value=`ESCUELA: INSTITUTO NACIONAL GASPAR GARCIA LAVIANA  FECHA:  CORTE EVALUATIVO: ${per.toUpperCase()}`;
ws.addRow(['GRADO','TOTALES X GRADO','','','','','','',...ORDER.flatMap(s=>[s,''])]);
ws.addRow(['','MAT. ACTUAL','','APROB. LIMP','','APLAZ. 1 A 2','','APLAZ. 3 O +','',...ORDER.flatMap(()=>['APROBADOS',''])]);
ws.addRow(['','TOTAL','FEM','TOTAL','FEM','TOTAL','FEM','TOTAL','FEM',...ORDER.flatMap(()=>['TOTAL','FEM'])]);
[3,4,5].forEach(r=>ws.getRow(r).eachCell(c=>{c.fill=BLUE;c.font={bold:true,size:8}}));
[7,8,9,10,11].forEach(g=>{let sts=studentsFiltered('',g,''),fem=sts.filter(s=>s.sexo==='F');
let st=list=>[list.filter(x=>failCount(x,g,per)===0).length,list.filter(x=>{let f=failCount(x,g,per);return f>=1&&f<=2}).length,list.filter(x=>failCount(x,g,per)>=3).length];
let A=st(sts),F=st(fem),row=[g+'°',sts.length,fem.length,A[0],F[0],A[1],F[1],A[2],F[2]];
ORDER.forEach(sub=>{if(!SUBJECTS[g].includes(sub))row.push('','');else row.push(sts.filter(x=>approved(x,sub,per)).length,fem.filter(x=>approved(x,sub,per)).length)});
let r=ws.addRow(row);ORDER.forEach((sub,i)=>{if(!SUBJECTS[g].includes(sub)){r.getCell(10+i*2).fill=GREEN;r.getCell(11+i*2).fill=GREEN}})});
ws.columns.forEach(col=>col.width=8);style(ws);await saveWb(wb,'Rendimiento_por_Asignatura_'+per+'.xlsx')}
async function exportRendimiento(t){return exportRendAsignatura()}
