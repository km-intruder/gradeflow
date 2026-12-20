'use strict';
/* GradeFlow: 실성적 업로드 양식 작성. 원본 학생 행 순서를 유지하고 학번으로 대응한다. */
(function(){
const el=id=>document.getElementById(id);
let template=null, templateRows=[], preview=[], templateName='', mapped=null;
const cc=i=>{let n=i+1,v='';while(n){n--;v=String.fromCharCode(65+n%26)+v;n=Math.floor(n/26)}return v};
const norm=v=>String(v??'').replace(/[\s\u00a0]/g,'').trim();
const num=v=>typeof v==='number'?v:Number(v);
const round2=v=>Math.round((v+Number.EPSILON)*100)/100;
const scoreOf=(cell)=>{if(!cell)return '';if(cell.t==='n')return cell.v;if(cell.t==='s'||cell.t==='str')return cell.v??'';return cell.v??''};
const address=(r,c)=>cc(c)+(r+1);
function info(m,failed=false){el('templateMessage').textContent=m;el('templateMessage').style.color=failed?'#b42318':'#236a42'}
function clearPreview(message=''){preview=[];el('templatePreview').replaceChildren();el('templateStats').textContent='';el('templateDownload').disabled=true;if(message)info(message)}
function templateHeaders(){
 const headers=(templateRows[0]||[]).map(norm);
 const id=headers.indexOf('학번'), name=headers.findIndex(v=>v==='성명'||v==='이름');
 const grade=headers.findIndex(v=>v==='등급'||v==='학점');
 const start=headers.findIndex(v=>v.startsWith('직무역량평가'));
 if([id,name,grade,start].some(v=>v<0))throw Error('필수 열(학번, 성명, 등급, 직무역량평가)을 찾을 수 없습니다.');
 const visible=(templateRows[0]||[]).slice(start).findIndex((v,i)=>i>0&&norm(v)==='');
 const capacity=visible>0?visible:(templateRows[0]||[]).length-start;
 const attIndex=(templateRows[3]||[]).findIndex(v=>norm(v)==='출석'||norm(v)==='출석점수');
 if(attIndex<0)throw Error('양식 4행의 출석 열을 찾을 수 없습니다.');
 return {id,name,grade,start,attIndex,capacity};
}
function readRows(ws){
 const end=ws['!ref']||'A1:A1';
 return XLSX.utils.sheet_to_json(ws,{header:1,defval:'',blankrows:true,range:end,raw:true});
}
function loadTemplate(file,filename){
 if(!file)return;
 if(!/\.xlsx$/i.test(filename)){info('XLSX 파일만 사용할 수 있습니다.',true);return}
 try{
  template=XLSX.read(file instanceof ArrayBuffer?file:file,{type:'array',cellStyles:true});
  templateName=filename||'성적입력양식.xlsx';
  const ws=template.Sheets[template.SheetNames[0]];
  templateRows=readRows(ws);
  const h=templateHeaders();
  const existing=(templateRows[0]||[]).slice(h.start).filter(v=>norm(v).startsWith('직무역량평가'));
  const count=existing.length||2;
  if(count>12)throw Error('템플릿 직무역량 항목이 12개보다 많습니다.');
  configureCompetencies(count);
  const labels=el('skillFields').children;
  for(let i=0;i<count;i++){
   const val=norm((templateRows[0]||[])[h.start+i]);
   if(val)labels[i].querySelector('.skillName').value=String((templateRows[0]||[])[h.start+i]);
   const p=num((templateRows[2]||[])[h.start+i]);
   if(Number.isFinite(p)&&p>0)labels[i].querySelector('.skillMax').value=p;
  }
  validSkillsFromTemplate();
  clearPreview();
  info('입력 양식 불러오기 완료: '+(templateRows.length-4)+'개 학생 행 · 직무역량 '+count+'개 항목. 성적 산출 후 [입력안 생성·확인]을 클릭하세요.');
 }catch(e){template=null;templateRows=[];clearPreview();info('양식 분석 실패: '+e.message,true)}
}
function validSkillsFromTemplate(){if(typeof validateCompetencies==='function')validateCompetencies()}
function preparedRows(){
 if(!template)throw Error('실제 성적 입력용 XLSX 양식을 선택하세요.');
 if(!result.length)throw Error('먼저 LMS 성적 파일을 불러와 성적 산출을 진행하세요.');
 window.gradeflowGradeCheck.assertVerified();
 if(!validateCompetencies())throw Error('직무역량 배점 합계는 80점이며 항목명 중복은 허용되지 않습니다.');
 const h=templateHeaders(),fields=competenceConfig(),lookup=new Map(result.map(st=>[norm(st.id),st]));
 const out=[],notFound=[],mismatch=[];
 for(let ri=4;ri<templateRows.length;ri++){
  const row=templateRows[ri]||[],id=norm(row[h.id]);if(!id)continue;
  const rawStudent=lookup.get(id);
  const student=rawStudent?{...rawStudent,grade:window.gradeflowGradeCheck.resolvedGrade(rawStudent)}:null;
  const attVal=row[h.attIndex],att=num(attVal);
  const name=String(row[h.name]??'');
  if(!student){notFound.push(name+' ('+id+')');out.push({ri,id,name,found:false,att:attVal});continue}
  if(!Number.isFinite(att)){mismatch.push(id+' 출석 값 오류');out.push({ri,id,name,found:false,att:attVal});continue}
  if(Math.abs(att-student.attendance)>.01)mismatch.push(id+' 출석 불일치: 양식 '+att+' / LMS '+student.attendance);
  const base=el('templateBasis').value==='final'?student.final:student.raw;
  const rawTarget=round2(base-att),target=Math.round(rawTarget);
  if(rawTarget<0||rawTarget>80)mismatch.push(id+' 직무역량 목표 '+rawTarget+'점 (허용 0~80)');
  const parts=rawTarget>=0&&rawTarget<=80?splitCompetence(target,fields):fields.map(()=>0);
  out.push({ri,id,name,found:true,att,student,base,target,rawTarget,parts,invalid:rawTarget<0||rawTarget>80});
 }
 if(!out.length)throw Error('템플릿에 학생 목록이 없습니다.');
 if(out.filter(x=>x.found).length===0)throw Error('LMS와 템플릿 간에 일치하는 학번이 없습니다.');
 mapped={h,fields,notFound,mismatch};
 return out;
}
function renderTable(){
 const body=el('templatePreview');body.replaceChildren();
 const headers=el('templatePreviewHead');headers.replaceChildren();
 const headerRow=headers.insertRow();
 ['학번','성명','출석','원점수','최종학점','직무역량 목표(정수)',...mapped.fields.map(f=>f.name+' / '+f.max),'입력합계','차이','상태'].forEach(label=>{const th=document.createElement('th');th.textContent=label;headerRow.append(th)});
 preview.forEach((item,idx)=>{
  const tr=body.insertRow();tr.dataset.idx=idx;
  const put=v=>{tr.insertCell().textContent=v};
  put(item.id);put(item.name);put(item.att);put(item.found?item.student.raw:'—');put(item.found?item.student.grade:'—');put(item.found?item.target:'—');
  mapped.fields.forEach((field,i)=>{const td=tr.insertCell();if(!item.found){td.textContent='—';return}const input=document.createElement('input');input.type='number';input.min=0;input.max=field.max;input.step='1';input.style.width='68px';input.value=item.parts[i];input.setAttribute('aria-label',item.name+' '+field.name);input.addEventListener('input',()=>{item.parts[i]=input.value===''?NaN:Number(input.value);refreshTotals()});td.append(input)});
  tr.insertCell().className='partTotal';tr.insertCell().className='partDiff';tr.insertCell().className='partState';
 });
 refreshTotals();
}
function refreshTotals(){
 let errors=0,found=0;preview.forEach((item,i)=>{
  const tr=el('templatePreview').rows[i];if(!tr)return;
  const subtotal=round2((item.parts||[]).reduce((s,v)=>s+v,0));
  const delta=item.found?round2(subtotal-item.target):null;
  let problem=!item.found?'학번 불일치':item.invalid?'점수 범위 오류':'';
  if(item.found){
   found++;
   item.parts.forEach((v,j)=>{if(!Number.isInteger(v)||v<0||v>mapped.fields[j].max)problem='0 이상의 정수 및 배점 범위만 허용'});
   if(delta!==0)problem=problem||'합계 불일치';
  }
  if(problem)errors++;
  tr.querySelector('.partTotal').textContent=item.found?subtotal:'—';
  tr.querySelector('.partDiff').textContent=item.found?delta:'—';
  tr.querySelector('.partState').textContent=problem||'정상';
  tr.style.background=problem?'#fff1f0':'';
 });
 const unique=preview.filter(p=>p.found).map(p=>p.id);
 const duplicate=unique.length!==new Set(unique).size;
 if(duplicate)errors++;
 const warnings=mapped.mismatch.length;
 el('templateStats').textContent='양식 학생 '+preview.length+'명 · 학번 일치 '+found+'명 · 입력 오류 '+errors+'건 · 출석/점수 검토 '+warnings+'건 · 소수점 총합은 정수 반올림 적용'+(duplicate?' · 중복 학번 발견':'');
 el('templateStats').style.color=errors||warnings?'#a23c16':'#1c6b42';
 el('templateDownload').disabled=errors>0||warnings>0;
}
function fillTemplate(){
 if(!template||!preview.length||!mapped)throw Error('입력안을 먼저 생성하세요.');
 refreshTotals();
 if(el('templateDownload').disabled)throw Error('학번·출석 비교·점수 합계 오류를 확인하세요.');
 const wb=XLSX.read(XLSX.write(template,{type:'array',bookType:'xlsx',cellStyles:true}),{type:'array',cellStyles:true});
 const ws=wb.Sheets[wb.SheetNames[0]],{h,fields}=mapped;
 function cell(r,c,v){const ref=address(r,c),old=ws[ref]||{};ws[ref]={...old,t:typeof v==='number'?'n':'s',v};delete ws[ref].f}
 // 기존 직무역량 표시는 작성한 개수만큼 갱신, 남아 있는 구(舊) 항목 정보는 정리
 const existing=(templateRows[0]||[]).slice(h.start).filter(v=>norm(v).startsWith('직무역량평가')).length;
 const slots=Math.max(existing,fields.length);
 if(h.start+slots>=h.attIndex)throw Error('평가 열과 출석 열이 겹칩니다.');
 for(let j=0;j<slots;j++){
   if(j<fields.length){cell(0,h.start+j,fields[j].name);cell(1,h.start+j,'수행준거');cell(2,h.start+j,fields[j].max);cell(3,h.start+j,String((templateRows[3]||[])[h.start+j]||'직무역량 평가'))}
   else for(let r=0;r<4;r++)delete ws[address(r,h.start+j)];
 }
 for(const row of preview){if(!row.found)continue;cell(row.ri,h.grade,row.student.grade.replace(/0$/,''));row.parts.forEach((v,j)=>cell(row.ri,h.start+j,v));}
 // 원본 스타일과 출석값은 유지. 템플릿에 원래 없던 열이 생겨도 ref 확장.
 const ref=XLSX.utils.decode_range(ws['!ref']||'A1:A1');ref.e.c=Math.max(ref.e.c,h.start+slots-1);ref.e.r=Math.max(ref.e.r,templateRows.length-1);ws['!ref']=XLSX.utils.encode_range(ref);
 XLSX.writeFile(wb,templateName.replace(/\.xlsx$/i,'')+'_GradeFlow_입력완료.xlsx',{cellStyles:true});
}
async function receiveTemplate(file){
 if(!file)return;
 if(!/\.xlsx$/i.test(file.name)){info('학교 성적 입력 양식은 XLSX 파일 하나만 선택해 주세요.',true);return}
 try{clearPreview();el('templateSelectedName').textContent='선택된 파일: '+file.name;const buffer=await file.arrayBuffer();loadTemplate(buffer,file.name)}
 catch(e){info('파일 열기 실패: '+e.message,true)}
}
el('templateFile').addEventListener('change',()=>receiveTemplate(el('templateFile').files?.[0]));
const schoolZone=el('templateDropzone');
schoolZone.addEventListener('click',()=>el('templateFile').click());
schoolZone.addEventListener('keydown',e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();el('templateFile').click()}});
for(const eventName of ['dragenter','dragover'])schoolZone.addEventListener(eventName,e=>{e.preventDefault();e.stopPropagation();if(e.dataTransfer)e.dataTransfer.dropEffect='copy';schoolZone.style.background='#deebff';schoolZone.style.borderColor='#174c91'});
for(const eventName of ['dragleave','drop'])schoolZone.addEventListener(eventName,e=>{e.preventDefault();e.stopPropagation();schoolZone.style.background='#f7fbff';schoolZone.style.borderColor='#9cb7d8'});
schoolZone.addEventListener('drop',e=>{e.preventDefault();e.stopPropagation();const files=e.dataTransfer?.files;if(!files||files.length!==1){info('학교 성적 입력 양식 XLSX 파일 하나만 끌어다 놓으세요.',true);return}receiveTemplate(files[0])});
el('templateAnalyze').addEventListener('click',()=>{
 try{preview=preparedRows();renderTable();if(mapped.notFound.length)info('학번 불일치: '+mapped.notFound.join(', '),true);else if(mapped.mismatch.length)info('점수/출석 검토: '+mapped.mismatch.slice(0,6).join(' · '),true);else info('입력안 작성 완료. 항목별 점수를 수정한 뒤 상태가 모두 정상인지 확인하고 다운로드하세요.')}
 catch(e){clearPreview();info(e.message,true)}
});
el('templateDownload').addEventListener('click',()=>{try{fillTemplate();info('성적 입력 양식 XLSX 생성 완료. 파일을 열어 점수·등급을 최종 검토하세요.')}catch(e){info('다운로드 실패: '+e.message,true)}});
el('calc').addEventListener('click',()=>{clearPreview('성적 산출 결과가 변경되었으므로 양식 입력안을 다시 생성해 주세요.')});
el('file').addEventListener('change',()=>{clearPreview('LMS 성적 파일이 바뀌었습니다. 성적 산출 후 양식 입력안을 다시 생성하세요.')});
el('skillFields').addEventListener('input',()=>clearPreview('직무역량 항목이 변경되었습니다. 입력안을 다시 생성하세요.'));
el('applySkillCount').addEventListener('click',()=>clearPreview('배점 구성을 변경했습니다. 입력안을 다시 생성하세요.'));
el('skillReset').addEventListener('click',()=>clearPreview('배점 구성을 초기화했습니다. 입력안을 다시 생성하세요.'));
el('templateBasis').addEventListener('change',()=>clearPreview('기준 점수를 변경했습니다. 입력안을 다시 생성하세요.'));
})();