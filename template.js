'use strict';
/* GradeFlow: 실성적 업로드 양식 작성. 원본 학생 행 순서를 유지하고 학번으로 대응한다. */
(function(){
const el=id=>document.getElementById(id);
let template=null, templateSource=null, templateRows=[], preview=[], templateName='', mapped=null;
const cc=i=>{let n=i+1,v='';while(n){n--;v=String.fromCharCode(65+n%26)+v;n=Math.floor(n/26)}return v};
const norm=v=>String(v??'').replace(/[\s\u00a0]/g,'').trim();
const num=v=>typeof v==='number'?v:Number(v);
const round2=v=>Math.round((v+Number.EPSILON)*100)/100;
const scoreOf=(cell)=>{if(!cell)return '';if(cell.t==='n')return cell.v;if(cell.t==='s'||cell.t==='str')return cell.v??'';return cell.v??''};
const address=(r,c)=>cc(c)+(r+1);
function info(m,failed=false){el('templateMessage').textContent=m;el('templateMessage').style.color=failed?'#b42318':'#236a42'}
function clearPreview(message=''){window.gradeflowGeneral?.reset();el('generalBulkAdjustment').style.display='none';el('generalBulkResult').textContent='';el('templateBasis').closest('label').style.display='';el('templateGradeException').closest('label').style.display='';el('templateDownloadStatus').textContent='';el('templateAttendanceReview').style.display='none';el('templateAttendanceConfirm').checked=false;preview=[];mapped=null;el('templatePreview').replaceChildren();el('templatePreviewHead').replaceChildren();el('templateStats').textContent='';el('templateGradeStats').textContent='';el('templateGradeException').checked=false;el('templateDownload').disabled=true;if(message)info(message)}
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
function initializeTemplateType(){
 if(!template||!templateRows.length)return;
 const requested=el('templateTypeMode').value;
 const generalDetected=!!window.gradeflowGeneral?.isGeneral(templateRows);
 const competencyDetected=(templateRows[0]||[]).some(v=>norm(v).startsWith('직무역량평가'));
 const detected=generalDetected?'general':competencyDetected?'competency':'unknown';
 const selected=requested==='auto'?detected:requested;
 clearPreview();
 const describe=selected==='general'?'일반 성적 입력':selected==='competency'?'역량기반 성적 입력':'판별 불가';
 el('templateDetectionDetail').textContent='파일: '+templateName+'\n일반 성적 기준(2행 학번·이름·중간(40)·기말(40)): '+(generalDetected?'충족':'미충족')+'\n역량기반 기준(1행 직무역량평가 열): '+(competencyDetected?'충족':'미충족')+'\n판별: '+(detected==='general'?'일반 성적':detected==='competency'?'역량기반':'판별 불가')+' / 실제 처리: '+describe+' ('+(requested==='auto'?'자동':'수동 선택')+')';
 if(selected==='unknown')throw Error('일반 성적(중간·기말) 또는 역량기반(직무역량평가) 양식의 기준 열을 찾지 못했습니다.');
 el('templateTypeUploadStatus').textContent='양식 분석 완료: '+(requested==='auto'?'자동 판별':'직접 선택')+' · '+describe;
 if(selected==='general'){
  if(detected!=='general')throw Error('일반 성적 양식의 학번·이름·중간(40)·기말(40) 열을 확인할 수 없습니다. 3번 양식 또는 유형을 확인하세요.');
  window.gradeflowGeneral.load(template,templateSource,templateRows,templateName);
  return;
 }
 const h=templateHeaders();
 el('templateTypeStatus').textContent='선택: '+(requested==='auto'?'자동 판별':'직접 선택')+' · 역량기반 성적 입력 양식';
 const existing=(templateRows[0]||[]).slice(h.start).filter(v=>norm(v).startsWith('직무역량평가'));
 const count=existing.length||2;
 if(count>12)throw Error('템플릿 직무역량 항목이 12개보다 많습니다.');
 configureCompetencies(count);
 const labels=el('skillFields').children;
 for(let i=0;i<count;i++){
  const val=norm((templateRows[0]||[])[h.start+i]);
  if(val){const stage=String((templateRows[0]||[])[h.start+i]).trim(),criterion=String((templateRows[3]||[])[h.start+i]??'').trim();labels[i].querySelector('.skillName').value=criterion?stage+' - '+criterion:stage+' ('+(i+1)+')'}
  const p=num((templateRows[2]||[])[h.start+i]);
  if(Number.isFinite(p)&&p>0)labels[i].querySelector('.skillMax').value=p;
 }
 validSkillsFromTemplate();
 info('역량기반 양식 불러오기 완료: '+(templateRows.length-4)+'개 학생 행 · 직무역량 '+count+'개 항목. [입력안 생성·확인]을 클릭하세요.');
}
function loadTemplate(file,filename){
 if(!file)return;
 if(!/\.xlsx$/i.test(filename)){info('XLSX 파일만 사용할 수 있습니다.',true);return}
 try{
  templateSource=file instanceof ArrayBuffer?file.slice(0):file;
  template=XLSX.read(templateSource,{type:'array',cellStyles:true});
  templateName=filename||'성적입력양식.xlsx';
  const ws=template.Sheets[template.SheetNames[0]];
  templateRows=readRows(ws);
  initializeTemplateType();
 }catch(e){
  window.gradeflowGeneral?.reset();
  el('templateDownload').disabled=true;
  el('templateTypeUploadStatus').textContent='양식 유형 확인 필요: '+e.message;
  el('templateDetectionDetail').textContent='오류: '+e.message;
  info('양식 분석 실패: '+e.message,true);
 }
}
function validSkillsFromTemplate(){if(typeof validateCompetencies==='function')validateCompetencies()}
function preparedRows(){
 if(!template)throw Error('실제 성적 입력용 XLSX 양식을 선택하세요.');
 if(!result.length)throw Error('먼저 LMS 성적 파일을 불러와 성적 산출을 진행하세요.');
 window.gradeflowGradeCheck.assertVerified();
 window.gradeflowReview?.assertAllowed();
 if(!validateCompetencies())throw Error('직무역량 배점 합계는 80점이며 항목명 중복은 허용되지 않습니다.');
 const h=templateHeaders(),fields=competenceConfig(),lookup=new Map(result.map(st=>[norm(st.id),st]));
 const out=[],notFound=[],mismatch=[],attendanceDiff=[];
 for(let ri=4;ri<templateRows.length;ri++){
  const row=templateRows[ri]||[],id=norm(row[h.id]);if(!id)continue;
  const rawStudent=lookup.get(id);
  const student=rawStudent?{...rawStudent,grade:window.gradeflowGradeCheck.resolvedGrade(rawStudent)}:null;
  const attVal=row[h.attIndex],att=num(attVal);
  const name=String(row[h.name]??'');
  if(!student){notFound.push(name+' ('+id+')');out.push({ri,id,name,found:false,att:attVal});continue}
  if(!Number.isFinite(att)){mismatch.push(id+' 출석 값 오류');out.push({ri,id,name,found:false,att:attVal});continue}
  if(Math.abs(att-student.attendance)>.01)attendanceDiff.push({id,name,lms:student.attendance,school:att,diff:round2(att-student.attendance)});
  const base=el('templateBasis').value==='final'?student.final:student.raw;
  const rawTarget=round2(base-att);
  // Relative grading may produce a corrected total above attendance + 80.
  // Clamp competency points only when the resulting grade remains the same.
  const capped=rawTarget>80&&scoreGrade(att+80,att)===normalizeGrade(student.grade);
  const target=capped?80:Math.round(rawTarget);
  const invalid=rawTarget<0||(rawTarget>80&&!capped);
  if(invalid)mismatch.push(id+' '+name+': 보정 총점 '+base+'점, 출석 '+att+'점. 직무역량 최대 80점으로 확정 학점 '+normalizeGrade(student.grade)+'을 유지할 수 없습니다.');
  const parts=!invalid?splitCompetence(target,fields):fields.map(()=>0);
  out.push({ri,id,name,found:true,att,student,base,target,rawTarget,parts,capped,minusOne:false,gradeAligned:false,alignmentChange:0,invalid});
 }
 if(!out.length)throw Error('템플릿에 학생 목록이 없습니다.');
 if(out.filter(x=>x.found).length===0)throw Error('LMS와 템플릿 간에 일치하는 학번이 없습니다.');
 mapped={h,fields,notFound,mismatch,attendanceDiff};
 return out;
}
function renderTable(){
 const body=el('templatePreview');body.replaceChildren();
 const headers=el('templatePreviewHead');headers.replaceChildren();
 const headerRow=headers.insertRow();
 ['학번','성명','출석','원점수','확정 학점','원래 보정 총점','배점 상한 처리','직무역량 목표(정수)',...mapped.fields.map(f=>f.name+' / '+f.max),'직무역량 합계','목표 대비','-1점 조정','출석+직무역량 총점','총점 환산 학점','학점 일치','확정 학점 맞춤','상태'].forEach(label=>{const th=document.createElement('th');th.textContent=label;headerRow.append(th)});
 preview.forEach((item,idx)=>{
  const tr=body.insertRow();tr.dataset.idx=idx;tr.dataset.originalIndex=idx;item.previewTr=tr;
  const put=v=>{tr.insertCell().textContent=v};
  put(item.id);put(item.name);put(item.att);put(item.found?item.student.raw:'—');put(item.found?item.student.grade:'—');put(item.found?item.base:'—');put(item.found?(item.capped?'최대 '+(item.att+80)+'점 적용':'—'):'—');put(item.found?item.target:'—');
  mapped.fields.forEach((field,i)=>{const td=tr.insertCell();if(!item.found){td.textContent='—';return}const input=document.createElement('input');input.type='number';input.min=0;input.max=field.max;input.step='1';input.style.width='68px';input.value=item.parts[i];input.setAttribute('aria-label',item.name+' '+field.name);input.addEventListener('input',()=>{if(item.minusOne){item.minusOne=false;item.minusOneIndex=-1}item.gradeAligned=false;item.alignmentChange=0;item.parts[i]=input.value===''?NaN:Number(input.value);refreshTotals()});td.append(input)});
  tr.insertCell().className='partTotal';tr.insertCell().className='partDiff';
  const adjustCell=tr.insertCell();adjustCell.className='minusOneCell';
  if(item.found){const adjust=document.createElement('input');adjust.type='checkbox';adjust.checked=!!item.minusOne;adjust.setAttribute('aria-label',item.name+' -1점 조정');adjust.title='한 단계 높은 환산 학점이 -1점으로 확정 학점과 일치하는 경우에만 적용 가능';adjust.addEventListener('change',()=>{const next=adjust.checked;if(!setMinusOne(item,next)){adjust.checked=!!item.minusOne;info('이 학생은 -1점으로 학점이 바로잡히지 않거나 해당 배점에서 차감할 수 없습니다.',true)}else refreshTotals()});adjustCell.append(adjust)}
  tr.insertCell().className='overallTotal';tr.insertCell().className='computedGrade';tr.insertCell().className='gradeMatch';
  const alignCell=tr.insertCell();alignCell.className='gradeAlignCell';
  if(item.found){const align=document.createElement('button');align.type='button';align.textContent='점수 맞춤';align.title='확정 학점 구간에 들어가도록 직무역량 합계를 수동 승인 후 조정';align.onclick=()=>{try{alignStudentGrade(item);syncPointInputs();refreshTotals();info(item.name+' ('+item.id+')의 직무역량 점수를 확정 학점 '+normalizeGrade(item.student.grade)+' 구간에 맞게 조정했습니다. 실제 평가 근거와 일치하는지 확인하세요.')}catch(e){info(e.message,true)}};alignCell.append(align)}
  tr.insertCell().className='partState';
 });
 refreshTotals();window.gradeflowSortPreview?.();
}
function normalizeGrade(value){return String(value??'').trim().replace(/0$/,'').toUpperCase()}
function scoreGrade(value,attendance){
 if(attendance===0)return 'F';
 if(!Number.isFinite(value)||value<0||value>100)return '검토';
 for(let i=0;i<L.length;i++)if(value>=L[i])return normalizeGrade(G[i]);
 return 'F';
}
function onePointEligible(item){
 if(!item.found||item.invalid||item.att===0||!item.parts.every(Number.isInteger))return false;
 const current=item.parts.reduce((a,b)=>a+b,0)+item.att;
 const before=scoreGrade(current,item.att),after=scoreGrade(current-1,item.att),expected=normalizeGrade(item.student.grade);
 const order=['A+','A','B+','B','C+','C','D+','D','F'];
 return current>=1&&before!==expected&&after===expected&&order.indexOf(before)===order.indexOf(expected)-1&&item.parts.some(x=>x>=1);
}
function setMinusOne(item,enabled){
 if(!enabled){if(item.minusOne){item.parts[item.minusOneIndex]+=1;item.minusOne=false;item.minusOneIndex=-1}return true}
 if(item.minusOne)return true;
 if(!onePointEligible(item))return false;
 for(let i=item.parts.length-1;i>=0;i--)if(item.parts[i]>=1){item.parts[i]-=1;item.minusOne=true;item.minusOneIndex=i;return true}
 return false;
}
function suggestedGradeAdjustment(item){
 if(!item.found||item.invalid||item.att===0||!item.parts.every(Number.isInteger))return null;
 const grade=normalizeGrade(item.student.grade),grades=['A+','A','B+','B','C+','C','D+','D','F'];
 const bounds=[[95,100],[90,94],[85,89],[80,84],[75,79],[70,74],[65,69],[60,64],[0,59]];
 const idx=grades.indexOf(grade);if(idx<0)return null;
 const subtotal=item.parts.reduce((a,b)=>a+b,0),overall=item.att+subtotal;
 if(scoreGrade(overall,item.att)===grade)return null;
 const [lo,hi]=bounds[idx],wanted=Math.max(lo,Math.min(hi,overall)),competency=wanted-item.att;
 if(!Number.isInteger(competency)||competency<0||competency>80)return null;
 if(grade==='F'&&item.att===0)return null;
 return {grade,oldTotal:overall,newTotal:wanted,competency,delta:competency-subtotal};
}
function alignStudentGrade(item){
 const suggestion=suggestedGradeAdjustment(item);
 if(!suggestion)throw Error(item.name+': 확정 학점에 맞춘 0~80점 직무역량 점수를 생성할 수 없거나 이미 일치합니다.');
 if(item.minusOne){item.minusOne=false;item.minusOneIndex=-1}
 item.parts=splitCompetence(suggestion.competency,mapped.fields);
 item.gradeAligned=true;
 item.alignmentChange=item.parts.reduce((a,b)=>a+b,0)-item.target;
}
function syncPointInputs(){
 preview.forEach((item,i)=>{const tr=item.previewTr;if(!tr)return;
 const inputs=[...tr.querySelectorAll('input[type=number]')];
 inputs.forEach((inp,j)=>{if(item.found&&document.activeElement!==inp)inp.value=Number.isFinite(item.parts[j])?item.parts[j]:''});
 const adjustButton=tr.querySelector('.gradeAlignCell button');if(adjustButton){const suggestion=suggestedGradeAdjustment(item);adjustButton.disabled=!suggestion;adjustButton.title=suggestion?'총점 '+suggestion.oldTotal+' → '+suggestion.newTotal+'점 ('+(suggestion.delta>=0?'+':'')+suggestion.delta+'점), 출석 유지':'학점이 이미 일치하거나 조정할 수 없습니다.'}
 const checkbox=tr.querySelector('.minusOneCell input');
 if(checkbox){checkbox.checked=!!item.minusOne;checkbox.disabled=!item.minusOne&&!onePointEligible(item)}
 });
}
function refreshTotals(){
 if(!mapped||!preview.length){el('templateGradeStats').textContent='입력안을 생성하면 출석 포함 최종 합계와 학점을 검증합니다.';el('templateDownload').disabled=true;return}
 let errors=0,found=0,gradeMismatch=0,gradeMatch=0;
 const exception=el('templateGradeException').checked;
 preview.forEach((item,i)=>{
  const tr=item.previewTr;if(!tr)return;
  const points=item.parts||[];
  const subtotal=points.every(Number.isFinite)?points.reduce((a,b)=>a+b,0):NaN;
  const delta=item.found?round2(subtotal-item.target):null;
  const total=item.found?round2(item.att+subtotal):NaN;
  const computed=item.found?scoreGrade(total,item.att):'—';
  const expected=item.found?normalizeGrade(item.student.grade):'—';
  const same=item.found&&computed===expected;
  let problem=!item.found?'학번 불일치':item.invalid?'점수 범위 오류':'';
  if(item.found){
   found++;
   points.forEach((v,j)=>{if(!Number.isInteger(v)||v<0||v>mapped.fields[j].max)problem='정수/항목 배점 오류'});
   if(!Number.isFinite(total)||total<0||total>100)problem=problem||'총점 0~100점 범위 오류';
   if(Number.isFinite(delta)&&delta!==(item.gradeAligned?item.alignmentChange:item.minusOne?-1:0))problem=problem||'직무역량 목표 합계 불일치';
   if(!Number.isFinite(delta))problem=problem||'입력 점수 오류';
   if(item.att===0&&expected!=='F')problem=problem||'출석 0점: F 필수';
   if(same)gradeMatch++;else{
    gradeMismatch++;
    if(!exception)problem=problem||'최종 학점 불일치';
   }
  }
  if(problem)errors++;
  tr.querySelector('.partTotal').textContent=Number.isFinite(subtotal)?subtotal:'입력 오류';
  tr.querySelector('.partDiff').textContent=item.found&&Number.isFinite(delta)?delta:'—';
  tr.querySelector('.overallTotal').textContent=item.found&&Number.isFinite(total)?total:'—';
  tr.querySelector('.computedGrade').textContent=computed;
  tr.querySelector('.gradeMatch').textContent=item.found?(same?'일치':'불일치'):'—';
  tr.querySelector('.gradeMatch').style.color=same?'#21663f':'#b42318';
  tr.querySelector('.partState').textContent=problem||(item.gradeAligned?'정상 (학점 맞춤 '+(item.alignmentChange>=0?'+':'')+item.alignmentChange+'점)':item.minusOne?'정상 (-1점 조정)':item.capped?'정상 (80점 상한 반영)':'정상');
  tr.style.background=problem?'#fff1f0':(!same&&item.found?'#fff8e8':'');
 });
 const matchedIds=preview.filter(p=>p.found).map(p=>p.id);
 const duplicate=matchedIds.length!==new Set(matchedIds).size;
 if(duplicate)errors++;
 const warnings=mapped.mismatch.length;
 const attendanceDiff=mapped.attendanceDiff||[];
 const attendanceConfirmed=el('templateAttendanceConfirm').checked;
 const attendanceBlocking=attendanceDiff.length>0&&!attendanceConfirmed;
 el('templateAttendanceReview').style.display=attendanceDiff.length?'block':'none';
 el('templateAttendanceDiff').textContent=attendanceDiff.map(x=>x.name+' ('+x.id+'): LMS '+x.lms+'점 / 학교 양식 '+x.school+'점 (차이 '+(x.diff>=0?'+':'')+x.diff+'점)').join('\n');
 const cappedCount=preview.filter(x=>x.capped).length;
 const totalInfo='양식 학생 '+preview.length+'명 · 학번 일치 '+found+'명 · 입력 오류 '+errors+'건 · 출석/점수 검토 '+warnings+'건 · 출석 불일치 '+attendanceDiff.length+'명'+(attendanceConfirmed?' (확인 완료)':'')+' · 배점 상한 자동 조정 '+cappedCount+'명 · 소수점 직무역량 목표는 정수 반올림 적용';
 el('templateStats').textContent=totalInfo+(duplicate?' · 학번 중복 발견':'');
 el('templateStats').style.color=errors||warnings||attendanceBlocking?'#a23c16':'#1c6b42';
 const isAbsolute=Number(el('mode').value)===0;
 el('templateGradePolicyHint').textContent=isAbsolute
 ?(el('noA').checked?'절대평가 · B+~D 특수 보정 적용: 원점수와 보정 학점이 다를 수 있습니다.':'절대평가 · 100점 원점수 기준: 원칙적으로 보정 없이 학점 기준과 일치해야 합니다.')
 :'상대평가 · 학점별 인원 비율 적용: 보정 총점·최종 학점이 점수 기준과 다를 수 있으므로 개별 검토가 필요합니다.';
 el('templateGradeStats').textContent='출석+직무역량 총점으로 환산한 학점: 일치 '+gradeMatch+'명 · 불일치 '+gradeMismatch+'명'+(gradeMismatch?(exception?' · 점수/학점 차이 확인됨':' · 개별 점수 또는 성적 기준 확인 필요'):' · 전원 일치');
 el('templateGradeStats').style.color=gradeMismatch?'#b42318':'#226a42';
 el('templateDownload').disabled=errors>0||warnings>0||duplicate||attendanceBlocking;
 syncPointInputs();
}
function fillTemplate(){
 if(!template||!preview.length||!mapped)throw Error('입력안을 먼저 생성하세요.');
 refreshTotals();
 if(el('templateDownload').disabled){const diffs=mapped.attendanceDiff||[];if(diffs.length&&!el('templateAttendanceConfirm').checked)throw Error('출석 점수 차이 '+diffs.length+'명: '+diffs.map(x=>x.name+'('+x.id+') LMS '+x.lms+'점 / 학교 '+x.school+'점').join(' · ')+' — 상단의 출석 점수 차이 확인 체크 후 다운로드하세요.');const bad=preview.filter((item,i)=>{const tr=item.previewTr;return tr?.querySelector('.partState')?.textContent&&!tr.querySelector('.partState').textContent.startsWith('정상')});throw Error('입력안 검증 오류: '+bad.slice(0,8).map(x=>x.name+'('+x.id+')').join(', ')+(mapped.mismatch.length?' · '+mapped.mismatch.slice(0,3).join('; '):'')+'. 학생별 상태를 확인하세요.');}
 // 원본 ArrayBuffer에서 직접 다시 읽어 불필요한 읽기/쓰기 왕복과 서식 손상을 방지합니다.
 const wb=XLSX.read(templateSource,{type:'array',cellStyles:true});
 const ws=wb.Sheets[wb.SheetNames[0]],{h,fields}=mapped;
 const audit=[['학번','이름','출석 점수','직무역량 합계','최종 합산 점수','원래 보정 총점','배점 상한 자동 조정','점수 기준 환산 학점','최종 확정 학점','학점 일치','상대평가 예외 확인','-1점 조정','학점 구간 맞춤 조정점수','LMS 출석','학교 양식 출석','출석 차이 확인','LMS 원래 확정 학점','출석 0점 F 처리'],...preview.filter(row=>row.found).map(row=>{const sum=row.parts.reduce((a,b)=>a+b,0),overall=round2(row.att+sum),computed=scoreGrade(overall,row.att),confirmed=normalizeGrade(row.student.grade);return [row.id,row.name,row.att,sum,overall,row.base,row.capped?'Y':'N',computed,confirmed,computed===confirmed?'일치':'불일치',computed!==confirmed&&el('templateGradeException').checked?'Y':'N',row.minusOne?'Y':'N',row.gradeAligned?row.alignmentChange:0,row.student.attendance,row.att,row.student.attendance!==row.att?(el('templateAttendanceConfirm').checked?'확인 완료':'미확인'):'일치',window.gradeflowGradeCheck.originalGrade(row.student),window.gradeflowGradeCheck.isAttendanceOverride(row.id)?'확인 적용':'해당 없음']})];
 XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(audit),'출석포함 학점 검증');
 XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([['평가 방식',Number(el('mode').value)===0?'절대평가':'상대평가'],['특수 보정',Number(el('mode').value)===0&&el('noA').checked?'B+~D0 보정 적용':'없음'],['학점 차이 검토',el('templateGradeException').checked?'확인':'미확인']]),'평가 방식 및 검증 설정');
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
 const outputName=templateName.replace(/\.xlsx$/i,'')+'_GradeFlow_입력완료.xlsx';
 // 브라우저에서 직접 파일 링크를 만들어 다운로드합니다.
 // 라이브러리의 writeFile 저장 방식이 차단되면 별도 Blob 방식으로 시도합니다.
 const binary=XLSX.write(wb,{type:'array',bookType:'xlsx',cellStyles:true});
 if(!(binary instanceof ArrayBuffer)&&!ArrayBuffer.isView(binary))throw Error('XLSX 파일 생성에 실패했습니다.');
 const blob=new Blob([binary],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
 const url=URL.createObjectURL(blob);
 const anchor=document.createElement('a');
 try{
  anchor.href=url;anchor.download=outputName;anchor.style.display='none';document.body.appendChild(anchor);anchor.click();
 }finally{
  anchor.remove();
  setTimeout(()=>URL.revokeObjectURL(url),60000);
 }
 return outputName;
}
async function receiveTemplate(file){
 if(!file)return;
 if(!/\.xlsx$/i.test(file.name)){info('학교 성적 입력 양식은 XLSX 파일 하나만 선택해 주세요.',true);return}
 try{clearPreview();el('templateSelectedName').textContent='선택된 파일: '+file.name;const buffer=await file.arrayBuffer();loadTemplate(buffer,file.name)}
 catch(e){info('파일 열기 실패: '+e.message,true)}
}
window.gradeflowLoadTemplate=receiveTemplate;
el('templateAnalyze').addEventListener('click',()=>{
 try{if(window.gradeflowGeneral?.active){window.gradeflowGeneral.prepare();return}preview=preparedRows();renderTable();if(mapped.notFound.length)info('학번 불일치: '+mapped.notFound.join(', '),true);else if(mapped.mismatch.length)info('점수 검토: '+mapped.mismatch.slice(0,6).join(' · '),true);else if(mapped.attendanceDiff.length)info('출석 점수 차이 '+mapped.attendanceDiff.length+'명: '+mapped.attendanceDiff.map(x=>x.name+' '+x.lms+'→'+x.school+'점').join(' · ')+' (학교 양식 값 사용 여부를 확인해 주세요.)',true);else info('입력안 작성 완료. 항목별 점수를 수정한 뒤 상태가 모두 정상인지 확인하고 다운로드하세요.')}
 catch(e){clearPreview();info(e.message,true)}
});
el('templateDownload').addEventListener('click',()=>{
 const status=el('templateDownloadStatus');
 status.textContent='엑셀 파일 생성 중입니다.';status.style.color='#365b85';
 try{
  const outName=window.gradeflowGeneral?.active?window.gradeflowGeneral.download():fillTemplate();
  status.textContent='다운로드 요청 완료: '+outName+' · 브라우저 다운로드 목록을 확인하세요.';
  status.style.color='#21663f';
  info('다운로드 파일 생성 완료. 실제 학점·평가 점수·출석을 확인하세요.');
 }catch(e){
  status.textContent='다운로드 실패: '+(e?.message||String(e));
  status.style.color='#b42318';
  info('다운로드 실패: '+(e?.message||String(e)),true);
  console.error('GradeFlow school-template export:',e);
 }
});
el('calc').addEventListener('click',()=>{if(template&&templateRows.length){try{initializeTemplateType();info('성적 산출 결과가 변경되어 입력안을 초기화했습니다. 3번 파일은 유지됩니다. [입력안 생성·확인]을 클릭하세요.')}catch(e){info('양식 다시 확인 필요: '+e.message,true)}}else clearPreview('성적 산출 결과가 변경되었습니다. 3번 양식을 업로드해 주세요.')});
el('file').addEventListener('change',()=>{if(template&&templateRows.length){try{initializeTemplateType()}catch(e){info('양식 다시 확인 필요: '+e.message,true)}}else clearPreview('LMS 성적 파일이 바뀌었습니다. 성적 산출 후 양식 입력안을 다시 생성하세요.')});
el('skillFields').addEventListener('input',()=>clearPreview('직무역량 항목이 변경되었습니다. 입력안을 다시 생성하세요.'));
el('applySkillCount').addEventListener('click',()=>clearPreview('배점 구성을 변경했습니다. 입력안을 다시 생성하세요.'));
el('skillReset').addEventListener('click',()=>clearPreview('배점 구성을 초기화했습니다. 입력안을 다시 생성하세요.'));
el('templateBasis').addEventListener('change',()=>{if(!window.gradeflowGeneral?.active)clearPreview('기준 점수를 변경했습니다. 입력안을 다시 생성하세요.')});
el('templateTypeMode').addEventListener('change',()=>{if(template&&templateRows.length){try{initializeTemplateType()}catch(e){window.gradeflowGeneral?.reset();el('templateDownload').disabled=true;el('templateTypeUploadStatus').textContent='선택 오류: '+e.message;info('선택한 양식 유형이 일치하지 않습니다: '+e.message,true)}}else el('templateTypeUploadStatus').textContent='선택한 유형으로 3번 XLSX 파일을 업로드하세요.'});
el('templateGradeException').addEventListener('change',refreshTotals);
window.gradeflowCompetency={get records(){return preview},invalidateForGradeChange(){if(!window.gradeflowGeneral?.active&&preview.length){preview=[];mapped=null;el('templatePreview').replaceChildren();el('templatePreviewHead').replaceChildren();el('templateDownload').disabled=true;info('출석 0점 F 처리 확인이 변경되었습니다. [입력안 생성 · 확인]을 다시 눌러주세요.')}}};
el('templateAttendanceConfirm').addEventListener('change',refreshTotals);
})();