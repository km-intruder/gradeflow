'use strict';
(function(){
 const $=id=>document.getElementById(id);
 let finalGrades=new Map(),finalRows=[],compared=[],fileName='',lastOfficialMode=null;
 const attendanceFOverrides=new Set();
 const norm=v=>String(v??'').replace(/\s/g,'').trim();
 const canon=v=>{let s=norm(v).toUpperCase();if(s==='A0')s='A';if(s==='B0')s='B';if(s==='C0')s='C';if(s==='D0')s='D';return s};
 const allowed=new Set(['A+','A','B+','B','C+','C','D+','D','F']);
 const headerRowIndex=matrix=>matrix.findIndex(row=>{let h=row.map(norm);return h.includes('학번')&&h.includes('최종성적')});
 const expected=(student)=>canon(student.grade);
 function message(msg,error=false){$('finalGradeMsg').textContent=msg;$('finalGradeMsg').style.color=error?'#b42318':'#226a42'}
 function clear(){compared=[];$('finalGradeHead').replaceChildren();$('finalGradeRows').replaceChildren();$('finalGradeStats').textContent='';$('attendanceFPanel').style.display='none';$('attendanceFNames').textContent='';}
 function refresh(){
  clear();
  if(!finalGrades.size){message('LMS 최종성적 파일을 추가하면, 성적 산출 후 확정 학점과 비교합니다.');return}
  if(!result.length){message('최종성적 파일 '+fileName+'을 읽었습니다. 이제 성적 산출을 클릭해 학점을 비교하세요.');return}
  const officialMissing=[],calculatedMissing=[],mismatch=[],matches=[];
  const used=new Set();
  for(const st of result){
    const item=finalGrades.get(norm(st.id));
    if(!item){officialMissing.push(st);continue}
    used.add(norm(st.id));
    const calculated=expected(st),final=attendanceFOverrides.has(norm(st.id))?'F':canon(item.grade);
    const row={id:st.id,name:st.name,calculated,final,same:calculated===final,officialName:item.name,attendance:st.attendance};
    compared.push(row);(row.same?matches:mismatch).push(row);
  }
  for(const item of finalGrades.values())if(!used.has(item.id))calculatedMissing.push(item);
  const head=$('finalGradeHead').insertRow();
  for(const label of ['학번','이름','GradeFlow 학점','LMS 최종 성적(I열)','적용 학점','출석 0점 F 처리','판정']){const th=document.createElement('th');th.textContent=label;head.append(th)}
  for(const st of compared){
    const row=$('finalGradeRows').insertRow();
    const original=finalGrades.get(norm(st.id))?.grade??'';
    for(const value of [st.id,st.name,st.calculated,original,st.final])row.insertCell().textContent=value;
    const zeroCell=row.insertCell();
    if(st.attendance===0&&canon(original)!=='F'){
      const box=document.createElement('input');box.type='checkbox';box.checked=attendanceFOverrides.has(norm(st.id));
      box.setAttribute('aria-label',st.name+' 출석 0점 F 적용');
      box.addEventListener('change',()=>{
       if(box.checked)attendanceFOverrides.add(norm(st.id));else attendanceFOverrides.delete(norm(st.id));
       refresh();
       window.gradeflowGeneral?.invalidateForGradeChange?.();
       window.gradeflowCompetency?.invalidateForGradeChange?.();
      });
      zeroCell.append(box);
      zeroCell.append(document.createTextNode(' F로 처리'));
    }else zeroCell.textContent=st.attendance===0?'F 유지':'—';
    row.insertCell().textContent=st.attendance===0&&original!=='F'&&!attendanceFOverrides.has(norm(st.id))?'F 적용 확인 필요':st.same?'일치':'불일치';
    if(st.attendance===0&&original!=='F'&&!attendanceFOverrides.has(norm(st.id)))row.style.background='#fff1e8';
    else if(!st.same)row.style.background='#fff0ee';
  }
  const candidates=compared.filter(x=>x.attendance===0&&canon(finalGrades.get(norm(x.id))?.grade)!=='F');
  const pending=candidates.filter(x=>!attendanceFOverrides.has(norm(x.id)));
  const zeroChanges=candidates.length-pending.length,zeroPending=pending.length;
  const panel=$('attendanceFPanel');
  panel.style.display=candidates.length?'block':'none';
  $('attendanceFNames').textContent=candidates.map((x,i)=>{
   const original=canon(finalGrades.get(norm(x.id))?.grade);
   return (i+1)+'. '+x.name+' ('+x.id+') · LMS 확정 '+original+' → F · '+(attendanceFOverrides.has(norm(x.id))?'F 처리 확인 완료':'F 처리 미확인');
  }).join('\n');
  $('attendanceFBulkApply').disabled=!pending.length;
  $('attendanceFBulkApply').textContent=pending.length?'미확인 '+pending.length+'명 모두 F로 처리':'F 처리 확인 완료 ('+candidates.length+'명)';
  $('finalGradeStats').textContent='학번 일치 '+compared.length+'명 / LMS 확정 '+finalGrades.size+'명 · 학점 일치 '+matches.length+'명 · 불일치 '+mismatch.length+'명 · 누락 '+(officialMissing.length+calculatedMissing.length)+'명 · 출석 0점 F 확인 '+zeroChanges+'명 · F 적용 미확인 '+zeroPending+'명';
  if(zeroPending)message('출석 0점인데 LMS 확정 학점이 F가 아닌 학생 '+zeroPending+'명의 [F로 처리] 체크가 필요합니다.',true);
  else if(officialMissing.length||calculatedMissing.length)message('학번이 누락된 학생이 있습니다. 최종 양식 생성 전에 파일을 확인하세요.',true);
  else if(mismatch.length)message('학점 불일치 '+mismatch.length+'명: 입력 양식 다운로드 전에 최종 성적을 우선 적용할지 명시적으로 선택하세요.',true);
  else message('모든 학생의 학점이 LMS 최종 성적과 일치합니다.');
  window.gradeflowReview?.update();
 }
 function assertVerified(){
  if(!finalGrades.size)throw Error('1단계에서 LMS 최종성적 파일을 추가해 학점을 확인해 주세요.');
  refresh();
  if(compared.length!==result.length||compared.length!==finalGrades.size)throw Error('학번이 일치하지 않는 학생이 있습니다. LMS 최종성적 파일을 확인하세요.');
  const mismatches=compared.filter(x=>!x.same&&!(x.attendance===0&&attendanceFOverrides.has(norm(x.id))));
  if(mismatches.length&&!$('officialPriority').checked){const manualAccepted=$('confirmManual')?.checked&&mismatches.every(x=>{const st=result.find(s=>norm(s.id)===norm(x.id));return st&&st.grade!==st.baseGrade});if(!manualAccepted)throw Error('LMS 최종 성적과 '+mismatches.length+'명의 학점이 다릅니다. [확정 학점 우선 사용] 또는 모든 불일치 학생의 수동 수정 확인이 필요합니다.');}
  const invalid=compared.filter(x=>x.attendance===0&&x.final!=='F');
  if(invalid.length)throw Error('출석 0점 학생 '+invalid.length+'명의 F 처리 확인이 필요합니다. 3번 위쪽의 [출석 0점 · F 처리 대상 학생] 목록에서 이름·학번을 확인하고 [모두 F로 처리] 버튼을 누르거나 개별 체크해 주세요.');
  return true;
 }
 function resolvedGrade(st){if(st.attendance===0&&attendanceFOverrides.has(norm(st.id)))return 'F';if($('officialPriority').checked){const official=finalGrades.get(norm(st.id));if(official)return official.grade;}if(st.grade!==st.baseGrade&&$('confirmManual')?.checked)return st.grade;return st.grade}
 async function receive(file){
  if(!file)return;
  if(!/\.xlsx$/i.test(file.name)){message('XLSX 파일만 선택해 주세요.',true);return}
  try{
    const workbook=XLSX.read(await file.arrayBuffer(),{type:'array'});
    const ws=workbook.Sheets[workbook.SheetNames[0]];
    const matrix=XLSX.utils.sheet_to_json(ws,{header:1,defval:'',blankrows:true});
    const idx=headerRowIndex(matrix);if(idx<0)throw Error('학번과 최종 성적 열이 있는 제목 행을 찾지 못했습니다.');
    const h=matrix[idx].map(norm),ci=h.indexOf('학번'),cn=h.indexOf('이름'),cg=h.indexOf('최종성적');
    if(cg<0||ci<0)throw Error('학번 / 최종 성적 열이 필요합니다.');
    const gradingFlag=norm(matrix[0]?.[2]);
    const officialMode=gradingFlag.includes('절대평가')?'0':gradingFlag.includes('상대평가')?null:null;
    const entries=new Map();
    for(const row of matrix.slice(idx+1)){
       const id=norm(row[ci]);if(!id)continue;
       const grade=canon(row[cg]);
       if(!allowed.has(grade))throw Error('학번 '+id+': 최종 성적이 비었거나 허용되지 않는 값 ('+row[cg]+')입니다.');
       if(entries.has(id))throw Error('중복 학번: '+id);
       entries.set(id,{id,name:String(row[cn]??''),grade});
    }
    if(!entries.size)throw Error('최종 성적이 입력된 학생을 찾지 못했습니다.');
    attendanceFOverrides.clear();finalGrades=entries;lastOfficialMode=officialMode;fileName=file.name;if(officialMode==='0')$('officialPriority').checked=true;$('finalGradeFilename').textContent='선택한 파일: '+file.name;
    if(officialMode!==null&&$('mode').value!==officialMode){$('mode').value=officialMode;defaults();message('LMS 최종 성적 파일에 절대평가로 표기되어 있어 평가 방식을 자동 변경했습니다. 성적 산출을 다시 실행하세요.');}
    if(officialMode!==null)$('gradingModeDescription').textContent='LMS 최종 성적 파일에서 절대평가 확인: 학점 비율 제한 없이 원점수를 평가합니다.';
    refresh();
  }catch(e){finalGrades=new Map();attendanceFOverrides.clear();lastOfficialMode=null;clear();message('최종 성적 파일 분석 실패: '+e.message,true)}
 }
 $('attendanceFBulkApply').addEventListener('click',()=>{
  const candidates=compared.filter(x=>x.attendance===0&&canon(finalGrades.get(norm(x.id))?.grade)!=='F'&&!attendanceFOverrides.has(norm(x.id)));
  if(!candidates.length)return;
  for(const st of candidates)attendanceFOverrides.add(norm(st.id));
  $('attendanceFActionStatus').textContent='출석 0점 학생 '+candidates.length+'명 F 처리 확인 완료. 원본 LMS 확정 성적 파일은 변경되지 않습니다.';
  refresh();
  window.gradeflowGeneral?.invalidateForGradeChange?.();
  window.gradeflowCompetency?.invalidateForGradeChange?.();
 });
 window.gradeflowLoadFinalGrade=receive;
 $('officialPriority').addEventListener('change',refresh);
 $('calc').addEventListener('click',()=>queueMicrotask(refresh));
 $('file').addEventListener('change',()=>{clear();message('원점수 파일이 변경되었습니다. 성적을 다시 산출해 비교해 주세요.')});
 const observer=new MutationObserver(()=>{if(result.length&&finalGrades.size&&compared.length!==result.length)refresh()});
 observer.observe($('summary'),{childList:true,subtree:true});
 window.gradeflowGradeCheck={assertVerified,resolvedGrade,refresh,get attendanceFOverrides(){return new Set(attendanceFOverrides)},originalGrade(st){return finalGrades.get(norm(st.id))?.grade??''},isAttendanceOverride(id){return attendanceFOverrides.has(norm(id))},get hasFile(){return finalGrades.size>0},get gradingMode(){return finalGrades.size&&typeof lastOfficialMode==='string'?lastOfficialMode:null}};
 refresh();
})();