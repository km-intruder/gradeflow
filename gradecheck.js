'use strict';
(function(){
 const $=id=>document.getElementById(id);
 let finalGrades=new Map(),finalRows=[],compared=[],fileName='';
 const norm=v=>String(v??'').replace(/\s/g,'').trim();
 const canon=v=>{let s=norm(v).toUpperCase();if(s==='A0')s='A';if(s==='B0')s='B';if(s==='C0')s='C';if(s==='D0')s='D';return s};
 const allowed=new Set(['A+','A','B+','B','C+','C','D+','D','F']);
 const headerRowIndex=matrix=>matrix.findIndex(row=>{let h=row.map(norm);return h.includes('학번')&&h.includes('최종성적')});
 const expected=(student)=>canon(student.grade);
 function message(msg,error=false){$('finalGradeMsg').textContent=msg;$('finalGradeMsg').style.color=error?'#b42318':'#226a42'}
 function clear(){compared=[];$('finalGradeHead').replaceChildren();$('finalGradeRows').replaceChildren();$('finalGradeStats').textContent='';}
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
    const calculated=expected(st),final=canon(item.grade);
    const row={id:st.id,name:st.name,calculated,final,same:calculated===final,officialName:item.name,attendance:st.attendance};
    compared.push(row);(row.same?matches:mismatch).push(row);
  }
  for(const item of finalGrades.values())if(!used.has(item.id))calculatedMissing.push(item);
  const head=$('finalGradeHead').insertRow();
  for(const label of ['학번','이름','GradeFlow 학점','LMS 최종 성적(I열)','판정']){const th=document.createElement('th');th.textContent=label;head.append(th)}
  for(const st of compared){
    const row=$('finalGradeRows').insertRow();
    for(const text of [st.id,st.name,st.calculated,st.final,st.same?'일치':'불일치'])row.insertCell().textContent=text;
    if(!st.same)row.style.background='#fff0ee';
  }
  $('finalGradeStats').textContent='학번 일치 '+compared.length+'명 / LMS 확정 '+finalGrades.size+'명 · 학점 일치 '+matches.length+'명 · 불일치 '+mismatch.length+'명 · 누락 '+(officialMissing.length+calculatedMissing.length)+'명';
  if(officialMissing.length||calculatedMissing.length)message('학번이 누락된 학생이 있습니다. 최종 양식 생성 전에 파일을 확인하세요.',true);
  else if(mismatch.length)message('학점 불일치 '+mismatch.length+'명: 입력 양식 다운로드 전에 최종 성적을 우선 적용할지 명시적으로 선택하세요.',true);
  else message('모든 학생의 학점이 LMS 최종 성적과 일치합니다.');
 }
 function assertVerified(){
  if(!finalGrades.size)throw Error('1단계에서 LMS 최종성적 파일을 추가해 학점을 확인해 주세요.');
  refresh();
  if(compared.length!==result.length||compared.length!==finalGrades.size)throw Error('학번이 일치하지 않는 학생이 있습니다. LMS 최종성적 파일을 확인하세요.');
  const mismatches=compared.filter(x=>!x.same);
  if(mismatches.length&&!$('officialPriority').checked)throw Error('LMS 최종 성적과 '+mismatches.length+'명의 학점이 다릅니다. 학점 비교 후 [확정 학점 우선 사용]을 선택해야 내보낼 수 있습니다.');
  const invalid=compared.filter(x=>x.attendance===0&&x.final!=='F');
  if(invalid.length)throw Error('출석 0점인데 확정 학점이 F가 아닌 학생 '+invalid.length+'명이 있습니다. 원본 자료를 확인하세요.');
  return true;
 }
 function resolvedGrade(st){return $('officialPriority').checked?finalGrades.get(norm(st.id))?.grade??st.grade:st.grade}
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
    const entries=new Map();
    for(const row of matrix.slice(idx+1)){
       const id=norm(row[ci]);if(!id)continue;
       const grade=canon(row[cg]);
       if(!allowed.has(grade))throw Error('학번 '+id+': 최종 성적이 비었거나 허용되지 않는 값 ('+row[cg]+')입니다.');
       if(entries.has(id))throw Error('중복 학번: '+id);
       entries.set(id,{id,name:String(row[cn]??''),grade});
    }
    if(!entries.size)throw Error('최종 성적이 입력된 학생을 찾지 못했습니다.');
    finalGrades=entries;fileName=file.name;$('finalGradeFilename').textContent='선택한 파일: '+file.name;
    refresh();
  }catch(e){finalGrades=new Map();clear();message('최종 성적 파일 분석 실패: '+e.message,true)}
 }
 $('finalGradeFile').addEventListener('change',e=>receive(e.target.files?.[0]));
 const zone=$('finalGradeDropzone');
 zone.addEventListener('click',()=> $('finalGradeFile').click());
 zone.addEventListener('keydown',e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();$('finalGradeFile').click()}});
 for(const name of ['dragenter','dragover'])zone.addEventListener(name,e=>{e.preventDefault();e.stopPropagation();zone.style.background='#dcecff';zone.style.borderColor='#174c91'});
 for(const name of ['dragleave','drop'])zone.addEventListener(name,e=>{e.preventDefault();e.stopPropagation();zone.style.background='#f5f9ff';zone.style.borderColor='#87a4cf'});
 zone.addEventListener('drop',e=>{e.preventDefault();e.stopPropagation();if(e.dataTransfer?.files?.length!==1){message('최종 성적 XLSX 파일 하나만 넣어 주세요.',true);return}receive(e.dataTransfer.files[0])});
 $('officialPriority').addEventListener('change',refresh);
 $('calc').addEventListener('click',()=>queueMicrotask(refresh));
 $('file').addEventListener('change',()=>{clear();message('원점수 파일이 변경되었습니다. 성적을 다시 산출해 비교해 주세요.')});
 const observer=new MutationObserver(()=>{if(result.length&&finalGrades.size&&compared.length!==result.length)refresh()});
 observer.observe($('summary'),{childList:true,subtree:true});
 window.gradeflowGradeCheck={assertVerified,resolvedGrade,refresh,get hasFile(){return finalGrades.size>0}};
 refresh();
})();