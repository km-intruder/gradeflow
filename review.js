'use strict';
(function(){
const $=id=>document.getElementById(id);
const isA=g=>g==='A+'||g==='A0';
function snapshot(){return result.map(x=>{const effective=window.gradeflowGradeCheck?.resolvedGrade(x)??x.grade;const manual=x.grade!==x.baseGrade;return {id:x.id,name:x.name,raw:x.raw,rank:x.rank,before:x.baseGrade,after:effective,manual,reason:manual?'학점 수동 수정':'LMS 확정 성적 적용'}}).filter(x=>x.after!==x.before)}
function capInfo(){const limit=Number($('mode').value),denominator=$('include').checked?result.length:result.filter(s=>!s.forced).length,max=limit?Math.floor(denominator*limit/100):null,assigned=result.filter(s=>isA(window.gradeflowGradeCheck?.resolvedGrade(s)??s.grade)).length;return {limit,denominator,max,assigned,over:limit>0&&assigned>max}}
function update(){const box=$('capStatus'),warning=$('editWarning'),changes=$('changedStudents');if(!result.length){box.textContent='성적 산출 후 A등급 상한과 현재 인원을 표시합니다.';warning.textContent='';changes.textContent='';$('downloadChanges').disabled=true;return}
const c=capInfo(),list=snapshot();
$('summary').textContent=G.map(g=>g+': '+result.filter(x=>x.grade===g).length+'명').join(' · ');
box.textContent=c.limit?'A등급 상한 '+c.limit+'% · 기준 '+c.denominator+'명 · 허용 '+c.max+'명 · 현재 A+/A '+c.assigned+'명'+(c.over?' → '+(c.assigned-c.max)+'명 초과':' → 상한 이내'):'원점수 평가: A등급 상대평가 상한 미적용';
box.style.color=c.over?'#b42318':'#236a42';
warning.textContent=c.over?'주의: A등급 상한을 '+(c.assigned-c.max)+'명 초과했습니다. 학교 규정을 확인하고 필요할 경우 [상한 초과 예외 허용]을 체크하세요.':'';
changes.textContent=list.length?'학점 변경 '+list.length+'명 · 학생 안내 대상: '+list.map(s=>s.name+'('+s.id+') '+s.before+' → '+s.after).join(' / '):'학점이 수정된 학생은 없습니다.';
$('downloadChanges').disabled=!list.length;
$('download').disabled=(c.over&&!$('capException').checked)||(result.some(x=>x.grade!==x.baseGrade)&&!$('confirmManual').checked);
}
function changeGrade(row,newGrade){const st=result.find(s=>s.row===row);if(!st||!$('editGrades').checked)return;if(st.forced||st.attendance===0){$('editWarning').textContent='확정 F 학생의 학점을 변경할 수 없습니다.';render();return}if(!G.includes(newGrade))return;st.grade=newGrade;render();update();window.gradeflowGradeCheck?.refresh()}
function reset(){$('editGrades').checked=false;$('capException').checked=false;$('confirmManual').checked=false;update()}
function assertAllowed(){if(!result.length)throw Error('성적을 먼저 산출하세요.');if(result.some(x=>x.grade!==x.baseGrade)&&!$('confirmManual').checked)throw Error('수동 수정 학점 확인 후 확정을 체크해 주세요.');const c=capInfo();if(c.over&&!$('capException').checked)throw Error('A등급 상한 '+c.max+'명을 '+(c.assigned-c.max)+'명 초과했습니다. 학점을 수정하거나 예외 허용을 선택해 주세요.');if(result.some(x=>x.attendance===0&&x.grade!=='F'))throw Error('출석 0점은 F여야 합니다.');return true}
function appendChangeSheet(book){const rows=[['학번','이름','석차','원점수','산출 학점','수정 학점','변경 사유','안내 대상'],...snapshot().map(x=>[x.id,x.name,x.rank,x.raw,x.before,x.after,x.reason,'Y'])];XLSX.utils.book_append_sheet(book,XLSX.utils.aoa_to_sheet(rows),'학점 변경 안내대상')}
$('editGrades').addEventListener('change',()=>{render();update()});
$('capException').addEventListener('change',update);
$('confirmManual').addEventListener('change',update);
$('officialPriority').addEventListener('change',update);
$('include').addEventListener('change',()=>queueMicrotask(update));
$('mode').addEventListener('change',()=>queueMicrotask(update));
$('downloadChanges').addEventListener('click',()=>{const changed=snapshot();if(!changed.length)return;const wb=XLSX.utils.book_new(),rows=[['학번','성명','석차','원점수','기존 학점','변경 학점','학생 안내 필요'],...changed.map(x=>[x.id,x.name,x.rank,x.raw,x.before,x.after,'Y'])];XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(rows),'학점 변경 및 안내');XLSX.writeFile(wb,(filename||'성적').replace(/\.xlsx$/i,'')+'_학점변경_안내대상.xlsx')});
window.gradeflowReview={reset,update,changeGrade,snapshot,assertAllowed,appendChangeSheet,capInfo};
update();
})();