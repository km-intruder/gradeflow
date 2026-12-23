'use strict';
(function(){
 const $=id=>document.getElementById(id);
 const norm=v=>String(v??'').replace(/\s|\u00a0/g,'').trim();
 const num=v=>v===''||v===null||v===undefined?NaN:Number(v);
 const r2=n=>Math.round((n+Number.EPSILON)*100)/100;
 const grades=['A+','A','B+','B','C+','C','D+','D','F'],cuts=[95,90,85,80,75,70,65,60,0];
 const grade=(score,attendance)=>attendance===0?'F':grades[cuts.findIndex(x=>score>=x)]||'오류';
 let state=null;
 function isGeneral(rows){const h=(rows[1]||[]).map(norm);return h.includes('학번')&&h.includes('이름')&&h.some(v=>/^중간\(?40\)?$/.test(v))&&h.some(v=>/^기말\(?40\)?$/.test(v))&&!rows[0]?.some(v=>norm(v).startsWith('직무역량평가'))}
 function reset(){
  state=null;$('generalOptions').style.display='none';$('generalBulkAdjustment').style.display='none';$('generalBulkResult').textContent='';$('generalAdjustmentStatus').textContent='';$('generalGradeSummary').textContent='';$('generalEditConfirm').checked=false;$('templateTypeStatus').textContent='';
 }
 function load(wb,source,rows,name){
  reset();
  const h=(rows[1]||[]).map(norm);
  const idx={id:h.indexOf('학번'),name:h.indexOf('이름'),mid:h.findIndex(v=>/^중간\(?40\)?$/.test(v)),fin:h.findIndex(v=>/^기말\(?40\)?$/.test(v))};
  if(Object.values(idx).some(v=>v<0))throw Error('일반 양식의 학번·이름·중간(40)·기말(40) 열을 찾지 못했습니다.');
  state={source,rows,name,idx,records:[],issues:[]};
  $('generalBulkAdjustment').style.display='block';
  $('generalOptions').style.display='block';
  $('templateTypeStatus').textContent='자동 구분: 일반 성적 입력 양식 · 중간 40점 / 기말 40점';
  $('templateBasis').closest('label').style.display='none';
  $('templateGradeException').closest('label').style.display='none';
  $('templateGradePolicyHint').textContent='';
  $('templateStats').textContent='';
  $('templateGradeStats').textContent='';
  $('templatePreview').replaceChildren();$('templatePreviewHead').replaceChildren();
  $('templateDownload').disabled=true;
  $('templateMessage').textContent='일반 성적 양식 인식 완료: '+rows.slice(2).filter(r=>norm(r[idx.id])).length+'명. [입력안 생성 · 확인]을 누르세요.';
 }
 function sourceColumns(){
  const h=(data[0]||[]).map(norm),id=h.indexOf('학번');
  // Course-specific labels are supported. Exclude attendance and overall course totals.
  const candidates=h.map((text,index)=>({text,index})).filter(x=>x.text.includes('실점수')&&!/출석|강좌합계|총점/.test(x.text));
  const midCandidate=candidates.find(x=>/중간고사|중간평가|중간시험/.test(x.text))
   ||candidates.find(x=>/상담/.test(x.text));
  const finCandidate=candidates.find(x=>/기말고사|기말평가|기말시험/.test(x.text))
   ||candidates.find(x=>/퀴즈/.test(x.text));
  if(id<0||!midCandidate||!finCandidate||midCandidate.index===finCandidate.index)
   throw Error('LMS 평가 항목을 매칭하지 못했습니다. 중간고사/상담, 기말고사/퀴즈에 해당하는 실점수 열을 확인하세요.');
  function sourceMaximum(col,fallback){
   const title=col.text;
   const maxMatch=title.match(/(\d+(?:\.\d+)?)점만점/);
   if(maxMatch)return Number(maxMatch[1]);
   // 상담의 일정표기 (12.10)는 평가 배점이 아닙니다.
   if(/상담/.test(title))return 20;
   if(/퀴즈/.test(title))return 60;
   return fallback;
  }
  return {id,mid:midCandidate.index,fin:finCandidate.index,
   midLabel:String(data[0][midCandidate.index]),finLabel:String(data[0][finCandidate.index]),
   midMax:sourceMaximum(midCandidate,40),finMax:sourceMaximum(finCandidate,40)};
 }
 const gradeBounds={'A+':[95,100],'A':[90,94.99],'B+':[85,89.99],'B':[80,84.99],'C+':[75,79.99],'C':[70,74.99],'D+':[65,69.99],'D':[60,64.99],'F':[0,59.99]};
 function normalizeGrade(value){return String(value??'').trim().toUpperCase().replace(/0$/,'')}
 function integerSpread(mid,fin,difference){
  let m=Math.round(mid),f=Math.round(fin);
  const delta=Math.round(difference);
  let remaining=Math.abs(delta),sign=Math.sign(delta);
  let midShare=Math.floor(remaining/2),finShare=remaining-midShare;
  const capMid=sign>0?40-m:m,capFin=sign>0?40-f:f;
  let takeMid=Math.min(midShare,capMid),takeFin=Math.min(finShare,capFin);
  remaining-=takeMid+takeFin;
  // Reallocate any overflow to the other assessment without exceeding 40 points.
  const extraMid=Math.min(remaining,capMid-takeMid);takeMid+=extraMid;remaining-=extraMid;
  const extraFin=Math.min(remaining,capFin-takeFin);takeFin+=extraFin;remaining-=extraFin;
  if(remaining!==0)return null;
  return {mid:m+sign*takeMid,fin:f+sign*takeFin,midDelta:sign*takeMid,finDelta:sign*takeFin};
 }
 function propose(st){
  const target=normalizeGrade(st.official),bounds=gradeBounds[target];
  if(!bounds)return {error:'확정 학점 '+target+'을 해석할 수 없습니다.'};
  const original=r2(st.attendance+st.sourceMid+st.sourceFin),before=grade(original,st.attendance);
  if(before===target&&Number.isInteger(st.sourceMid)&&Number.isInteger(st.sourceFin))
   return {original,proposed:original,mid:st.sourceMid,fin:st.sourceFin,delta:0,before,after:before,changed:false};
  if(st.attendance===0){
   if(target!=='F')return {error:'출석 0점이므로 F 외의 학점을 적용할 수 없습니다.'};
   return {original,proposed:original,mid:st.sourceMid,fin:st.sourceFin,delta:0,before,after:'F',changed:false};
  }
  const min=Math.max(0,Math.ceil(bounds[0]-st.attendance-1e-9));
  const max=Math.min(80,Math.floor(bounds[1]-st.attendance+1e-9));
  if(min>max)return {error:'출석 '+st.attendance+'점과 중간·기말 각 40점 배점으로 '+target+' 학점을 맞출 수 없습니다.'};
  const current=st.sourceMid+st.sourceFin,rounded=Math.round(current);
  const needed=Math.min(max,Math.max(min,rounded));
  const divided=integerSpread(st.sourceMid,st.sourceFin,needed-rounded);
  if(!divided)return {error:'중간·기말 정수 점수 배분이 불가능합니다.'};
  const proposed=r2(st.attendance+divided.mid+divided.fin),after=grade(proposed,st.attendance);
  if(after!==target)return {error:'확정 학점 '+target+'을 위한 정수 조정 결과가 일치하지 않습니다.'};
  return {original,proposed,...divided,delta:r2(proposed-original),before,after,changed:divided.mid!==st.sourceMid||divided.fin!==st.sourceFin};
 }
 function prepare(){
  if(!state)throw Error('일반 성적 입력 양식을 업로드해 주세요.');
  if(!result.length)throw Error('LMS 원점수 파일을 업로드하고 [성적 산출]을 실행해 주세요.');
  window.gradeflowGradeCheck?.assertVerified();
  window.gradeflowReview?.assertAllowed();
  const cols=sourceColumns(),rawLookup=new Map(),stuLookup=new Map(result.map(x=>[norm(x.id),x]));
  for(const row of data.slice(1))if(norm(row[cols.id]))rawLookup.set(norm(row[cols.id]),row);
  const records=[],issues=[];
  for(let ri=2;ri<state.rows.length;ri++){
   const sourceRow=state.rows[ri]||[],id=norm(sourceRow[state.idx.id]);if(!id)continue;
   const name=String(sourceRow[state.idx.name]??''),raw=rawLookup.get(id),st=stuLookup.get(id);
   if(!raw||!st){issues.push(name+'('+id+'): LMS 원점수 학번 불일치');continue}
   // LMS uses '-' for an unattempted exam. Treat it as 0 points, not a missing student.
   const examPoint=v=>(v==='-'||v==='–'||v==='—'||v===''||v===null||v===undefined)?0:num(v);
   const midRaw=examPoint(raw[cols.mid]),finRaw=examPoint(raw[cols.fin]);
   if(!Number.isFinite(midRaw)||!Number.isFinite(finRaw)||midRaw<0||finRaw<0||midRaw>cols.midMax||finRaw>cols.finMax){issues.push(name+'('+id+'): LMS 원본 평가 배점 초과 또는 숫자 오류');continue}
   // Convert to the school's middle/final 40-point format; round once to integer.
   const mid=Math.round(midRaw*40/cols.midMax),fin=Math.round(finRaw*40/cols.finMax);
   if(!Number.isFinite(mid)||!Number.isFinite(fin)||mid<0||fin<0||mid>40||fin>40){issues.push(name+'('+id+'): 중간·기말 점수 유효 범위(각 0~40) 오류');continue}
   const officialGrade=window.gradeflowGradeCheck.resolvedGrade(st);
   const record={ri,id,name,mid,fin,sourceMid:mid,sourceFin:fin,midRaw,finRaw,attendance:st.attendance,raw:st.raw,official:officialGrade,student:st,autoProposed:false,proposal:null};
   if($('officialPriority').checked){
    const p=propose(record);record.proposal=p;
    if(p.error)issues.push(name+'('+id+'): '+p.error);
   }
   records.push(record);
  }
  if(!records.length)throw Error('일반 성적 양식과 LMS 원점수에서 일치하는 학생이 없습니다.');
  state.records=records;state.issues=issues;state.columns=cols;
  $('generalAdjustmentStatus').textContent='평가항목 매핑: '+cols.midLabel+' ('+cols.midMax+'점 → 중간 40점) / '+cols.finLabel+' ('+cols.finMax+'점 → 기말 40점). 정수 반올림, 최종 학점은 ② LMS 확정 성적 I열 기준.';
  const header=$('templatePreviewHead');header.replaceChildren();const th=header.insertRow();
  for(const label of ['학번','이름','LMS 출석','원본 상담/중간','원본 퀴즈/기말','중간 환산(40)','기말 환산(40)','중간 입력(40)','기말 입력(40)','출석 포함 합계','환산 원본 합계','점수 차이','LMS 최종 학점','점수 기준 학점','검토']){const el=document.createElement('th');el.textContent=label;th.append(el)}
  const body=$('templatePreview');body.replaceChildren();
  records.forEach((item,i)=>{
   const row=body.insertRow();row.dataset.originalIndex=i;item.previewTr=row;const put=v=>row.insertCell().textContent=v;
   put(item.id);put(item.name);put(item.attendance);put(item.midRaw);put(item.finRaw);put(item.sourceMid);put(item.sourceFin);
   for(const key of ['mid','fin']){
    const inp=document.createElement('input');inp.type='number';inp.min='0';inp.max='40';inp.step='1';inp.style.width='76px';inp.value=item[key];inp.setAttribute('aria-label',item.name+' '+(key==='mid'?'중간':'기말'));inp.addEventListener('input',()=>{item[key]=inp.value===''?NaN:Number(inp.value);item.autoProposed=false;refresh()});row.insertCell().append(inp);
   }
   for(const key of ['sum','raw','delta','official','calculated','status'])row.insertCell().className='general-'+key;
  });
  $('generalEditConfirm').checked=false;
  $('generalBulkResult').textContent='2번 LMS I열 최종 학점을 기준으로 점수를 비교합니다. 원본 점수는 유지되며, 아래 버튼을 눌러야 중간·기말 점수 조정안이 반영됩니다.';
  refresh();window.gradeflowSortPreview?.();
  $('templateMessage').textContent=issues.length?'일반 성적 입력안 생성 완료. 오류: '+issues.slice(0,5).join(' · '):'일반 성적 입력안 생성 완료. '+cols.midLabel+' → 중간(40), '+cols.finLabel+' → 기말(40). LMS 최종 학점은 2번 I열 기준입니다.';
 }
 function refresh(){
  if(!state||!state.records.length)return;
  let errors=0,gradeDifferences=0,edited=0;const explanations=[];
  state.records.forEach((st,i)=>{
   const row=st.previewTr;
   const valid=Number.isInteger(st.mid)&&Number.isInteger(st.fin)&&st.mid>=0&&st.mid<=40&&st.fin>=0&&st.fin<=40;
   const sum=valid?r2(st.attendance+st.mid+st.fin):NaN;
   const computed=valid?grade(sum,st.attendance):'오류';
   const changed=st.mid!==st.sourceMid||st.fin!==st.sourceFin;
   const original=r2(st.attendance+st.sourceMid+st.sourceFin);
   const delta=valid?r2(sum-original):NaN;
   const totalDiff=valid&&Math.abs(sum-st.raw)>0.01;
   if(changed)edited++;
   if(!valid)errors++;
   if(valid&&computed!==String(st.official).replace(/0$/,'')){gradeDifferences++;if(explanations.length<4)explanations.push(st.name+' '+computed+' ↔ '+String(st.official).replace(/0$/,''))}
   row.querySelector('.general-sum').textContent=valid?sum:'—';
   row.querySelector('.general-raw').textContent=original;
   row.querySelector('.general-delta').textContent=valid?(delta>=0?'+':'')+delta:'—';
   row.querySelector('.general-official').textContent=st.official;
   row.querySelector('.general-calculated').textContent=computed;
   row.querySelector('.general-status').textContent=!valid?'점수 범위 오류':changed?(computed===normalizeGrade(st.official)?'학점 일치 · 점수 변경 확인':'점수 변경 후 학점 불일치'):totalDiff?'원점수와 합계 차이':computed===normalizeGrade(st.official)?'일치':'확정 학점 차이';
   row.style.background=!valid?'#fff1f0':changed?(computed===normalizeGrade(st.official)?'#fff8e8':'#fff1f0'):'';
  });
  $('templateGradeStats').textContent='일반 성적 입력: '+state.records.length+'명 · 학점 환산 차이 '+gradeDifferences+'명 · 실제 점수 수정 '+edited+'명';
  const pending=state.records.filter(st=>grade(r2(st.attendance+st.mid+st.fin),st.attendance)!==normalizeGrade(st.official)).length;
  $('generalBulkSummary').textContent='확정 학점과 불일치 '+pending+'명 · 점수 변경 '+edited+'명 · 오류 '+(errors+state.issues.length)+'건';
  $('generalDistributeDifference').disabled=!$('officialPriority').checked||!state.records.length;
  $('generalAdjustmentStatus').textContent=(state.columns?'평가항목: '+state.columns.midLabel+' ('+state.columns.midMax+'점 → 중간 40점) / '+state.columns.finLabel+' ('+state.columns.finMax+'점 → 기말 40점). ':'')+($('officialPriority').checked?'최종 학점은 ② LMS I열 기준 · 조정 버튼으로 정수 배분':'② LMS I열 확정 학점 우선 사용을 체크하면 정수 배분이 활성화됩니다.');
  $('templateStats').textContent=(state.issues.length?state.issues.join(' · ')+' · ':'')+'중간·기말 40점 기준. 출석은 LMS 원점수에서 참고하며 학교 파일에는 기록하지 않습니다.';
  $('generalGradeSummary').textContent=(edited?('LMS 확정 학점 맞춤 점수 제안·변경 '+edited+'명: '+state.records.filter(x=>x.mid!==x.sourceMid||x.fin!==x.sourceFin).map(x=>x.name+'('+x.id+') '+r2(x.attendance+x.sourceMid+x.sourceFin)+'→'+r2(x.attendance+x.mid+x.fin)+'점').join(' / ')+' · 확인 체크 후 다운로드하세요. '):'')+(gradeDifferences?'학점 불일치 '+gradeDifferences+'명: '+explanations.join(' / '):'현재 중간·기말 합계와 LMS 확정 학점이 일치합니다.');
  $('templateDownload').disabled=errors>0||state.issues.length>0||(edited>0&&!$('generalEditConfirm').checked)||($('officialPriority').checked&&gradeDifferences>0);
 }
 function download(){
  if(!state||!state.records.length)throw Error('일반 성적 입력안을 먼저 생성하세요.');
  refresh();if($('templateDownload').disabled)throw Error('점수 범위, 학번 또는 수정 점수 확인 항목을 확인해 주세요.');
  const wb=XLSX.read(state.source,{type:'array',cellStyles:true}),ws=wb.Sheets[wb.SheetNames[0]];
  const ref=(ri,ci)=>XLSX.utils.encode_cell({r:ri,c:ci});
  for(const st of state.records){
   for(const [ci,v] of [[state.idx.mid,st.mid],[state.idx.fin,st.fin]]){
    const key=ref(st.ri,ci),old=ws[key]||{};ws[key]={...old,t:'n',v};delete ws[key].f;
   }
  }
  const audit=[['학번','이름','출석(LMS)','중간 입력(40)','기말 입력(40)','최종 합계','LMS 원점수','최종 확정 학점','환산 학점','중간 환산 원본','기말 환산 원본','상담/중간 LMS 원본','퀴즈/기말 LMS 원본','원본 합계','조정 차이','점수 변경','변경 확인','LMS 원래 확정 학점','출석 0점 F 처리'],...state.records.map(st=>{const sum=r2(st.attendance+st.mid+st.fin),original=r2(st.attendance+st.sourceMid+st.sourceFin),changed=st.mid!==st.sourceMid||st.fin!==st.sourceFin;return [st.id,st.name,st.attendance,st.mid,st.fin,sum,st.raw,st.official,grade(sum,st.attendance),st.sourceMid,st.sourceFin,st.midRaw,st.finRaw,original,r2(sum-original),changed?'Y':'N',changed&&$('generalEditConfirm').checked?'확인':'변경 없음',window.gradeflowGradeCheck.originalGrade(st.student),window.gradeflowGradeCheck.isAttendanceOverride(st.id)?'확인 적용':'해당 없음']})];
  XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(audit),'성적 입력 검증');
  const bytes=XLSX.write(wb,{type:'array',bookType:'xlsx',cellStyles:true});
  const url=URL.createObjectURL(new Blob([bytes],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
  const a=document.createElement('a');a.href=url;a.download=state.name.replace(/\.xlsx$/i,'')+'_GradeFlow_일반성적입력.xlsx';a.style.display='none';document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),60000);
  return a.download;
 }
 function distributeAll(){
  if(!state||!state.records.length){$('generalBulkResult').textContent='먼저 일반 성적 입력안을 생성해 주세요.';return}
  if(!$('officialPriority').checked){$('generalBulkResult').textContent='3번 학점 비교에서 LMS 최종 확정 학점 우선 사용을 선택하세요.';return}
  let applied=0;const failed=[];
  for(const st of state.records){
   const p=propose(st);
   if(p.error){failed.push(st.name+'('+st.id+'): '+p.error);continue}
   if(p.changed){
    st.mid=p.mid;st.fin=p.fin;st.autoProposed=true;applied++;
   }
  }
  for(let i=0;i<state.records.length;i++){
   const inputs=state.records[i].previewTr?.querySelectorAll('input[type=number]');
   if(inputs?.length===2){inputs[0].value=state.records[i].mid;inputs[1].value=state.records[i].fin}
  }
  $('generalEditConfirm').checked=false;
  refresh();
  $('generalBulkResult').textContent='정수 점수 배분 적용 '+applied+'명'+(failed.length?' · 불가 '+failed.length+'명: '+failed.slice(0,3).join(' / '):'')+' · 출석은 변경하지 않았습니다. 조정 결과를 확인하고 변경 확인란을 체크하세요.';
 }
 $('generalDistributeDifference').addEventListener('click',distributeAll);
 $('generalEditConfirm').addEventListener('change',refresh);
 $('officialPriority').addEventListener('change',()=>{if(state&&state.records.length){try{prepare()}catch(e){$('templateMessage').textContent=e.message;$('templateDownload').disabled=true}}});
 window.gradeflowGeneral={isGeneral,load,prepare,download,reset,get active(){return !!state},invalidateForGradeChange(){if(state?.records?.length){try{prepare()}catch(e){$('templateMessage').textContent=e.message;$('templateDownload').disabled=true}}}};
})();