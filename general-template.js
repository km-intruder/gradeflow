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
  state=null;$('generalOptions').style.display='none';$('generalGradeSummary').textContent='';$('generalEditConfirm').checked=false;$('templateTypeStatus').textContent='';
 }
 function load(wb,source,rows,name){
  reset();
  const h=(rows[1]||[]).map(norm);
  const idx={id:h.indexOf('학번'),name:h.indexOf('이름'),mid:h.findIndex(v=>/^중간\(?40\)?$/.test(v)),fin:h.findIndex(v=>/^기말\(?40\)?$/.test(v))};
  if(Object.values(idx).some(v=>v<0))throw Error('일반 양식의 학번·이름·중간(40)·기말(40) 열을 찾지 못했습니다.');
  state={source,rows,name,idx,records:[],issues:[]};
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
  const h=(data[0]||[]).map(norm);
  const id=h.indexOf('학번'),mid=h.findIndex(x=>x.includes('중간고사')&&x.includes('실점수')),fin=h.findIndex(x=>x.includes('기말고사')&&x.includes('실점수'));
  if([id,mid,fin].some(x=>x<0))throw Error('LMS 원점수 파일에 학번·중간고사(실점수)·기말고사(실점수) 열이 필요합니다.');
  return {id,mid,fin};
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
   const mid=num(raw[cols.mid]),fin=num(raw[cols.fin]);
   if(!Number.isFinite(mid)||!Number.isFinite(fin)||mid<0||fin<0||mid>40||fin>40){issues.push(name+'('+id+'): 중간·기말 점수 유효 범위(각 0~40) 오류');continue}
   records.push({ri,id,name,mid,fin,sourceMid:mid,sourceFin:fin,attendance:st.attendance,raw:st.raw,official:window.gradeflowGradeCheck.resolvedGrade(st),student:st});
  }
  if(!records.length)throw Error('일반 성적 양식과 LMS 원점수에서 일치하는 학생이 없습니다.');
  state.records=records;state.issues=issues;
  const header=$('templatePreviewHead');header.replaceChildren();const th=header.insertRow();
  for(const label of ['학번','이름','LMS 출석','중간(40)','기말(40)','출석 포함 합계','원점수','LMS 최종 학점','점수 기준 학점','검토']){const el=document.createElement('th');el.textContent=label;th.append(el)}
  const body=$('templatePreview');body.replaceChildren();
  records.forEach((item,i)=>{
   const row=body.insertRow();const put=v=>row.insertCell().textContent=v;
   put(item.id);put(item.name);put(item.attendance);
   for(const key of ['mid','fin']){
    const inp=document.createElement('input');inp.type='number';inp.min='0';inp.max='40';inp.step='1';inp.style.width='76px';inp.value=item[key];inp.setAttribute('aria-label',item.name+' '+(key==='mid'?'중간':'기말'));inp.addEventListener('input',()=>{item[key]=inp.value===''?NaN:Number(inp.value);refresh()});row.insertCell().append(inp);
   }
   for(const key of ['sum','raw','official','calculated','status'])row.insertCell().className='general-'+key;
  });
  $('generalEditConfirm').checked=false;refresh();
  $('templateMessage').textContent=issues.length?'일반 성적 입력안 생성 완료. 오류: '+issues.slice(0,5).join(' · '):'일반 성적 입력안 생성 완료. 중간·기말 실제 점수와 LMS 최종 학점을 확인하세요.';
 }
 function refresh(){
  if(!state||!state.records.length)return;
  let errors=0,gradeDifferences=0,edited=0;const explanations=[];
  state.records.forEach((st,i)=>{
   const row=$('templatePreview').rows[i];
   const valid=Number.isInteger(st.mid)&&Number.isInteger(st.fin)&&st.mid>=0&&st.mid<=40&&st.fin>=0&&st.fin<=40;
   const sum=valid?r2(st.attendance+st.mid+st.fin):NaN;
   const computed=valid?grade(sum,st.attendance):'오류';
   const changed=st.mid!==st.sourceMid||st.fin!==st.sourceFin;
   const totalDiff=valid&&Math.abs(sum-st.raw)>0.01;
   if(changed)edited++;
   if(!valid)errors++;
   if(valid&&computed!==String(st.official).replace(/0$/,'')){gradeDifferences++;if(explanations.length<4)explanations.push(st.name+' '+computed+' ↔ '+String(st.official).replace(/0$/,''))}
   row.querySelector('.general-sum').textContent=valid?sum:'—';
   row.querySelector('.general-raw').textContent=st.raw;
   row.querySelector('.general-official').textContent=st.official;
   row.querySelector('.general-calculated').textContent=computed;
   row.querySelector('.general-status').textContent=!valid?'점수 범위 오류':changed?'점수 수정됨':totalDiff?'원점수와 합계 차이':computed===String(st.official).replace(/0$/,'')?'일치':'확정 학점 차이';
   row.style.background=!valid?'#fff1f0':changed?'#fff8e8':'';
  });
  $('templateGradeStats').textContent='일반 성적 입력: '+state.records.length+'명 · 학점 환산 차이 '+gradeDifferences+'명 · 실제 점수 수정 '+edited+'명';
  $('templateStats').textContent=(state.issues.length?state.issues.join(' · ')+' · ':'')+'중간·기말 40점 기준. 출석은 LMS 원점수에서 참고하며 학교 파일에는 기록하지 않습니다.';
  $('generalGradeSummary').textContent=gradeDifferences?'LMS 확정 학점과 원점수 환산이 다른 학생: '+explanations.join(' / ')+' · 확정 학점은 변경하지 않습니다.':'LMS 최종 학점과 점수 환산이 모두 일치합니다.';
  $('templateDownload').disabled=errors>0||state.issues.length>0||(edited>0&&!$('generalEditConfirm').checked);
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
  const audit=[['학번','이름','출석(LMS)','중간(40)','기말(40)','합계','LMS 원점수','최종 확정 학점','환산 학점','중간 원본','기말 원본','점수 변경'],...state.records.map(st=>{const sum=r2(st.attendance+st.mid+st.fin);return [st.id,st.name,st.attendance,st.mid,st.fin,sum,st.raw,st.official,grade(sum,st.attendance),st.sourceMid,st.sourceFin,st.mid!==st.sourceMid||st.fin!==st.sourceFin?'Y':'N']})];
  XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(audit),'성적 입력 검증');
  const bytes=XLSX.write(wb,{type:'array',bookType:'xlsx',cellStyles:true});
  const url=URL.createObjectURL(new Blob([bytes],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
  const a=document.createElement('a');a.href=url;a.download=state.name.replace(/\.xlsx$/i,'')+'_GradeFlow_일반성적입력.xlsx';a.style.display='none';document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),60000);
  return a.download;
 }
 $('generalEditConfirm').addEventListener('change',refresh);
 window.gradeflowGeneral={isGeneral,load,prepare,download,reset,get active(){return !!state}};
})();