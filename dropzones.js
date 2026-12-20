'use strict';
// GradeFlow - one upload controller for all three XLSX drop zones.
// Read the File object directly rather than assigning DataTransfer.files to input.files.
(function(){
  const areas=[
    {zone:'dropzone',input:'file',message:'msg',loader:'gradeflowLoadLmsFile'},
    {zone:'finalGradeDropzone',input:'finalGradeFile',message:'finalGradeMsg',loader:'gradeflowLoadFinalGrade'},
    {zone:'templateDropzone',input:'templateFile',message:'templateMessage',loader:'gradeflowLoadTemplate'}
  ];
  const lookup=new Map(areas.map(a=>[a.zone,a]));
  const active=new Map();
  const $=id=>document.getElementById(id);
  function findZone(target){
    if(!(target instanceof Element))return null;
    const element=target.closest('[data-gradeflow-dropzone]');
    return element&&lookup.get(element.id)?element:null;
  }
  function activate(zone,on){
    zone.style.background=on?'#dbeafe':(zone.id==='templateDropzone'?'#f7fbff':'#f5f9ff');
    zone.style.borderColor=on?'#174c91':(zone.id==='templateDropzone'?'#9cb7d8':'#87a4cf');
    zone.style.boxShadow=on?'0 0 0 3px rgba(23,76,145,.15)':'none';
  }
  function feedback(config,message,error=false){
    const area=$(config.message);
    if(!area)return;
    area.textContent=message;
    area.style.color=error?'#b42318':'#236a42';
  }
  async function handle(config,file){
    const status=config.zone==='dropzone'?$('lmsDropStatus'):null;
    if(status)status.textContent=file?'드롭한 파일: '+file.name:'파일을 찾지 못했습니다.';
    if(!file){feedback(config,'파일을 찾지 못했습니다. XLSX 파일 하나를 선택해 주세요.',true);return}
    if(!/\.xlsx$/i.test(file.name)){
      feedback(config,'지원하지 않는 파일 형식입니다: '+file.name+' · XLSX 파일을 넣어 주세요.',true);
      return;
    }
    const loader=window[config.loader];
    if(typeof loader!=='function'){
      feedback(config,'업로드 모듈이 로드되지 않았습니다. Ctrl+F5 새로고침 후 다시 시도해 주세요.',true);
      return;
    }
    feedback(config,'파일 읽는 중: '+file.name);
    try{
      await loader(file);
      if(status){
        const resultText=$('msg')?.textContent||'';
        status.textContent=(resultText.includes('인식 완료')?'파일 처리 완료: ':'파일 처리 결과: ')+file.name+' · '+resultText;
      }
      // Each loader sets its own success / validation error message.
      if(config.zone==='dropzone' && $('file'))$('file').dataset.loadedName=file.name;
    }catch(e){
      feedback(config,'파일 처리 중 오류: '+(e?.message||String(e)),true);
      if(status)status.textContent='파일 처리 오류: '+(e?.message||String(e));
    }
  }
  for(const config of areas){
    const zone=$(config.zone),input=$(config.input);
    if(!zone||!input)continue;
    zone.dataset.gradeflowDropzone='true';
    zone.style.cursor='pointer';
    zone.addEventListener('click',()=>input.click());
    zone.addEventListener('keydown',event=>{
      if(event.key==='Enter'||event.key===' '){event.preventDefault();input.click()}
    });
    input.addEventListener('change',event=>{
      const file=event.target.files?.[0];
      if(file)handle(config,file);
      // Allow selecting the same file twice without manually resetting the input.
      event.target.value='';
    });
  }
  // Capture-phase handlers work even when the file lands on a child element
  // or when a nested element would otherwise swallow the event.
  document.addEventListener('dragenter',e=>{
    if(!e.dataTransfer?.types?.includes('Files'))return;
    e.preventDefault();
    const zone=findZone(e.target);
    if(zone)activate(zone,true);
  },true);
  document.addEventListener('dragover',e=>{
    if(!e.dataTransfer?.types?.includes('Files'))return;
    e.preventDefault();
    if(e.dataTransfer)e.dataTransfer.dropEffect='copy';
    const zone=findZone(e.target);
    if(zone)activate(zone,true);
  },true);
  document.addEventListener('dragleave',e=>{
    const zone=findZone(e.target);
    if(zone&&!zone.contains(e.relatedTarget))activate(zone,false);
  },true);
  document.addEventListener('drop',e=>{
    e.preventDefault();
    const zone=findZone(e.target);
    if(!zone)return;
    e.stopPropagation();
    activate(zone,false);
    const config=lookup.get(zone.id);
    const files=e.dataTransfer?.files;
    if(!files||files.length!==1){
      feedback(config,'XLSX 파일을 한 번에 하나씩 끌어다 놓아 주세요.',true);
      return;
    }
    handle(config,files[0]);
  },true);
  window.addEventListener('dragend',()=>areas.forEach(a=>{const zone=$(a.zone);if(zone)activate(zone,false)}));
})();