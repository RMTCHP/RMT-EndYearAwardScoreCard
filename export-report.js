/* Excel export modeled on information.xlsx / MGR Scrore1. */
function orderedReportJudges(judges){
  const order=['vathas','ouearee','somjate','padung','adisorn','sairung','patompong','suppasit','suwatn','janyaporn','mali'];
  return judges.map((judge,index)=>({judge,index})).sort((a,b)=>{
    const ai=order.indexOf(String(a.judge.username).toLowerCase()),bi=order.indexOf(String(b.judge.username).toLowerCase());
    return (ai<0?order.length+a.index:ai)-(bi<0?order.length+b.index:bi);
  }).map(x=>x.judge);
}
function setReportRow(row,values){values.forEach((value,index)=>{row.getCell(index+1).value=value==null?null:value})}
function buildScoreWorkbook(){
  if(typeof ExcelJS==='undefined')throw Error(lang==='th'?'ไม่สามารถโหลดเครื่องมือส่งออก Excel ได้':'The Excel export library could not be be loaded');
  const workbook=new ExcelJS.Workbook(),judges=orderedReportJudges(data.judges),sheet=workbook.addWorksheet('MGR Score Summary',{views:[{state:'frozen',xSplit:1,ySplit:3}]});
  const headers=['Team','Team name','Department',...judges.map(j=>j.name),'Average score','Awards','Completed / Eligible','Status'],last=headers.length,averageCol=4+judges.length;
  sheet.columns=[{width:9},{width:55},{width:17},...judges.map(()=>({width:18})),{width:15},{width:12},{width:20},{width:21}];
  sheet.pageSetup={orientation:'landscape',fitToPage:true,fitToWidth:1,fitToHeight:0,paperSize:9};
  const thin={style:'thin',color:{argb:'FFD6DFEA'}},border={top:thin,bottom:thin,left:thin,right:thin};
  const title=sheet.getRow(2);title.height=28;title.getCell(1).value='Score Summary — End-Year Awards';title.getCell(1).font={name:'Calibri',size:14,bold:true,color:{argb:'FF172D56'}};sheet.mergeCells(2,1,2,3);
  const header=sheet.getRow(3);setReportRow(header,headers);header.height=40;
  header.eachCell({includeEmpty:true},cell=>{cell.font={name:'Calibri',size:11,bold:true,color:{argb:'FF17365D'}};cell.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FFDCEAF7'}};cell.alignment={horizontal:'center',vertical:'middle',wrapText:true};cell.border=border});
  let rowNumber=4;
  for(const category of [...new Set(data.teams.map(team=>team.category))]){
    const group=sheet.getRow(rowNumber++);group.height=24;group.getCell(1).value=category;sheet.mergeCells(group.number,1,group.number,2);
    for(let c=1;c<=last;c++){const cell=group.getCell(c);cell.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FFFFF0B3'}};cell.border=border;cell.font={name:'Calibri',size:11,bold:true,color:{argb:'FF594300'}};cell.alignment={vertical:'middle',wrapText:true}}
    for(const team of data.teams.filter(item=>item.category===category)){
      const progress=teamProgress(team),average=Number.isFinite(progress.average)?progress.average:null,status=!progress.eligible.length?t('notApplicable'):progress.scores.length===progress.eligible.length?t('complete'):t('partial');
      const scores=judges.map(judge=>{const conflict=(data.scoreConflicts||[]).some(item=>item.judge===judge.username&&item.teamId===team.id);if(conflict)return t('needsReview');if(isRestricted(judge,team))return '—';const score=scoreFor(judge,team);return score?Number(score.total):null});
      const row=sheet.getRow(rowNumber++);setReportRow(row,[Number(team.no)||team.no,team.name,team.department,...scores,average,award(average),progress.scores.length+' / '+progress.eligible.length,status]);
      row.height=Math.max(24,Math.min(75,Math.ceil(String(team.name).length/50)*18));
      for(let c=1;c<=last;c++){const cell=row.getCell(c);cell.font={name:'Calibri',size:11,color:{argb:'FF1D2F4D'}};cell.alignment={horizontal:c===2?'left':'center',vertical:'middle',wrapText:true};cell.border=border}
      row.getCell(averageCol).numFmt='0.00';
      scores.forEach((value,index)=>{if(value==='—'){const cell=row.getCell(index+4);cell.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FFEDEFF2'}};cell.font={name:'Calibri',size:11,color:{argb:'FF68768A'}}}});
    }
  }
  rowNumber++;const note=sheet.getRow(rowNumber);note.getCell(1).value=lang==='th'?'หมายเหตุ: — = ไม่มีสิทธิ์ประเมิน; ช่องว่าง = ยังไม่ประเมิน; ผลอาจเป็นผลเบื้องต้นหากประเมินยังไม่ครบ; คะแนนเฉลี่ยแสดง 2 ตำแหน่ง ระดับรางวัลใช้คะแนนจริงก่อนปัดเศษ':'Note: — = not eligible; blank = not scored; results may be preliminary until all eligible judges score. Averages are displayed to two decimal places; awards use the unrounded average.';note.getCell(1).font={name:'Calibri',size:10,italic:true,color:{argb:'FF4F5F76'}};note.getCell(1).alignment={vertical:'middle',wrapText:true};sheet.mergeCells(rowNumber,1,rowNumber,last);note.height=40;
  return workbook;
}
