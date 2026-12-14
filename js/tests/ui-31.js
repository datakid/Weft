(window.WEFT_UI_MODULES=window.WEFT_UI_MODULES||[]).push(async({ok,until})=>{
  await App.reset();
  const source='id,status,__proto__\n001,paid,a;b\n002,open,<em>&\n003,paid,=A1\n004,open,4\n005,paid,5\n006,open,6';
  await Input.loadText(source,'check.csv',null,{single:true,hint:{kind:'delimited',params:{header:true,delimiter:',',quote:'"'},force:true}});
  const output=(format,options={},preview=false)=>Engine.call('export',{scope:'final',format,options,preview});
  const preview=await output('csv',{},true);
  ok('Preview stops at five rows',preview.rows===5&&!preview.text.includes('006'));
  ok('Full CSV is unchanged',(await output('csv')).text===source+'\n');
  const semi=(await output('semicolon',{formulaGuard:true,excel:true})).text;
  ok('Semicolons, BOM, CRLF and formula protection',semi.startsWith('\uFEFFid;status;__proto__\r\n001;paid;"a;b"')&&semi.includes(";'=A1"));
  ok('JSON rows without headers',JSON.parse((await output('arrays',{header:false})).text)[0][0]==='001');
  for(const format of ['json','ndjson','jsoncols']){
    const text=(await output(format)).text;
    const first=format==='ndjson'?JSON.parse(text.split('\n')[0]):format==='json'?JSON.parse(text)[0]:JSON.parse(text);
    ok(format+' keeps reserved column names',Object.hasOwn(first,'__proto__')&&(format==='jsoncols'?first.__proto__[0]:first.__proto__)==='a;b')
  }
  const html=(await output('html')).text;
  ok('HTML escapes cell markup',html.includes('&lt;em&gt;&amp;')&&!html.includes('<em>'));
  await ColFilter.set('status',{col:'status',op:'in',values:['paid'],caseSensitive:true});
  await ExportDialog.open();
  const view=$('.dialog input[name="scope"][value="view"]');
  ok('Column filters enable current view',!!view&&S.view.n===3);
  if(view)view.click();
  $('.export-preview').open=true;
  ok('Preview respects current view',await until(()=>{const v=$('.export-preview pre').textContent;return v.includes('005')&&!v.includes('open')},2000));
  $('.dialog .dlg-head button').click();
  for(const bytes of [[255,254,65,0],[254,255,0,65]])ok('Unicode file '+bytes[0],await Input.readText(new Blob([new Uint8Array(bytes)]))==='A');
  const X=await Xlsx.load();
  const sheet=Xlsx.sheet(X,{text:JSON.stringify({cols:['date'],types:['date'],rows:[['1900-01-01'],['1900-03-01'],['1899-01-01']]})});
  ok('Excel early dates',sheet.A2.v===1&&sheet.A3.v===61&&sheet.A4.t==='s');
  const wb=X.utils.book_new();
  for(const name of ['Jan','Feb','Private'])X.utils.book_append_sheet(wb,X.utils.aoa_to_sheet([['month','units'],[name,3]]),name);
  X.utils.book_set_sheet_visibility(wb,2,1);
  const data=X.write(wb,{bookType:'xlsx',type:'array'});
  await App.reset();
  const opening=Input.loadFile(new File([data],'quarter.xlsx'));
  if(await until(()=>$('.sheet-picker'),3000)){
    $('.sheet-picker button').click();
    ok('Select visible excludes hidden sheets',$$('.dialog input:checked').length===2);
    $('.dialog .dlg-foot .btn-primary').click();
    await opening;
    ok('Workbook tabs retain names and active sheet',Tabs.list.map(t=>t.name).join(',')==='Jan,Feb'&&(await output('csv')).text.includes('Jan,3'));
    if(Tabs.list[1])await Tabs.activate(Tabs.list[1].id);
    ok('Workbook tabs retain independent data',(await output('csv')).text.includes('Feb,3'))
  }else ok('Workbook picker appears',false)
});
