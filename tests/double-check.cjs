// Adversarial review: separate from the original acceptance suite.
const fs=require('node:fs');
const path=require('node:path');
const {execFileSync}=require('node:child_process');
const {run,workbook,XLSX,headers,row}=require('./regression.cjs');
const root=path.resolve(__dirname,'..');
const src=fs.readFileSync(path.join(root,'app/page.tsx'),'utf8').replaceAll('\r\n','\n');
const tests=[];
async function check(name,rows,assert,options={},sheet='記録'){
  const s=await run(src,workbook(rows,sheet),'synthetic.xlsx',options);
  const ws=s.workbook?.Sheets[s.workbook.SheetNames[0]];
  const observed=assert(ws,s);
  tests.push({name,...observed});return s;
}
async function main(){
  await check('Generic table preserves headers and all recorder names',[
    ['日付','記録者','記録内容'],['9月1日','架空甲','変化なし'],['9月2日','架空乙','面会あり']],
    w=>({pass:w?.C1?.v==='記録内容'&&/^職員\d+$/.test(w?.B2?.v)&&/^職員\d+$/.test(w?.B3?.v),observed:[w?.C1?.v,w?.B2?.v,w?.B3?.v]}));
  await check('SVC with title row masks all recorders',[
    ['介護記録'],headers,Array(16).fill(''),row('変化なし','架空甲'),row('面会あり','架空乙')],
    w=>({pass:['P4','P5'].every(k=>/^職員\d+$/.test(w?.[k]?.v)),observed:[w?.P4?.v,w?.P5?.v]}));
  await check('Resident and staff table preserves headers',[
    ['利用者名','職員名','記録内容'],['小鳥遊架空','架空甲','変化なし'],['架空乙','架空丙','面会あり']],
    w=>({pass:w?.B1?.v==='職員名'&&w?.C1?.v==='記録内容'&&!['小鳥遊架空','架空乙'].includes(w?.A2?.v)&&!['架空甲','架空丙'].includes(w?.B3?.v),observed:XLSX.utils.sheet_to_json(w,{header:1})}));
  for(const text of ['本日山田様が面会','山田太郎様が来所','記録者：山田が対応','田中 太郎様が来所']){
    await check('Name in natural sentence: '+text,[['記録内容'],[text]],
      w=>({pass:!/山田|田中/u.test(w?.A2?.v||'')&&w?.A2?.v!==text,observed:w?.A2?.v}));
  }
  await check('Registered name spacing variants', [['記録内容'],['山田 太郎様と山田　太郎様']],
    w=>({pass:!w?.A2?.v.includes('山田')&&w?.A2?.v.match(/利用者001/gu)?.length===2,observed:w?.A2?.v}),{residentNames:'山田太郎'});
  await check('Registered surname does not corrupt 林檎', [['記録内容'],['林様に林檎ジュースを提供']],
    w=>({pass:w?.A2?.v==='利用者001様に林檎ジュースを提供',observed:w?.A2?.v}),{residentNames:'林'});
  await check('Overlapping resident/staff names do not leave given name', [['記録内容'],['山田太郎様が面会']],
    w=>({pass:!w?.A2?.v.includes('太郎')&&/^職員\d+様が面会$/.test(w?.A2?.v),observed:w?.A2?.v}),{residentNames:'山田',staffNames:'山田太郎'});
  await check('SVC care-content labels never mask next row or recorder token', [headers,row('記録者','架空甲'),row('観察継続','架空乙')],
    w=>({pass:w?.O2?.v==='記録者'&&w?.O3?.v==='観察継続'&&w?.P2?.v==='職員001'&&w?.P3?.v==='職員002',observed:[w?.O2?.v,w?.O3?.v,w?.P2?.v,w?.P3?.v]}));
  await check('Report does not contain undetected remaining names', [['記録内容'],['小鳥遊架空様に電話 090-1234-5678']],
    (w,s)=>({pass:!s.report?.includes('小鳥遊架空'),observed:s.report?.split('\n').find(l=>l.includes('小鳥遊'))||'not present'}));
  await check('Date digits are not mistaken for postal codes',[['記録内容'],['記録日20260901、摂取量120ml']],
    w=>({pass:w?.A2?.v==='記録日20260901、摂取量120ml',observed:w?.A2?.v}));
  await check('Care statement mentioning prefecture preserved',[['記録内容'],['神奈川県から家族が来訪し食事介助を実施。']],
    w=>({pass:w?.A2?.v==='神奈川県から家族が来訪し食事介助を実施。',observed:w?.A2?.v}));
  // All metadata below is fabricated. Check the actual XLSX serialization.
  const meta=XLSX.utils.book_new(); const ws=XLSX.utils.aoa_to_sheet([['記録内容'],['架空秘匿太郎']]);
  ws.A2.c=[{a:'架空コメント著者',t:'架空秘匿太郎の記録'}];
  ws.A2.l={Target:'https://example.invalid/架空秘匿太郎',Tooltip:'架空秘匿太郎'};
  XLSX.utils.book_append_sheet(meta,ws,'架空秘匿太郎');
  meta.Props={Author:'架空秘匿太郎',LastAuthor:'架空秘匿太郎',Title:'架空秘匿太郎の記録'};
  meta.Custprops={resident:'SYNTHETIC_PRIVATE_RESIDENT_001'};
  const m=await run(src,XLSX.write(meta,{type:'buffer',bookType:'xlsx'}),'synthetic.xlsx',{residentNames:'架空秘匿太郎'});
  fs.mkdirSync(path.join(root,'double-check-artifacts'),{recursive:true});
  if(m.outputBytes)fs.writeFileSync(path.join(root,'double-check-artifacts','synthetic-metadata-output.xlsx'),m.outputBytes);
  for(const [name,observed] of [
    ['Cell visible name masked',m.workbook?.Sheets.Sheet001.A2.v],
    ['Workbook properties',m.workbook?.Props],['Custom properties',m.workbook?.Custprops],
    ['Comment text and author',m.workbook?.Sheets.Sheet001.A2.c],['Hyperlink',m.workbook?.Sheets.Sheet001.A2.l]]){
    tests.push({name,pass:!JSON.stringify(observed||'').includes('架空秘匿太郎')&&!JSON.stringify(observed||'').includes('架空コメント著者')&&!JSON.stringify(observed||'').includes('SYNTHETIC_PRIVATE_RESIDENT_001'),observed});
  }
  const rich=XLSX.utils.book_new();const richSheet=XLSX.utils.aoa_to_sheet([['記録内容'],['架空秘匿太郎']]);
  richSheet.A2.r='<r><rPr><b/></rPr><t>架空秘匿太郎</t></r>';
  XLSX.utils.book_append_sheet(rich,richSheet,'記録');
  const richInput=execFileSync('python',[path.join(__dirname,'xlsx_xml.py'),'rich'],{input:XLSX.write(rich,{type:'buffer',bookType:'xlsx',bookSST:true})});
  const richRead=XLSX.read(richInput,{type:'buffer'});
  const rs=await run(src,richInput,'synthetic.xlsx',{residentNames:'架空秘匿太郎'});
  if(rs.outputBytes)fs.writeFileSync(path.join(root,'double-check-artifacts','synthetic-richtext-output.xlsx'),rs.outputBytes);
  const richFixtureValid=!!richRead.Sheets['記録'].A2.r;
  tests.push({name:'Rich text original is not retained',pass:richFixtureValid?!JSON.stringify(rs.workbook?.Sheets.Sheet001.A2).includes('架空秘匿太郎'):null,skipped:!richFixtureValid,reason:richFixtureValid?undefined:'The XLSX writer flattened the synthetic rich-text fixture; do not count this as verification.',observed:rs.workbook?.Sheets.Sheet001.A2});
  const archiveHits=JSON.parse(execFileSync('python',[path.join(__dirname,'xlsx_xml.py'),'inspect','架空秘匿太郎','架空コメント著者','SYNTHETIC_PRIVATE_RESIDENT_001'],{input:m.outputBytes,encoding:'utf8'}));
  tests.push({name:'Every serialized XML part is free of synthetic identity sentinels',pass:Object.values(archiveHits).every(v=>v.length===0),observed:archiveHits});
  // A failed run must fail the test command, so CI cannot silently accept it.
  // Successful old output must be invalidated when a new processing run fails.
  const bad=XLSX.utils.book_new(); XLSX.utils.book_append_sheet(bad,XLSX.utils.aoa_to_sheet([[1]]),'記録');bad.Sheets['記録'].A1={t:'n',v:2,f:'1+1'};
  const stale=await run(src,XLSX.write(bad,{type:'buffer',bookType:'xlsx'}),'synthetic.xlsx',{downloadUrl:'blob:previous',reportUrl:'blob:previous-report',removalUrl:'blob:previous-removal'});
  tests.push({name:'Failed rerun explicitly clears all old output URLs',pass:stale.DownloadUrl===null&&stale.ReportUrl===null&&stale.RemovalUrl===null,observed:{DownloadUrl:stale.DownloadUrl===undefined?'(setter not called)':stale.DownloadUrl,ReportUrl:stale.ReportUrl===undefined?'(setter not called)':stale.ReportUrl,Error:stale.Error}});
  const result={executed:tests.filter(t=>!t.skipped).length,passed:tests.filter(t=>t.pass===true).length,failed:tests.filter(t=>t.pass===false).length,skipped:tests.filter(t=>t.skipped).length,tests};
  fs.writeFileSync(path.join(root,'double-check-results.json'),JSON.stringify(result,null,2));
  console.log(JSON.stringify(result,null,2));
  if(result.failed)process.exitCode=1;
}
main().catch(e=>{console.error(e);process.exitCode=1});
