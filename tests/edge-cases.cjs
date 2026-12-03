const fs=require('node:fs'),path=require('node:path');
const {run,workbook,XLSX}=require('./regression.cjs');
const root=path.resolve(__dirname,'..');
const src=fs.readFileSync(path.join(root,'app/page.tsx'),'utf8');
const tests=[];
const output=s=>s.workbook?.Sheets.Sheet001.A2?.v;
async function test(name,text,options,assert){
 const s=await run(src,workbook([['記録内容'],[text]]),'synthetic.xlsx',options);
 tests.push({name,pass:!!assert(s),observed:output(s),error:s.Error});return s;
}
async function main(){
 await test('Unknown kanji name blocks output','小鳥遊架空様へ説明',{},s=>!s.workbook&&s.sensitiveReport.includes('要確認')&&!s.report);
 await test('Registering candidate resolves stop','小鳥遊架空様へ説明',{residentNames:'小鳥遊架空'},s=>output(s)==='利用者001様へ説明');
 await test('Explicitly preserving a reviewed general word resolves stop','架空用語様へ説明',{preserveWords:'架空用語'},s=>output(s)==='架空用語様へ説明');
 await test('Conflicting keep/delete registration stops','小鳥遊架空様',{residentNames:'小鳥遊架空',preserveWords:'小鳥遊架空'},s=>!s.workbook&&s.Error.startsWith('確認が必要'));
 await test('Cross-category identity conflict stops','山田太郎',{residentNames:'山田太郎',staffNames:'山田 太郎'},s=>!s.workbook&&s.Error.startsWith('確認が必要'));
 for(const name of ['ヤマダハナコ','あかね','Jane Doe']) await test('Unknown honorific candidate '+name,name+'様へ説明',{},s=>!s.workbook&&s.Error.includes('未確定候補'));
 for(const name of ['ヤマダハナコ','あかね','Jane Doe']) await test('Registered non-kanji name '+name,name+'様へ説明',{residentNames:name},s=>output(s)==='利用者001様へ説明');
 for(const text of ['おばあさんと面会','お孫さんへ連絡','義母様へ説明','皆さんで食事','清水を摂取','林檎と牛乳を提供','山の様子を観察']) await test('Preserve family/general '+text,text,{},s=>output(s)===text);
 await test('Full address including block numbers','神奈川県横浜市港北区菊名1丁目2番3号、食事介助を実施。',{},s=>output(s)==='[住所削除]、食事介助を実施。');
 await test('Hyphenated address','東京都港区六本木1-2-3、食事介助。',{},s=>output(s)==='[住所削除]、食事介助。');
 await test('Postal with mark and bare date','〒1234567、20260901',{},s=>output(s)==='[郵便番号削除]、20260901');
 await test('Both spaced and unspaced phone formats','090 1234 5678、0312345678',{},s=>output(s)==='[電話番号削除]、[電話番号削除]');
 await test('Normal report hides unknown bare-name context','未知架空の電話090-1234-5678',{},s=>!s.report.includes('未知架空')&&output(s)==='未知架空の電話[電話番号削除]');
 await test('Generated token cannot be matched by a later registered rule','山田太郎様',{residentNames:'山田太郎',extraWords:'利用者'},s=>output(s)==='利用者001様');
 await test('CSV injection in review list is escaped','=SYNTHETIC_PRIVATE()', {extraWords:'=SYNTHETIC_PRIVATE()'},s=>s.sensitiveReport.includes("'="));
 const form=await run(src,workbook([['職員名','架空甲'],['利用者名','架空乙'],['記録内容'],['架空甲が架空乙を介助']]),'synthetic.xlsx');
 tests.push({name:'Label/value forms and narrative share identities',pass:form.workbook?.Sheets.Sheet001.B1.v==='職員001'&&form.workbook?.Sheets.Sheet001.B2.v==='利用者001'&&form.workbook?.Sheets.Sheet001.A4.v==='職員001が利用者001を介助'});
 const date=new Date('2026-09-01T12:34:56Z');
 const typed=await run(src,workbook([['日付','数値','真偽','記録内容'],[date,123.45,true,'変化なし']]),'synthetic.xlsx');
 const read=XLSX.read(typed.outputBytes,{type:'buffer',cellDates:true});
 tests.push({name:'Date numeric boolean values survive',pass:read.Sheets.Sheet001.A2.v.getTime()===date.getTime()&&read.Sheets.Sheet001.B2.v===123.45&&read.Sheets.Sheet001.C2.v===true});
 const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([['記録内容'],['山田太郎']]),'山田太郎');
 wb.Workbook={Sheets:[{name:'山田太郎',Hidden:2}]};
 const hidden=await run(src,XLSX.write(wb,{type:'buffer',bookType:'xlsx'}),'synthetic.xlsx');
 tests.push({name:'Very hidden sheet is processed and made visible for review',pass:hidden.workbook?.Sheets.Sheet001.A2.v==='氏名候補001'&&!hidden.workbook.Workbook.Sheets[0].Hidden});
 wb.Workbook.Names=[{Name:'private_name',Ref:"'山田太郎'!$A$2"}];
 const names=await run(src,XLSX.write(wb,{type:'buffer',bookType:'xlsx'}),'synthetic.xlsx');
 tests.push({name:'Named ranges stop export',pass:!names.workbook&&names.Error.startsWith('数式')});
 // Resolve an old read only after a hypothetical settings/file change increments the generation.
 const generation={current:0};const bytes=workbook([['記録内容'],['変化なし']]);
 const race=await run(src,bytes,'synthetic.xlsx',{runVersion:generation,file:{name:'synthetic.xlsx',arrayBuffer:async()=>{generation.current++;return Uint8Array.from(bytes).buffer}}});
 tests.push({name:'Stale asynchronous completion cannot restore old output',pass:race.DownloadUrl===null&&race.ReportUrl===null&&race.RemovalUrl===null});
 const repeat=await run(src,workbook([['記録内容','記録者'],['変化なし','架空甲'],['記録内容','記録者'],['面会','架空甲']]),'synthetic.xlsx');
 tests.push({name:'Repeated table headers preserved and identities consistent',pass:repeat.workbook?.Sheets.Sheet001.B3.v==='記録者'&&repeat.workbook.Sheets.Sheet001.B2.v===repeat.workbook.Sheets.Sheet001.B4.v});
 const old=await run(src,XLSX.write(XLSX.read(workbook([['記録内容'],['山田太郎']]),{type:'buffer'}),{type:'buffer',bookType:'biff8'}),'synthetic.xls');
 tests.push({name:'Legacy binary XLS reads and masks names',pass:output(old)==='氏名候補001'});
 const fake=await run(src,Buffer.from('pretend excel'),'synthetic.xlsx');
 tests.push({name:'Text renamed as Excel is rejected',pass:!fake.workbook&&fake.Error.startsWith('確認が必要')});
 const empty=await run(src,Buffer.alloc(0),'synthetic.csv');
 tests.push({name:'Empty input rejected',pass:!empty.workbook&&empty.Error.startsWith('確認が必要')});
 const result={total:tests.length,passed:tests.filter(t=>t.pass).length,tests};
 fs.writeFileSync(path.join(root,'edge-case-results.json'),JSON.stringify(result,null,2));
 console.log(JSON.stringify({total:result.total,passed:result.passed,failures:tests.filter(t=>!t.pass)},null,2));
 if(result.total!==result.passed)process.exitCode=1;
}
main().catch(e=>{console.error(e);process.exitCode=1});
