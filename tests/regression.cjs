// Synthetic workbooks only. Executes the actual page's processFile implementation.
const fs = require('node:fs');
const path = require('node:path');
const base = process.env.REVIEW_DEPS || path.resolve('node_modules');
const ts = require(path.join(base, 'typescript'));
const XLSX = require(path.join(base, 'xlsx'));
const root = path.resolve(__dirname, '..');
const compile = text => ts.transpileModule(text, {compilerOptions:{target:ts.ScriptTarget.ES2022,module:ts.ModuleKind.CommonJS}}).outputText;
const dictSource = fs.readFileSync(path.join(root,'app/frequent-name-dictionary.ts'),'utf8');
const dict = new Function(compile(dictSource.replaceAll('export const','const'))+'; return { FREQUENT_SURNAMES,FREQUENT_GIVEN_NAMES,NAME_DICTIONARY_INFO };')();
async function run(source, bytes, name, options={}) {
  source=source.replaceAll('\r\n','\n');
  const prefix=source.slice(0,source.indexOf('export default function Home()')).replace(/^import .*;\r?\n/gm,'');
  const body=source.slice(source.indexOf('  const updateCell ='),source.indexOf('\n  return (\n    <main>'));
  const state={}; const blobs=new Map(); let id=0;
  const env={XLSX,...dict,file:{name,arrayBuffer:async()=>Uint8Array.from(bytes).buffer}, residentNames:'',staffNames:'',organizationNames:'',extraWords:'',toggles:{contacts:true,addresses:true,headers:true,roleNames:true},downloadUrl:null,reportUrl:null,removalUrl:null,Blob,TextDecoder,
    preserveWords:'',runVersion:{current:0},URL:{createObjectURL:b=>{const key='blob:'+id++;blobs.set(key,b);return key},revokeObjectURL:()=>{}},...options};
  for(const key of ['Processing','Error','Audit','Removals','DownloadUrl','ReportUrl','RemovalUrl','OutputName']) env['set'+key]=v=>{state[key]=v};
  const fn = new Function(...Object.keys(env),compile(prefix+body)+';return processFile();');
  await fn(...Object.values(env));
  if(state.DownloadUrl) {
    state.outputBytes=Buffer.from(await blobs.get(state.DownloadUrl).arrayBuffer());
    state.workbook=XLSX.read(state.outputBytes,{type:'buffer',raw:true,cellHTML:true});
  }
  if(state.ReportUrl) state.report=await blobs.get(state.ReportUrl).text();
  if(state.RemovalUrl) state.sensitiveReport=await blobs.get(state.RemovalUrl).text();
  return state;
}
function workbook(rows,sheet='記録'){const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(rows),sheet);return XLSX.write(wb,{type:'buffer',bookType:'xlsx'});}
const headers=['日付','開始','終了','','ﾀｲﾄﾙ','主','副','水分','尿','便','体温','血圧','脈拍','入浴','記録内容','記録者'];
const row=(text,recorder)=>['9月1日','0:00','0:00','','状態観察','','',120,'','','36.5','','','',text,recorder];
const textCases=['同様','いつもと同様に過ごす','様子','いつもと同じ様子です','普段の様な状態','お母さんが面会','お父さんへ連絡','娘様が面会','息子様へ説明','長女様と話す','コーヒー 牛乳','普通便 少量','白米 味噌汁','清水摂取','山田様が面会','佐藤花子','田中 太郎'];
async function main(){
  const src=fs.readFileSync(process.argv[2]||path.join(root,'app/page.tsx'),'utf8').replaceAll('\r\n','\n');
  const results=[];
  for(const enc of ['cp932','utf8','utf8bom']) {
    const s=await run(src,fs.readFileSync(path.join(root,'tests',`synthetic_${enc}.csv`)),`synthetic_${enc}.csv`);
    const ws=s.workbook?.Sheets[s.workbook.SheetNames[0]];
    results.push({test:'CSV '+enc,pass:!!ws&&headers.every((h,i)=>(ws[XLSX.utils.encode_cell({r:0,c:i})]?.v??'')===h)&&['P3','P4','P5'].every(c=>/^職員\d+$/.test(ws[c]?.v)),error:s.Error,headers:ws?headers.map((_,i)=>ws[XLSX.utils.encode_cell({r:0,c:i})]?.v??''):null,recorders:ws?['P3','P4','P5'].map(c=>ws[c]?.v):null});
  }
  for(const text of textCases){
    const s=await run(src,workbook([['記録内容'],[text],['山田太郎']], '山田太郎'),'架空_山田太郎.xlsx');
    const ws=s.workbook?.Sheets[s.workbook.SheetNames[0]]; const out=ws?.A2?.v;
    const isName=['山田様が面会','佐藤花子','田中 太郎'].includes(text);
    results.push({test:'TEXT '+text,pass:isName?!!out&&out!==text:out===text,before:text,after:out??null,error:s.Error});
  }
  const s=await run(src,workbook([['記録内容'],['山田様が面会']], '山田太郎'),'山田太郎.xlsx');
  results.push({test:'Sheet names and output filename',pass:!!s.workbook&&!JSON.stringify(s.workbook.SheetNames).includes('山田')&&!s.OutputName.includes('山田')&&!s.report.includes('山田'),sheets:s.workbook?.SheetNames,output:s.OutputName});
  const zero=await run(src,workbook([['記録内容'],['変化なし']], 'Sheet001'),'synthetic.xlsx');
  results.push({test:'Zero name detections still produce review output',pass:!!zero.workbook,error:zero.Error});
  const exact=await run(src,workbook([['記録内容'],['小鳥遊架空様へ説明。娘様が面会。']]),'synthetic.xlsx',{residentNames:'小鳥遊架空'});
  results.push({test:'Registered rare name and family term',pass:exact.workbook?.Sheets[exact.workbook.SheetNames[0]].A2.v==='利用者001様へ説明。娘様が面会。'});
  const svc=await run(src,workbook([headers,Array(16).fill(''),row('コーヒー,牛乳\n様子に変化なし','架空甲'),row('同様','架空乙'),row('娘様が面会','架空甲')]),'synthetic.xlsx');
  const sw=svc.workbook?.Sheets[svc.workbook.SheetNames[0]];
  results.push({test:'XLSX SVC column, blank row, care text, consistent ID',pass:!!sw&&/^職員\d+$/.test(sw.P3?.v)&&sw.P3.v===sw.P5?.v&&sw.P3.v!==sw.P4?.v&&sw.O3?.v==='コーヒー,牛乳\n様子に変化なし'&&sw.H3?.v===120});
  const quoted='\uFEFF'+XLSX.utils.sheet_to_csv(XLSX.utils.aoa_to_sheet([headers,row('コーヒー,牛乳\n様子に変化なし','架空甲')]));
  const q=await run(src,Buffer.from(quoted,'utf8'),'synthetic.csv');
  const qw=q.workbook?.Sheets[q.workbook.SheetNames[0]];
  results.push({test:'CSV quoted comma and embedded newline',pass:qw?.O2?.v==='コーヒー,牛乳\n様子に変化なし'&&qw?.P2?.v==='職員001'});
  const multi=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(multi,XLSX.utils.aoa_to_sheet([['記録内容'],['変化なし']]),'山田太郎');
  XLSX.utils.book_append_sheet(multi,XLSX.utils.aoa_to_sheet([['記録内容'],['娘様が面会']]),'Sheet001');
  const ms=await run(src,XLSX.write(multi,{type:'buffer',bookType:'xlsx'}),'synthetic.xlsx');
  results.push({test:'Sheet rename collision preserves both sheets',pass:ms.workbook?.SheetNames.join(',')==='Sheet001,Sheet002'&&ms.workbook.Sheets.Sheet001.A2.v==='変化なし'&&ms.workbook.Sheets.Sheet002.A2.v==='娘様が面会'});
  multi.Sheets['山田太郎'].B2={t:'n',f:'1+1',v:2};multi.Sheets['山田太郎']['!ref']='A1:B2';
  const formula=await run(src,XLSX.write(multi,{type:'buffer',bookType:'xlsx'}),'synthetic.xlsx');
  results.push({test:'Formula input fails explicitly before renaming',pass:!formula.workbook&&formula.Error.startsWith('数式')});
  const unknown=await run(src,workbook([['記録内容'],['小鳥遊架空様へ説明']]),'synthetic.xlsx');
  results.push({test:'Unregistered rare honorific name blocks export for review',pass:!unknown.workbook&&unknown.Error.includes('未確定候補')&&unknown.sensitiveReport.includes('小鳥遊架空')});
  const result={source:process.argv[2]||'app/page.tsx',total:results.length,passed:results.filter(r=>r.pass).length,results};
  fs.writeFileSync(process.argv[3]||path.join(root,'test-results.json'),JSON.stringify(result,null,2));
  console.log(JSON.stringify({source:result.source,total:result.total,passed:result.passed,failures:results.filter(r=>!r.pass),limitations:results.filter(r=>r.limitation)},null,2));
  if(results.some(r=>!r.pass&&!r.limitation))process.exitCode=1;
}
module.exports={run,workbook,XLSX,headers,row};
if(require.main===module) main().catch(e=>{console.error(e);process.exitCode=1});
