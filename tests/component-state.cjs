// Runs the actual React component's handlers with deterministic hook storage.
// This verifies UI state transitions, not browser rendering or download dialogs.
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const {workbook,XLSX}=require('./regression.cjs');
const base=process.env.REVIEW_DEPS||path.resolve('node_modules');
const ts=require(path.join(base,'typescript'));
const root=path.resolve(__dirname,'..');
const compile=s=>ts.transpileModule(s,{compilerOptions:{target:ts.ScriptTarget.ES2022,module:ts.ModuleKind.CommonJS,jsx:ts.JsxEmit.ReactJSX}}).outputText;
const dict={exports:{}};vm.runInNewContext(compile(fs.readFileSync(path.join(root,'app/frequent-name-dictionary.ts'),'utf8')),{exports:dict.exports});
const slots=[];let cursor=0;const blobs=new Map();let id=0;
const hooks={useState(initial){const i=cursor++;if(!(i in slots))slots[i]=initial;return[slots[i],v=>slots[i]=typeof v==='function'?v(slots[i]):v]},useRef(initial){const i=cursor++;return slots[i]??(slots[i]={current:initial})},useMemo(fn){return fn()}};
const exportsObj={};
vm.runInNewContext(compile(fs.readFileSync(path.join(root,'app/page.tsx'),'utf8')),{exports:exportsObj,
 require:n=>n==='react'?hooks:n==='xlsx'?XLSX:n==='./frequent-name-dictionary'?dict.exports:require(path.join(base,n)),
 Blob,TextDecoder,Map,Set,Date,Error,URL:{createObjectURL:b=>{const key='blob:'+id++;blobs.set(key,b);return key},revokeObjectURL:u=>blobs.delete(u)}});
let nodes=[];
function render(){cursor=0;nodes=[];function walk(n){if(Array.isArray(n))n.forEach(walk);else if(n&&typeof n==='object'&&n.props){nodes.push(n);walk(n.props.children)}}walk(exportsObj.default());}
function node(type,predicate=()=>true){return nodes.find(n=>n.type===type&&predicate(n.props));}
const link=()=>node('a',p=>p.download?.endsWith('.xlsx'));
const file=bytes=>({name:'synthetic.xlsx',size:bytes.length,arrayBuffer:async()=>Uint8Array.from(bytes).buffer});
const choose=f=>{node('input',p=>p.type==='file').props.onChange({target:{files:[f]}});render()};
const click=()=>node('button',p=>p.className==='process-button').props.onClick();
const tests=[];function check(name,pass){tests.push({name,pass:!!pass})}
async function main(){
 render();check('No-file processing button disabled',node('button').props.disabled);
 choose(file(workbook([['記録内容'],['山田太郎']])));await click();render();
 check('Success exposes workbook and normal report',link()&&nodes.filter(n=>n.type==='a'&&n.props.download).length===3);
 const reportRows=nodes.filter(n=>n.type==='td').flatMap(n=>n.props.children);
 check('Displayed audit values contain no raw identity',!JSON.stringify(reportRows).includes('山田太郎'));
 node('textarea',p=>p.placeholder?.includes('山田太郎')).props.onChange({target:{value:'山田太郎'}});render();
 check('Changing registration invalidates old downloads',!link()&&!node('a',p=>p.download));
 await click();render();node('input',p=>p.type==='checkbox').props.onChange({target:{checked:false}});render();
 check('Changing detection option invalidates old downloads',!link());
 choose(file(workbook([['記録内容'],['小鳥遊架空様へ説明']])));await click();render();
 check('Pending candidate shows alert and only sensitive review link',!link()&&node('p',p=>p.role==='alert')&&nodes.filter(n=>n.type==='a'&&n.props.download).length===1);
 node('textarea',p=>p.placeholder?.includes('山田太郎')).props.onChange({target:{value:'小鳥遊架空'}});render();await click();render();
 check('Registering unresolved candidate makes export available',!!link());
 let resolve;const delayed=file(workbook([['記録内容'],['変化なし']]));
 const bytes=await delayed.arrayBuffer();delayed.arrayBuffer=()=>new Promise(r=>resolve=r);
 choose(delayed);const running=click();render();
 check('Inputs and button disabled during asynchronous read',nodes.filter(n=>['input','textarea','button'].includes(n.type)).every(n=>n.props.disabled));
 check('Old downloads absent during processing',!link());resolve(bytes);await running;render();
 check('Inputs reenabled after completion',nodes.filter(n=>['input','textarea'].includes(n.type)).every(n=>!n.props.disabled));
 const wb=XLSX.read(workbook([[1]]),{type:'buffer'});wb.Sheets[wb.SheetNames[0]].A1={t:'n',v:2,f:'1+1'};
 choose(file(XLSX.write(wb,{type:'buffer',bookType:'xlsx'})));await click();render();
 check('Failed rerun has alert and no download links',!!node('p',p=>p.role==='alert')&&!node('a',p=>p.download));
 const result={total:tests.length,passed:tests.filter(t=>t.pass).length,tests};
 fs.writeFileSync(path.join(root,'component-state-results.json'),JSON.stringify(result,null,2));console.log(JSON.stringify(result,null,2));
 if(result.passed!==result.total)process.exitCode=1;
}
main().catch(e=>{console.error(e);process.exitCode=1});
