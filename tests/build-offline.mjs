import fs from 'node:fs';
import {createHash} from 'node:crypto';
import path from 'node:path';
import {fileURLToPath,pathToFileURL} from 'node:url';
const base=process.env.REVIEW_DEPS||path.resolve('node_modules');
const root=path.resolve(path.dirname(fileURLToPath(import.meta.url)),'..');
const {build}=await import(pathToFileURL(path.join(base,'vite/dist/node/index.js')));
const {default:react}=await import(pathToFileURL(path.join(base,'@vitejs/plugin-react/dist/index.js')));
const {default:tailwind}=await import(pathToFileURL(path.join(base,'@tailwindcss/postcss/dist/index.mjs')));
const result=await build({root:path.join(root,'preview'),configFile:false,plugins:[react()],
 define:{'process.env.NODE_ENV':JSON.stringify('production')},
 css:{postcss:{plugins:[tailwind({base:root})]}},
 resolve:{alias:{'tailwindcss':path.join(base,'tailwindcss/index.css'),'react-dom':path.join(base,'react-dom'),'react':path.join(base,'react'),'xlsx':path.join(base,'xlsx/xlsx.mjs')}},
 build:{write:false,lib:{entry:path.join(root,'preview/main.tsx'),name:'CareReview',formats:['iife']}}});
const files=result.output??result[0].output;
const script=files.filter(f=>f.type==='chunk').map(f=>f.code).join('\n').replaceAll('/licenses/IPADIC.txt','#license');
const css=files.filter(f=>f.type==='asset'&&f.fileName.endsWith('.css')).map(f=>f.source).join('\n');
const license=fs.readFileSync(path.join(root,'IPADIC.txt'),'utf8').replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;');
const safeScript=script.replaceAll('</script','<\\/script');
const scriptHash=createHash('sha256').update(safeScript).digest('base64');
const csp="default-src 'none'; script-src 'sha256-"+scriptHash+"'; style-src 'unsafe-inline'; img-src data: blob:; connect-src 'none'; font-src data:; base-uri 'none'; form-action 'none'; object-src 'none'; worker-src 'none'";
const html='<!doctype html><html lang="ja"><head><meta charset="UTF-8"><meta http-equiv="Content-Security-Policy" content="'+csp+'"><meta name="referrer" content="no-referrer"><meta name="viewport" content="width=device-width,initial-scale=1"><title>介護記録の匿名化ツール</title><style>'+css+'</style></head><body><div id="root"></div><details id="license"><summary>IPADIC license</summary><pre>'+license+'</pre></details><script>'+safeScript+'</script></body></html>';
fs.mkdirSync(path.join(root,'dist'),{recursive:true});
fs.writeFileSync(path.join(root,'dist/index.html'),html);
fs.writeFileSync(path.join(root,'dist/.nojekyll'),'');
console.log('Production static app built:',Buffer.byteLength(html),'bytes; connect-src none; script SHA256:',scriptHash);
