const {spawnSync}=require('node:child_process');
const path=require('node:path');
for(const test of ['regression.cjs','double-check.cjs','edge-cases.cjs','component-state.cjs','typecheck.cjs','build-offline.mjs']) {
 const r=spawnSync(process.execPath,[path.join(__dirname,test)],{stdio:'inherit'});
 if(r.status!==0)process.exit(r.status||1);
}
