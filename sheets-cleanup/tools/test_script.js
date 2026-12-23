// usage: node tools/test_script.js Code.gs rows.json  (loads the .gs file as a script, no Google services needed)
const fs=require('fs'),vm=require('vm');
const code=fs.readFileSync(process.argv[2],'utf8'),m={exports:{}};
vm.runInNewContext(code,{module:m});
const rows=JSON.parse(fs.readFileSync(process.argv[3])).rows.map(r=>r.map(x=>x===null?'':x));
const s=m.exports.cleanRows_(rows).stats;
console.log(JSON.stringify({raw:s.raw,blank:s.blank,duplicates:s.duplicates,unique:s.unique,cancelled:s.cancelled,valid:s.valid,revenue:s.revenue,problems:s.problems.length,byMonth:s.byMonth}));
