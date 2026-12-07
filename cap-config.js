const fs=require('fs');
try{
  if(fs.existsSync('capacitor.config.json')){
    const c=JSON.parse(fs.readFileSync('capacitor.config.json','utf8'));
    c.plugins=Object.assign({},c.plugins,{CapacitorHttp:{enabled:true}});
    fs.writeFileSync('capacitor.config.json',JSON.stringify(c,null,2));
  }else if(fs.existsSync('capacitor.config.ts')){
    let t=fs.readFileSync('capacitor.config.ts','utf8');
    t=t.replace(/webDir:\s*'www',?/,"webDir: 'www', plugins: { CapacitorHttp: { enabled: true } },");
    fs.writeFileSync('capacitor.config.ts',t);
  }
}catch(e){console.log(e)}
