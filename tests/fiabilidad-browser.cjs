const {chromium,webkit}=require('playwright'),assert=require('node:assert/strict'),http=require('node:http'),fs=require('node:fs'),path=require('node:path');
const root=path.resolve(__dirname,'..');
const server=http.createServer((req,res)=>{const u=new URL(req.url,'http://127.0.0.1'),p=path.resolve(root,u.pathname==='/'?'index.html':decodeURIComponent(u.pathname.slice(1)));if(!p.startsWith(root+path.sep)||!fs.existsSync(p)||!fs.statSync(p).isFile()){res.writeHead(404);res.end();return;}const t={'.html':'text/html; charset=utf-8','.js':'application/javascript','.png':'image/png','.jpg':'image/jpeg','.svg':'image/svg+xml','.json':'application/json','.webmanifest':'application/manifest+json'};res.writeHead(200,{'Content-Type':t[path.extname(p)]||'application/octet-stream'});fs.createReadStream(p).pipe(res);});
async function check(browser,base,mobile){
 const context=await browser.newContext({viewport:mobile?{width:390,height:844}:{width:1366,height:900},isMobile:mobile,hasTouch:mobile,acceptDownloads:true});
 const page=await context.newPage(),errors=[];page.on('pageerror',e=>errors.push(e.message));
 await context.route('**/*',async r=>{const u=r.request().url();if(u.startsWith(base))return r.continue();if(u.includes('/jspdf/2.5.1/'))return r.fulfill({path:path.join(root,'node_modules/jspdf/dist/jspdf.umd.min.js'),contentType:'application/javascript'});if(u.includes('/jspdf-autotable/3.8.2/'))return r.fulfill({path:path.join(root,'node_modules/jspdf-autotable/dist/jspdf.plugin.autotable.min.js'),contentType:'application/javascript'});return r.abort();});
 await page.addInitScript(()=>{const d=new Date(),ym=d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0'),f=ym+'-03',g=ym+'-05';
 window.MENDIAK_DEMO={listas:{companeros:['Persona ficticia'],aliasComp:[],aliasMonte:[],aliasProv:[],provincias:['Navarra'],propietario:'Prueba'},salidas:[['M1',f,'','MONTE PRUEBA','Sierra A','Navarra',1200,'','','','',8.5,'Inicio','Persona ficticia','Monte a pie','','Nota'],['M2',g,'','OTRO MONTE','Sierra B','Navarra',1800,'','','','',12,'Inicio','','Monte a pie','','']],coords:[]};
 });
 await page.goto(base);await page.locator('#app .view').first().waitFor();
 await page.locator('nav.tabs [data-tab="montes"]').click();
 await page.locator('#planMontes summary').click();await page.locator('#planNombre').fill('Monte pendiente ficticio');await page.locator('#planFecha').fill('2027-01-15');await page.locator('#planForm button[type=submit]').click();
 assert.match(await page.locator('.plan-lista').textContent(),/Monte pendiente ficticio/);await page.locator('[data-plan-ok="0"]').click();await page.waitForFunction(()=>document.querySelector('#planMontes summary').textContent.includes('0 pendientes'));
 await page.locator('[data-plan-ok="0"]').click();await page.locator('[data-plan-del="0"]').click();await page.waitForFunction(()=>document.querySelectorAll('.plan-fila').length===0);
 await page.locator('details').filter({hasText:'Filtros adicionales'}).locator('summary').click();await page.locator('#mSierra').selectOption('Sierra A');await page.waitForFunction(()=>document.querySelectorAll('.mrow').length===1);
 await page.locator('nav.tabs [data-tab="resumen"]').click();await page.locator('#pdfMontes').waitFor();
 const boton='#pdfMontes';
 const dl=page.waitForEvent('download',{timeout:25000});await page.locator(boton).click();const download=await dl,p=await download.path();const bytes=fs.readFileSync(p);assert.equal(bytes.subarray(0,4).toString(),'%PDF');assert.ok(bytes.length>2000);assert.deepEqual(errors,[]);
 console.log((mobile?'Móvil WebKit':'Escritorio Chromium')+': navegación, funciones nuevas y PDF real ('+bytes.length+' bytes) correctos');await context.close();
}
(async()=>{await new Promise(ok=>server.listen(0,'127.0.0.1',ok));const base='http://127.0.0.1:'+server.address().port+'/';try{for(const [engine,mobile] of [[chromium,false],[webkit,true]]){const b=await engine.launch({headless:true});try{await check(b,base,mobile)}finally{await b.close()}}}finally{server.close()}})().catch(e=>{console.error(e);process.exitCode=1;});
