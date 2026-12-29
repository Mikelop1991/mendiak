const {chromium,webkit}=require('playwright'),assert=require('node:assert/strict'),http=require('node:http'),fs=require('node:fs'),path=require('node:path');
const root=path.resolve(__dirname,'..');
const server=http.createServer((req,res)=>{const u=new URL(req.url,'http://127.0.0.1'),p=path.resolve(root,u.pathname==='/'?'index.html':decodeURIComponent(u.pathname.slice(1)));if(!p.startsWith(root+path.sep)||!fs.existsSync(p)||!fs.statSync(p).isFile()){res.writeHead(404);res.end();return;}const t={'.html':'text/html; charset=utf-8','.js':'application/javascript','.png':'image/png','.jpg':'image/jpeg','.svg':'image/svg+xml','.json':'application/json','.webmanifest':'application/manifest+json'};res.writeHead(200,{'Content-Type':t[path.extname(p)]||'application/octet-stream'});fs.createReadStream(p).pipe(res);});
async function check(browser,base,mobile){
 const context=await browser.newContext({viewport:mobile?{width:390,height:844}:{width:1366,height:900},isMobile:mobile,hasTouch:mobile,acceptDownloads:true});
 const page=await context.newPage(),errors=[];page.on('pageerror',e=>errors.push(e.message));
 await context.route('**/*',async r=>{const u=r.request().url();if(u.includes('/leaflet@1.9.4/dist/'))return r.fulfill({headers:{'Access-Control-Allow-Origin':'*'},path:path.join(root,'node_modules/leaflet/dist/leaflet.'+(u.endsWith('.css')?'css':'js'))});if(u.startsWith(base))return r.continue();if(u.includes('/jspdf@4.2.1/'))return r.fulfill({path:path.join(root,'node_modules/jspdf/dist/jspdf.umd.min.js'),headers:{'Access-Control-Allow-Origin':'*'},contentType:'application/javascript'});if(u.includes('/jspdf-autotable@5.0.9/'))return r.fulfill({path:path.join(root,'node_modules/jspdf-autotable/dist/jspdf.plugin.autotable.min.js'),headers:{'Access-Control-Allow-Origin':'*'},contentType:'application/javascript'});return r.abort();});
 await page.addInitScript(()=>{const d=new Date(),ym=d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0'),f=ym+'-03',g=ym+'-05';
 window.MENDIAK_DEMO={listas:{companeros:['Persona ficticia'],aliasComp:[],aliasMonte:[],aliasProv:[],provincias:['Navarra'],propietario:'Prueba'},salidas:[['M1',f,'','MONTE PRUEBA','Sierra A','Navarra',1200,'','','','',8.5,'Inicio','Persona ficticia','Monte a pie','','Nota'],['M2',g,'','OTRO MONTE','Sierra B','Navarra',1800,'','','','',12,'Inicio','','Monte a pie','','']],coords:[]};
 });
 await page.goto(base);await page.locator('#app .view').first().waitFor();
 if(mobile){
   for(const [width,height] of [[320,568],[375,667],[430,932],[844,390],[390,844]]){
     await page.setViewportSize({width,height});
     for(const y of [0,10000,0]){
       await page.evaluate(y=>window.scrollTo({top:y,behavior:'instant'}),y);
       await page.waitForTimeout(90);
       await page.evaluate(()=>{
         const nav=document.querySelector('nav.tabs'),box=nav.getBoundingClientRect();
         const home=nav.querySelector('button[data-tab]'),icon=home.querySelector('svg').getBoundingClientRect();
         if(Math.abs(box.bottom-innerHeight)>1||box.left!==0||Math.abs(box.right-innerWidth)>1||document.documentElement.scrollWidth>innerWidth) throw Error('Barra o ancho incorrecto '+innerWidth+' '+box.bottom+'/'+innerHeight);
         if(!home.innerText.includes('Inicio')||icon.width<20||icon.top<box.top||!home.contains(document.elementFromPoint(icon.x+10,icon.y+10)))throw Error('Inicio inaccesible');
         for(const btn of nav.querySelectorAll('button[data-tab]'))if(btn.clientHeight<44||btn.scrollWidth>btn.clientWidth+1||btn.scrollHeight>btn.clientHeight+1)throw Error('Botón recortado '+btn.innerText+' '+innerWidth);
       });
     }
   }
   console.log('Barra inferior e Inicio verificados en cinco tamaños');
 }
 await page.locator('.pulso').waitFor();
 assert.equal(await page.evaluate(()=>{
   const lista=()=>S.salidas;
   const n=lista().length, item={...lista()[0],id:'TEST',notas:'alta'};
   const crear={accion:'crear',salida:item};
   aplicarLocal(crear);aplicarLocal(crear);
   if(lista().length!==n+1)return false;
   aplicarLocal({accion:'editar',salida:{...item,notas:'edición'}});
   if(!lista().some(g=>g.id==='TEST'&&g.notas==='edición'))return false;
   aplicarLocal({accion:'borrar',id:'TEST'});
   return lista().length===n;
 }),true);

 assert.equal(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth),true);
 await page.locator('.pulso .activo').first().click();
 await page.waitForFunction(()=>!!S.q);
 await page.locator('.preferencias:visible').click();
 await page.evaluate(()=>{
   const anterior=S.cfg,demo=S.demo,online=S.online;
   try{
     S.cfg={url:'https://script.google.com/macros/s/prueba/exec',k:'clave-ficticia-de-prueba'};
     vAjustes();
     if(document.querySelector('#aK').value||document.querySelector('#app').innerHTML.includes(S.cfg.k))throw Error('Clave visible en Ajustes');
     if(completarClave({url:S.cfg.url,k:''}).k!==S.cfg.k||completarClave({url:S.cfg.url+'2',k:''}).k)throw Error('Reutilización de clave incorrecta');
     S.demo=false;S.online=true;
     Object.defineProperty(navigator,'onLine',{configurable:true,value:false});
     window.dispatchEvent(new Event('offline'));
     if(!document.querySelector('#estadoLocal').textContent.includes('Sin red')||!document.querySelector('#syncPill').textContent.includes('Sin red'))throw Error('Indicador offline');
   }finally{delete navigator.onLine;S.cfg=anterior;S.demo=demo;S.online=online;vAjustes();pintarEstado();}
 });
 await page.locator('#estadoLocal').waitFor();
 for(const modo of ['dark','light','auto']){
   const control=page.locator('[data-modo="'+modo+'"]');
   await control.click();
   assert.equal(await control.getAttribute('aria-pressed'),'true');
   assert.equal(await page.evaluate(()=>document.documentElement.dataset.theme||'auto'),modo);
   assert.equal(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth),true);
 }
 console.log('Navegación y selector de apariencia verificados');
 assert.match(await page.locator('#estadoLocal').textContent(),/pendientes/);
 await page.locator('nav.tabs [data-tab="montes"]').click();
 await page.locator('#planMontes summary').click();await page.locator('#planNombre').fill('Monte pendiente ficticio');await page.locator('#planFecha').fill('2027-01-15');await page.locator('#planForm button[type=submit]').click();
 assert.match(await page.locator('.plan-lista').textContent(),/Monte pendiente ficticio/);await page.locator('[data-plan-ok="0"]').click();await page.waitForFunction(()=>document.querySelector('#planMontes summary').textContent.includes('0 pendientes'));
 await page.locator('[data-plan-ok="0"]').click();await page.locator('[data-plan-del="0"]').click();await page.waitForFunction(()=>document.querySelectorAll('.plan-fila').length===0);
 await page.locator('details').filter({hasText:'Filtros adicionales'}).locator('summary').click();await page.locator('#mSierra').selectOption('Sierra A');await page.waitForFunction(()=>document.querySelectorAll('.mrow').length===1);
 await page.locator('#anioMontes').selectOption({index:1});
 // Proyección de prueba, sin asociar coordenadas a montes del usuario.
 await page.evaluate(()=>{S.coords=S.salidas.map(s=>[s.cumbre,0,0]);});
 await page.locator('[data-v="mapa"]').click();
 await page.locator('.grupoMontes').first().click({timeout:8000});
 assert.equal(await page.locator('.leaflet-popup button').count(),2);
 await page.locator('nav.tabs [data-tab="resumen"]').click();await page.locator('#pdfMontes').waitFor();
 const boton='#pdfMontes';
 const dl=page.waitForEvent('download',{timeout:25000});await page.locator(boton).click();const download=await dl,p=await download.path();const bytes=fs.readFileSync(p);assert.equal(bytes.subarray(0,4).toString(),'%PDF');assert.ok(bytes.length>2000);assert.deepEqual(errors,[]);
 console.log((mobile?'Móvil WebKit':'Escritorio Chromium')+': navegación, funciones nuevas y PDF real ('+bytes.length+' bytes) correctos');assert.deepEqual(errors,[]);await context.close();
}
(async()=>{await new Promise(ok=>server.listen(0,'127.0.0.1',ok));const base='http://127.0.0.1:'+server.address().port+'/';try{for(const [engine,mobile] of [[chromium,false],[webkit,true]]){const b=await engine.launch({headless:true});try{await check(b,base,mobile)}finally{await b.close()}}}finally{server.close()}})().catch(e=>{console.error(e);process.exitCode=1;});
