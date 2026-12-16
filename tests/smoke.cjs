// Run from repository root with playwright-core installed and CHROME set to a Chromium executable.
const {chromium}=require('playwright-core'), fs=require('node:fs'), assert=require('node:assert/strict');
(async()=>{
 const browser=await chromium.launch({executablePath:process.env.CHROME});
 try {
 for(const width of [1280,832,390,320]){
 const p=await browser.newPage({viewport:{width,height:844}});
 const errors=[];
 p.on('pageerror',e=>errors.push(e.message));
 p.on('console',m=>{if(m.type()==='error') errors.push(m.text())});
 const html=fs.readFileSync('index.html','utf8');
 await p.route('**/*',r=>{
 const u=new URL(r.request().url());
 if(u.hostname==='test.invalid')return r.fulfill(u.pathname.startsWith('/ExpenseReport/vendor/')?{path:'.'+u.pathname.slice(14)}:{contentType:'text/html',body:html.replace(/<script src="[^"]+msal[^>]+><\/script>/,'').replace(/<link [^>]*fontawesome[^>]*>/,'')});
 if(u.href.includes('exceljs')&&process.env.EXCELJS)return r.fulfill({path:process.env.EXCELJS,headers:{'access-control-allow-origin':'*'},contentType:'application/javascript'});
 return u.hostname==='cdn.jsdelivr.net'?r.continue():r.abort();
 });
 await p.addInitScript(()=>{
 window.msal={PublicClientApplication:class{
 constructor(c){window.config=c}
 handleRedirectPromise(){return {account:{username:'test@example.invalid'}}}
 setActiveAccount(a){this.a=a}
 getActiveAccount(){return this.a}
 acquireTokenSilent(o){window.scopes=o.scopes;return {accessToken:'fake'}}
 }};
 window.fetch=async(url,opt={})=>{
 if(url==='fixture')return Response.json(window.fixture);
 if(url==='pdf')return new Response(window.pdf);
 if(!url.startsWith('https://graph.microsoft.com/v1.0/me/drive/')||opt.headers.Authorization!=='Bearer fake')throw Error(url);
 if(url.endsWith('/special/approot'))return Response.json({id:'root',folder:{}},{status:window.denied?404:200});
 if(url.includes('/items/root:/'))return Response.json({id:'folder',folder:{}});
 if(url.includes('/items/folder:/')){window.pdf=opt.body;return Response.json({id:'receipt'})}
 if(url.endsWith('/items/receipt')){
 if(opt.method==='DELETE')window.deleted=true;
 return Response.json({'@microsoft.graph.downloadUrl':'pdf',file:{mimeType:'application/pdf'}})}
 if(!url.includes('/special/approot:/Travail/depenses-travail.json'))throw Error(url);
 if(opt.method==='PUT'){
 if(window.fixture&&opt.headers['If-Match']!==window.tag)return Response.json({},{status:412});
 window.fixture=JSON.parse(opt.body);window.tag=crypto.randomUUID();
 }
 return Response.json({eTag:window.tag,'@microsoft.graph.downloadUrl':'fixture'},{status:window.fixture?200:404})
 };
 });
 await p.goto('https://test.invalid/ExpenseReport/');
 console.log(width,errors,await p.locator('#auth-error').textContent());
 await p.waitForFunction(()=>dataReady,null,{timeout:3000});
 assert.equal(await p.locator('#app-title').innerText(),'Dépenses NFOE');
 await p.emulateMedia({colorScheme:'dark'});
 await p.waitForSelector('html[data-theme=dark]',{timeout:2000});
 assert.equal(await p.locator('html').getAttribute('data-theme'),'dark');
 const toggle=p.locator('#app-header .theme-toggle');
 await toggle.click();
 assert.equal(await p.locator('html').getAttribute('data-theme'),'light');
 await toggle.click();
 await p.emulateMedia({colorScheme:'light'});
 await p.reload();await p.waitForFunction(()=>dataReady);
 assert.equal(await p.locator('html').getAttribute('data-theme'),'dark');

 await p.evaluate(async()=>{
 const check=(v,msg)=>{if(!v)throw Error(msg)};
 check(config.auth.authority.endsWith('/common')&&config.auth.clientId==='888ceecf-6c9b-4345-9e96-56c0a2eea0d3'&&scopes.join()==='Files.ReadWrite.AppFolder','auth');
 check(document.body.dataset.mode==='work'&&!expenses.length&&document.documentElement.scrollWidth<=innerWidth,'layout');
 {window.denied=true;await loadData().then(()=>{throw Error('drive')},e=>check(e.status===404,'drive'));window.denied=false}
 check($('exp-type').options.length===19,'categories');
 check(Array.from($('exp-type').options,o=>o.value).join('|')==="Stationnement / Parking|Parcometre / Parking Meter|Hébergement / Accomodation|Repas / Meals|Pourboire / Tips|Taxi|Location Voiture / Car Rental|Kilométrage / Mileage|Frais essence / Fuel expense|Déplacement (avion - train) / Travel|Achat de livres / Books|Autres avantages|Divers / Miscellaneous|Formation|Frais gym ou activité sportive|Internet à la maison / Internet at home|Metro / Autobus|OAQ|Téléphone (cellulaire) / Telephone",'category order');
 buildTypeSelect('Repas / Meals');check(tipAllowed(),'tip');
 buildTypeSelect();check($('exp-type').options.length===19,'reset');
 kmRates['2026']=0.8;
 check(annualKmRate('2026')===0.8,'km');
 const taxes=taxBreakdown(124.98,10,'qc');
 check(taxes.subtotal===100&&taxes.tps===5&&taxes.tvq===9.98,'tax and tip');
 $('exp-type').value=KM;$('exp-date').value='2026-01-02';$('exp-km').value='10';applyModes();
 check($('exp-amount').value==='8.00','distance');
 $('exp-type').value='Repas / Meals';$('exp-currency').value='USD';$('exp-payment').value='cash';$('exp-usd').value='10';$('exp-rate').value='1.35';applyModes();
 check($('exp-amount').value==='13.50','currency');
 events=['R1'];projects=['P1'];expenses=[{id:'1',date:'2026-01-02',type:KM,km:10,kmRate:0.8,desc:'Test',event:'R1',project:'P1',amount:8,percent:100,currency:'CAD',payment:'card'}];
 await saveData();expenses[0].desc='Edit';paid.R1='2026-01-03';await saveData();await loadData();
 check(expenses[0].desc==='Edit'&&paid.R1&&projects[0]==='P1','edit');
 window.tag='changed';await saveData().then(()=>{throw Error('overwrite')},e=>check(e.status===412,'conflict'));await loadData();
 const canvas=document.createElement('canvas');
 const file=new File([await new Promise(r=>canvas.toBlob(r))],'test.png',{type:'image/png'});
 const pdfFile=await prepareReceipt(file);
 const receipt=await uploadReceipt(pdfFile,'Test.pdf','1','test.png');
 check(new TextDecoder().decode((await fetchReceipt(receipt.photoId)).buf).startsWith('%PDF-'),'pdf');
 expenses[0].receipts=[receipt];await saveData();
 const files=await buildAccountBackup('Test','2026-01-03',()=>{});
 const zip=await JSZip.loadAsync(await files.find(([n])=>n.endsWith('.zip'))[1].arrayBuffer(),{checkCRC32:true});
 const manifest=JSON.parse(await zip.file('manifeste.json').async('string'));
 check(Object.keys(manifest.dataFiles).join()==='Travail'&&JSON.parse(await zip.file(manifest.dataFiles.Travail).async('string')).expenses.length===1,'zip');
 check(manifest.receipts.length===1,'receipt');
 for(const [path,hash] of Object.entries(manifest.sha256)){
 const digest=await crypto.subtle.digest('SHA-256',await zip.file(path).async('arraybuffer'));
 check(Array.from(new Uint8Array(digest),v=>v.toString(16).padStart(2,'0')).join('')===hash,'checksum');
 }
 const wb=new ExcelJS.Workbook();await wb.xlsx.load(await files.find(([n])=>n.endsWith('.xlsx'))[1].arrayBuffer());
 check(wb.worksheets.length===1&&wb.getWorksheet('Travail').rowCount>1,'excel');
 expenses=[];await saveData();await deleteReceipt(receipt.photoId);await loadData();check(window.deleted&&!expenses.length,'delete');
 });
 assert.deepEqual(errors,[]);console.log(width,'PASS');await p.close();
 }
 }finally{await browser.close()}
})();
