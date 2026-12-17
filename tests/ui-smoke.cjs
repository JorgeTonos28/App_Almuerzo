// Prueba visual opcional. Requiere Playwright disponible en PLAYWRIGHT_PATH.
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const assert = require('node:assert/strict');
const { chromium } = require(process.env.PLAYWRIGHT_PATH || 'playwright');
(async()=>{
  const browser=await chromium.launch({channel:'chrome',headless:true});
  const output=fs.mkdtempSync(path.join(os.tmpdir(),'almuerzo-ui-'));
  try {
    const service={paused:true,revision:1,title:'Servicio de almuerzo en pausa',subtitle:'Estamos en vacaciones colectivas',text:'Volveremos a ofrecer almuerzo preempacado al regresar. Gracias por tu comprensión.'};
    const status={service,installed:true,schedulePending:false,appliedAt:Date.now(),monitor:{at:Date.now()},stale:false,test:false,
      due:{date:'2026-12-16',time:Date.now()-3600000},next:{date:'2026-12-17',time:Date.now()+86400000},state:'PARCIAL',
      view:{date:'2026-12-16',count:125,generated:2,sent:1,pending:1,reports:[
        {key:'DEP/A',name:'Departamento de Administración',state:'ENVIADO',attempts:1,recipients:'administracion@example.com',pdf:'test',xlsx:'test',actions:[]},
        {key:'GENERAL',name:'Resumen general',state:'INCIERTO',attempts:1,recipients:'responsables@example.com',pdf:'test',xlsx:'test',actions:[],reconcile:true}
      ]}};
    const initial={ok:true,service,user:{email:'admin@example.com',rol:'ADMIN_GEN',nombre:'Administración'},activeUser:{email:'admin@example.com',rol:'ADMIN_GEN'},dates:[],allOrders:{},chefGame:{}};
    const css=fs.readFileSync('css.html','utf8'), js=fs.readFileSync('js.html','utf8');
    function html(data) {
      return fs.readFileSync('index.html','utf8').replace('<?!= include(\'css\'); ?>',css).replace('<?!= initialDataJson ?>',JSON.stringify(data))
      .replace('<?!= include(\'js\'); ?>',js).replace(/<\?[\s\S]*?\?>/g,'');
    }
    for(const width of [390,720,1024,1440]){
      const page=await browser.newPage({viewport:{width,height:900}});
      const errors=[];page.on('pageerror',e=>errors.push(e.message));
      const mock=`<script>
      { const status=window.__MOCK_STATUS__; const chain=(success)=>new Proxy({},{
        get(_,key){
          if(key==='withSuccessHandler')return fn=>chain(fn);
          if(key==='withFailureHandler')return ()=>chain(success);
          return ()=>{const r=key==='apiHeartbeat'?{count:1,service:status.service}:key==='apiGetCloseStatus'?status:
            key==='apiGetAdminData'?{ok:true,users:[{email:'admin@example.com'}],orders:[],departments:[],config:{},configList:[]}:{};queueMicrotask(()=>success&&success(r));};
        }});
        window.google={script:{get run(){return chain();}}};
      }</script>`;
      await page.setContent(html({ok:true,blocked:true,service}).replace('<head>','<head><script>window.__MOCK_STATUS__='+JSON.stringify(status)+'</script>'+mock),{waitUntil:'networkidle'});
      await page.locator('.pause-card').waitFor();
      assert.equal(await page.locator('header').count(),0);
      assert.equal(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth),true,'pause overflow '+width);
      await page.screenshot({path:path.join(output,'pause-'+width+'.png'),animations:'disabled'});
      await page.goto('about:blank');
      await page.setContent(html(initial).replace('<head>','<head><script>window.__MOCK_STATUS__='+JSON.stringify(status)+'</script>'+mock),{waitUntil:'networkidle'});
      await page.waitForFunction(()=>!!document.querySelector('#app').__vue_app__);
      await page.evaluate(()=>{
        const app=document.querySelector('#app')._vnode.component.proxy;
        app.viewMode='ADMIN';app.adminState.tab='CONFIG';app.ops=window.__MOCK_STATUS__;
        app.serviceDraft={...window.__MOCK_STATUS__.service};app.closeDate='2026-12-16';app.loading=false;
      });
      await page.locator('#service-heading').waitFor();
      await page.waitForFunction(()=>!document.querySelector('#app')._vnode.component.proxy.adminState.loading);
      const overflow = await page.evaluate(()=>[...document.querySelectorAll('body *')].filter(e=>e.getBoundingClientRect().right>innerWidth+1 && getComputedStyle(e).position!=='fixed').map(e=>[e.tagName,e.className,e.getBoundingClientRect().right]).slice(0,12));
      if (await page.evaluate(()=>document.documentElement.scrollWidth>innerWidth)) console.log(overflow);
      await page.screenshot({path:path.join(output,'admin-'+width+'.png'),animations:'disabled'});
      assert.equal(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth),true,'admin overflow '+width);
      await page.locator('#close-heading').scrollIntoViewIfNeeded();
      await page.screenshot({path:path.join(output,'admin-'+width+'.png'),animations:'disabled'});
      assert.deepEqual(errors,[],'Vue errors '+width);
      console.log('OK pause/admin',width);
      await page.close();
    }
    console.log(output);
  }finally{await browser.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});

