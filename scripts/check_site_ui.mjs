// Headless browser checks for the published static UI. Run after build_site.py.
import { chromium } from 'playwright';
import assert from 'node:assert/strict';
import { createServer } from 'node:http';
import { readFile } from 'node:fs/promises';
import { resolve, extname, sep } from 'node:path';

const root=resolve(process.argv[2] || '_site');
const types={'.html':'text/html; charset=utf-8','.js':'text/javascript; charset=utf-8','.json':'application/json; charset=utf-8','.svg':'image/svg+xml'};
const server=createServer(async(req,res)=>{
  try{
    const path=resolve(root,'.'+new URL(req.url,'http://localhost').pathname.replace(/\/$/,'/index.html'));
    if(!path.startsWith(root+sep))throw Error('Invalid path');
    const data=await readFile(path);
    res.writeHead(200,{'Content-Type':types[extname(path)]||'application/octet-stream'});res.end(data);
  }catch{res.writeHead(404);res.end();}
});
await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
let browser;
try{
  browser=await chromium.launch({headless:true});
  const page=await browser.newPage({viewport:{width:1440,height:900}});
  const errors=[];page.on('pageerror',e=>errors.push(e.message));
  await page.goto('http://127.0.0.1:'+server.address().port+'/');
  await page.locator('.kpi').first().waitFor();
  assert.equal(await page.locator('.kpi').count(),20);
  assert.equal(await page.locator('#department option').count(),21);
  await page.locator('#page-size').selectOption('50');
  assert.equal(await page.locator('.kpi').count(),50);
  await page.locator('#next').click();
  assert.equal(await page.locator('.kpi').count(),50);
  await page.locator('#page-size').selectOption('all');
  assert.equal(await page.locator('.kpi').count(),158);
  await page.locator('#page-size').selectOption('20');
  await page.locator('#query').fill('PROD_OEE');
  assert.equal(await page.locator('.kpi').count(),1);
  await page.locator('.kpi summary').click();
  assert.equal(await page.locator('.kpi[open] .field').count(),9);
  await page.locator('#lang').click();
  assert.equal(await page.locator('html').getAttribute('dir'),'rtl');
  assert.match(await page.locator('.kpi summary').innerText(),/ماهانه غیرقابل تجمیع/);
  await page.locator('#query').fill('');
  await page.locator('#department').selectOption('PROD');
  assert.ok(await page.locator('.kpi').count()>0);
  await page.locator('#department').selectOption('');
  await page.locator('#theme').click();
  for(const width of [1440,1024,768,375,320]){
    await page.setViewportSize({width,height:900});
    assert.ok(await page.evaluate(()=>document.documentElement.scrollWidth<=window.innerWidth+1),'RTL overflow at '+width);
  }
  await page.locator('#lang').click();
  assert.equal(await page.locator('html').getAttribute('dir'),'ltr');
  for(const width of [1440,1024,768,375,320]){
    await page.setViewportSize({width,height:900});
    assert.ok(await page.evaluate(()=>document.documentElement.scrollWidth<=window.innerWidth+1),'LTR overflow at '+width);
  }
  assert.equal(await page.locator('#download-grid a').count(),7);
  assert.equal(errors.length,0,errors.join('; '));
  console.log('Browser UI checks passed: search, pagination, details, language, viewport reflow, downloads.');
}finally{
  if(browser)await browser.close();
  await new Promise(resolve=>server.close(resolve));
}
