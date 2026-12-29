(function(){
'use strict';
// Deskew each ruled row independently. No photos leave this browser.
function canvas(w,h){
  const c=document.createElement('canvas');c.width=w;c.height=h;return c;
}
function prepare(src){
  const w=900,h=Math.round(w*src.height/src.width),probe=canvas(w,h),ctx=probe.getContext('2d');
  ctx.drawImage(src,0,0,w,h);
  const px=ctx.getImageData(0,0,w,h).data;
  function marks(a,b){
    const points=[],mid=(a+b)/2;
    for(let x=a;x<b;x+=2)for(let y=4;y<h-4;y++){
      const i=(y*w+x)*4;
      if(Math.min(px[i-4*w*3],px[i+4*w*3])-px[i]>30)points.push([x-mid,y]);
    }
    const hits=new Uint16Array(h),candidates=[];
    for(let slope=-.18;slope<.181;slope+=.005){
      hits.fill(0);
      for(const [x,y] of points)hits[Math.round(y-slope*x)]++;
      for(let y=2;y<h-2;y++){
        const score=hits[y]+hits[y-1]+hits[y+1];
        if(score>(b-a)*.34)candidates.push({score,y,slope});
      }
    }
    const peaks=[];
    for(const k of candidates.sort((a,b)=>b.score-a.score))if(!peaks.some(p=>Math.abs(p.y-k.y)<22))peaks.push(k);
    return peaks.sort((a,b)=>a.y-b.y);
  }
  const left=marks(80,380),right=marks(520,820);
  const rules=[];
  for(const l of left){
    const r=right.filter(k=>Math.abs(k.y-l.y)<85).sort((a,b)=>Math.abs(a.y-l.y-220*(a.slope+l.slope))-Math.abs(b.y-l.y-220*(b.slope+l.slope)))[0];
    if(!r||rules.some(p=>Math.abs(p.r.y-r.y)<20)||Math.abs(r.y-l.y-220*(r.slope+l.slope))>17)continue;
    rules.push({l,r,y:(l.y+r.y)/2});
  }
  while(rules.length>2&&rules.at(-1).y-rules.at(-2).y>155)rules.pop();
  if(rules.length<3||rules.length>55) return null;
  const last=rules.at(-1);
  const bands=[[Math.max(0,rules[0].y-160),rules[0].y-4]];
  for(let i=1;i<rules.length-1;i++){
    const a=rules[i],b=rules[i+1];
    if(b.y-a.y>24&&b.y-a.y<150)bands.push([a.y+5,b.y-4,a,b]);
  }
  bands.push([last.y+4,Math.min(h,last.y+85)]);
  const c=canvas(2050,Math.ceil(bands.reduce((s,[a,b])=>s+2*(b-a)+48,0))),g=c.getContext('2d');
  g.fillStyle='#fff';g.fillRect(0,0,c.width,c.height);
  let y=20;
  // Piecewise interpolation follows the curve near the book spine.
  const offset=(p,x)=>x<230?p.l.y-p.y+(x-230)*p.l.slope:x>670?p.r.y-p.y+(x-670)*p.r.slope:(p.r.y-p.l.y)*(x-450)/440;
  for(const [a,b,l,r] of bands){
    const scale=src.width/w,t=l||((y===20)?rules[0]:last);
    for(let x=0;x<w;x+=5){
      const dy=r?(offset(l,x)+offset(r,x))/2:offset(t,x);
      g.drawImage(src,x*scale,(a+dy)*scale,5*scale,(b-a)*scale,125+2*x,y,10,2*(b-a));
    }
    y+=(b-a)*2+48;
  }
  const buf=g.getImageData(0,0,c.width,c.height);
  for(let i=0;i<buf.data.length;i+=4)buf.data[i]=buf.data[i+1]=buf.data[i+2]=(buf.data[i+1]-125)*1.9+128;
  g.putImageData(buf,0,0);
  return c;
}
const base=new URL('receipt-ocr/',document.currentScript.src).href;
function parseText(s){
  const result=[];
  const clean=s.replace(/([ก-๙])\s+(?=[ก-๙])/g,'$1').replace(/[๐-๙]/g,c=>String(c.charCodeAt(0)-3664));
  const doc=clean.match(/\b(\d(?: *\d){9})\b/)?.[1].replace(/\s/g,'')||'';
  const footer=clean.match(/(?:รวมทั้งหมด|รวม)\s*(\d+)\s*รายการ[^\n]*?(\d[\d,]*\.\d{2})/);
  for(const raw of clean.split('\n')){
    const dm=/\b(\d{1,2})\/(\d{1,2})\/(20\d\d|25\d\d)\b/.exec(raw);
    if(!dm)continue;
    const left=raw.slice(0,dm.index),rest=raw.slice(dm.index+dm[0].length);
    const ident=left.match(/(?:^|\s)(\d{1,3})[.,)]?\s+(\d{4,9})\s+/);
    if(!ident)continue;
    const body=left.slice(ident.index+ident[0].length);
    const packs=[...body.matchAll(/(\d{1,6})\s*[×xX%]\s*(\d{1,6})/g)];
    const pack=packs.at(-1);
    let name=body.slice(0,packs[0]?.index??body.length).trim().replace(/[\s/~=‘“”|]+$/,'').replace(/\s+(?:Y|P|ra|if|Fil|Oxi|wae 1000)$/,'').trim();
    const tail=pack?body.slice(pack.index+pack[0].length):body;
    const lot=tail.match(/(?:^|\s)([a-zA-Z0-9][\w.\/-]{2,})[.,]?\s*[^\w]*$/)?.[1]?.replace(/[.,]$/,'')||'';
    const nums=rest.replace(/,/g,'').match(/\d+\.\d{2}\b/g)||[];
    const unitPrice=nums[0]||'',a=Number(pack?.[1]),m=Number(pack?.[2]);
    const exact=nums.length>1?nums.at(-1):'';
    const estimate=(!exact&&a>0&&m>0&&Number(unitPrice)>0)?(a*m*Number(unitPrice)).toFixed(2):'';
    const expiry=String(+dm[3]>2400?+dm[3]-543:+dm[3])+'-'+dm[2].padStart(2,'0')+'-'+dm[1].padStart(2,'0');
    result.push({seq:+ident[1],inv:ident[2],name,lotNo:lot,expiry,raw,pack:pack?a+' × '+m:'',a,m,total:exact||estimate,estimate:!exact});
  }
  return {doc,rows:result,count:footer?Number(footer[1]):0,total:footer?footer[2].replace(/,/g,''):''};
}
// Recognize the isolated lot column a second time with a restricted alphabet.
// Keep each crop tied to its original line by position, even if one is unreadable.
async function readLots(w,src,blocks,parsed){
  const parts=[];
  for(const block of blocks||[])for(const p of block.paragraphs||[])for(const line of p.lines||[]){
    const date=line.words.findIndex(x=>/\d{2}\/\d{2}\/20/.test(x.text));
    if(date<1)continue;
    const v=line.words[date-1];
    const row=parsed.rows.find(x=>x.raw.includes(line.words[date].text)&&line.text.includes(x.inv));
    if(!row||!/\d/.test(v.text)||v.bbox.x1-v.bbox.x0>255)continue;
    parts.push({box:v.bbox,row});
  }
  if(!parts.length)return;
  const image=canvas(580,parts.length*106),ctx=image.getContext('2d');
  ctx.fillStyle='white';ctx.fillRect(0,0,image.width,image.height);
  parts.forEach(({box:{x0,y0,x1,y1}},i)=>{
    const width=x1-x0+8,height=y1-y0+10;
    ctx.drawImage(src,x0-4,y0-5,width,height,20,106*i+10,width*2,height*2);
  });
  await w.setParameters({tessedit_char_whitelist:'0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZx-'});
  try{
    const scan=(await w.recognize(image,{}, {blocks:true,text:true})).data;
    for(const block of scan.blocks||[])for(const p of block.paragraphs||[])for(const line of p.lines||[]){
      const i=Math.floor((line.bbox.y0+line.bbox.y1)/212),v=line.text.trim(),x=parts[i]?.row;
      if(!x||!/^[-A-Zx0-9]{3,30}$/.test(v)||Math.abs(x.lotNo.length-v.length)>2)continue;
      if(x.lotNo!==v)x.uncertain=true;
      x.lotNo=v;
    }
  }finally{await w.setParameters({tessedit_char_whitelist:''})}
}
async function readPages(pages,progress,aborted){
  if(!window.Tesseract){
    await new Promise((ok,fail)=>{
      const el=document.createElement('script');el.src=base+'tesseract.min.js';el.onload=ok;el.onerror=()=>fail(Error('โหลดเครื่องมืออ่านภาพไม่สำเร็จ'));document.head.append(el);
    });
  }
  let w,current='';
  try{
    const work=async lang=>{
      if(w)await w.terminate();
      w=await Tesseract.createWorker(lang,1,{workerPath:base+'worker.min.js',corePath:base+'tesseract-core-lstm.wasm.js',langPath:base,gzip:false,logger:m=>{
        if(m.status==='recognizing text'&&!aborted())progress(current+' · '+Math.round(m.progress*100)+'%');
      }});
    };
    const results=[];
    for(const lang of ['eng','eng+tha']){
      if(aborted())return [];
      progress('กำลังโหลดตัวอ่าน'+(lang==='eng'?'เลขล็อตและยอดเงิน':'ชื่อภาษาไทย'));
      await work(lang);
      for(let i=0;i<pages.length;i++){
        if(aborted())return [];
        current=(lang==='eng'?'อ่านตาราง':'ทวนชื่อและยอดท้ายใบ')+' หน้า '+(i+1)+' / '+pages.length;
        progress(current);
        const im=new Image();im.src=pages[i].url;await im.decode();
        if(im.height>im.width*4||im.width>im.height*4)throw Error('กรุณาใช้ภาพเอกสารเต็มหน้า');
        let c=prepare(im);
        if(!c){c=canvas(1900,Math.round(im.height*1900/im.width));c.getContext('2d').drawImage(im,0,0,c.width,c.height)}
        const response=(await w.recognize(c,{},{text:true,blocks:lang==='eng'})).data;
        const parsed=parseText(response.text);
        if(lang==='eng')await readLots(w,c,response.blocks,parsed);
        c.width=c.height=1;
        if(lang==='eng'){results.push(parsed);continue}
        const r=results[i];r.doc=r.doc||parsed.doc;r.count=parsed.count;r.total=parsed.total;
        for(const v of parsed.rows){
          const x=r.rows.find(x=>x.seq===v.seq);
          if(!x){r.rows.push(v);continue}
          if(/[ก-๙]{3}/.test(v.name)&&!(/^[A-Z]{3}/.test(x.name)))x.name=v.name;
          if(x.estimate&&!v.estimate){x.total=v.total;x.estimate=false}
          if((!x.pack||v.a*v.m>x.a*x.m)&&v.pack){x.pack=v.pack;x.a=v.a;x.m=v.m}
          if(!x.lotNo)x.lotNo=v.lotNo;
          if(v.lotNo&&x.lotNo!==v.lotNo)x.uncertain=true;
          if(v.expiry!==x.expiry)x.uncertainDate=true;
        }
        r.rows.sort((a,b)=>a.seq-b.seq);
      }
    }
    return results;
  }finally{if(w)await w.terminate()}
}
const by=id=>document.getElementById('sr'+id),root=document.getElementById('scanReceipt');
const actions=Array.from(document.querySelectorAll('[data-page=scanReceipt]'));
const txt=(id,t)=>by(id).textContent=t;
let pages=[],lines=[],page=0,generation=0,busy=false,owner='',loaded=false,fileWarning='';
const site=()=>authUser?.role==='admin'&&authToken?activeFacilityId()+'|'+authUser.username:'';
const today=()=>new Intl.DateTimeFormat('sv-SE',{timeZone:'Asia/Bangkok'}).format(new Date());
const norm=s=>String(s??'').trim().replace(/\s/g,'').toUpperCase();
const cents=s=>Math.round(Number(s||0)*100);
const amount=x=>Math.round(Number(x.qty)*Number(x.unitCost)*100);
const active=()=>state.master.filter(d=>d.usage!=='ไม่มีใช้');
const label=d=>[d.no,d.name,d.form,d.strength].filter(Boolean).join(' · ');
function selectPhoto(i){
  page=i;
  if(!pages.length)return;
  by('Image').src=pages[i].url;by('Image').classList.remove('sr-big');
  by('Pages').innerHTML=pages.map((_,j)=>`<button class="btn ${j===page?'primary':''}" data-photo="${j}">หน้า ${j+1}</button>`).join('');
  by('Image').parentElement.scrollTo(0,0);
}
function lock(on){
  busy=on;
  for(const el of root.querySelectorAll('input,button,select'))el.disabled=on;
  by('Read').disabled=on||!pages.length;
  if(!on)check();
}
function forgetLines(){
  lines=[];fileWarning='';by('Lines').replaceChildren();
  for(const id of ['Doc','Count','Total'])by(id).value='';
  by('Date').value='';by('Date').max=today();
  by('Accept').checked=false;txt('Result','');txt('Progress','');
}
function clearAll(message=''){
  generation++;
  for(const x of pages)URL.revokeObjectURL(x.url);
  pages=[];forgetLines();by('Image').removeAttribute('src');by('Pages').replaceChildren();
  by('Work').hidden=true;lock(false);txt('Progress',message);
}
function sync(){
  const id=site();
  if(owner!==id){owner=id;clearAll()}
  for(const a of actions){a.hidden=!id;a.style.display=id?'':'none'}
  if(!id&&root.classList.contains('active'))beforeNav('inventory');
  txt('Site',state.facility?.name||authUser?.facilityName||'');
  loaded=!!id&&state.facility?.id===activeFacilityId()&&state.receiptVersion===1;
  txt('Server',loaded?'':'ทดลองอ่านและตรวจสอบได้ · ปุ่มบันทึกจะเปิดเมื่อเชื่อมต่อ Apps Script รุ่นที่รองรับการรับเข้าทั้งใบ');
  if(id&&!busy)check();
}
const oldPermissions=applyPermissions;
applyPermissions=function(){oldPermissions();sync()};
const beforeNav=nav;
nav=function(id){if(id==='scanReceipt'){sync();if(!site())return}beforeNav(id)};
function progress(message){txt('Progress',message)}
function imageBlob(c){return new Promise((ok,no)=>c.toBlob(b=>b?ok(b):no(Error('สร้างภาพไม่ได้')),'image/jpeg',.95))}
async function convert(file,space){
  if(file.size>25*1024*1024)throw Error('ไฟล์ใหญ่เกิน 25 MB');
  if(file.type==='application/pdf'||/\.pdf$/i.test(file.name)){
    const pdf=await import(base+'pdf.min.mjs');
    pdf.GlobalWorkerOptions.workerSrc=base+'pdf.worker.min.mjs';
    const doc=await pdf.getDocument({data:await file.arrayBuffer(),isEvalSupported:false,stopAtErrors:true,wasmUrl:base+'wasm/'}).promise;
    try{
      if(doc.numPages>space)throw Error('รองรับรวมไม่เกิน 10 หน้า');
      const result=[];
      for(let i=1;i<=doc.numPages;i++){
        const sheet=await doc.getPage(i),v=sheet.getViewport({scale:1});
        const viewport=sheet.getViewport({scale:2350/Math.max(v.width,v.height)});
        const c=canvas(viewport.width,viewport.height);
        await sheet.render({canvasContext:c.getContext('2d'),viewport}).promise;
        result.push(await imageBlob(c));c.width=c.height=1;sheet.cleanup();
      }
      return result;
    }finally{await doc.destroy()}
  }
  if(!/^image\/(jpeg|png|webp|bmp|heic|heif)$/i.test(file.type))throw Error('เลือกภาพ JPG, PNG หรือ PDF');
  const im=new Image(),src=URL.createObjectURL(file);
  try{
    im.src=src;await im.decode();
    if(Math.max(im.width,im.height)<=2800)return [file];
    const k=2800/Math.max(im.width,im.height),c=canvas(im.width*k,im.height*k);
    c.getContext('2d').drawImage(im,0,0,c.width,c.height);
    return [await imageBlob(c)];
  }finally{URL.revokeObjectURL(src)}
}
function replaceOK(){return !lines.length||confirm('เปลี่ยนภาพแล้วต้องอ่านเอกสารใหม่ ข้อมูลร่างที่ตรวจไว้จะถูกล้าง ต้องการดำเนินการต่อหรือไม่')}
async function attach(e){
  const files=[...e.target.files];e.target.value='';
  if(!files.length||busy||!site()||!replaceOK())return;
  const token=generation;lock(true);progress('กำลังเตรียมภาพ');
  try{
    const incoming=[];
    for(const file of files){
      if(incoming.length+pages.length>=10)throw Error('รองรับรวมไม่เกิน 10 หน้า');
      incoming.push(...await convert(file,10-pages.length-incoming.length));
    }
    if(token!==generation)return;
    forgetLines();const start=pages.length;
    pages.push(...incoming.map(b=>({url:URL.createObjectURL(b)})));
    by('Work').hidden=false;selectPhoto(start);progress('แนบแล้ว '+pages.length+' หน้า · เมื่อครบแล้วกดอ่านเอกสาร');
  }catch(err){if(token===generation)progress('เปิดไฟล์ไม่สำเร็จ '+err.message)}
  finally{if(token===generation)lock(false)}
}
for(const id of ['Camera','Files'])by(id).onchange=attach;
by('Image').onclick=by('Zoom').onclick=()=>by('Image').classList.toggle('sr-big');
by('Pages').onclick=e=>{if(!busy&&e.target.dataset.photo!=null)selectPhoto(+e.target.dataset.photo)};
by('Rotate').onclick=async()=>{
  if(busy||!replaceOK())return;
  const token=generation;lock(true);
  try{
    const img=by('Image');await img.decode();
    const c=canvas(img.naturalHeight,img.naturalWidth),g=c.getContext('2d');
    g.translate(c.width,0);g.rotate(Math.PI/2);g.drawImage(img,0,0);
    const b=await imageBlob(c);
    if(token!==generation)return;
    URL.revokeObjectURL(pages[page].url);pages[page]={url:URL.createObjectURL(b)};forgetLines();selectPhoto(page);
  }finally{if(token===generation)lock(false)}
};
by('Clear').onclick=()=>{if(!busy&&(!pages.length||confirm('ล้างภาพและร่างใบนี้บนอุปกรณ์เพื่อเริ่มใหม่หรือไม่')) )clearAll()};
by('Remove').onclick=()=>{
  if(busy||!replaceOK())return;
  URL.revokeObjectURL(pages.splice(page,1)[0].url);
  if(!pages.length)return clearAll();
  forgetLines();selectPhoto(Math.min(page,pages.length-1));check();
};
function compact(s){return String(s||'').toLowerCase().replace(/[^a-z0-9ก-๙]/g,'')}
function suggest(x){
  const names=active(),source=compact(x.name);
  const history=state.transactions.filter(v=>v.type==='รับเข้า'&&x.total&&amount(v)===cents(x.total)&&v.expiry===x.expiry);
  const match=history.length===1?history[0]:null;
  const known=new Set(x.inv?state.transactions.filter(t=>String(t.note).includes('INV '+x.inv+' ·')).map(t=>t.drugKey):[]);
  const dose=s=>String(s).toLowerCase().match(/\d+(?:\.\d+)?\s*(?:mg|mcg|%|มก)/)?.[0].replace(/\s+/g,'');
  const docDose=dose(x.name);
  const ranked=names.map(d=>{
    const variants=[d.name,d.thaiName,...(String(d.name).match(/\([^)]*\)/g)||[])].map(compact);
    let score=variants.some(n=>n.length>=3&&source.includes(n))?10:0;
    const strength=dose(d.strength),form=String(d.form||'').toLowerCase();
    const conflict=(docDose&&strength&&docDose!==strength)||(/drop/i.test(x.name)&&/tab|cap/.test(form))||(/cream/i.test(x.name)&&/tab|drop|cap/.test(form));
    if(score&&strength===docDose&&strength)score+=6;
    if(match?.drugKey===d.key)score+=4;
    if(known.has(d.key))score+=25;
    return {d,score:conflict?0:score};
  }).sort((a,b)=>b.score-a.score);
  const top=ranked[0],chosen=top&&top.score>=10&&top.score>(ranked[1]?.score||0)&&(!match||match.drugKey===top.d.key)?top.d:null;
  x.history=match;
  if(chosen)choose(x,chosen);
  else if(match)x.qty=String(match.qty);
  if(!x.qty&&x.a&&x.m)x.qty=String(x.a);
}
function choose(x,d){
  x.drugKey=d?.key||'';
  const prev=x.history?.drugKey===d?.key?x.history:null;
  const stock=state.inventory.find(v=>v.drugKey===d?.key&&norm(v.lotNo)===norm(x.lotNo));
  x.unit=stock?.unit||d?.unit||prev?.unit||state.inventory.find(v=>v.drugKey===d?.key&&v.unit)?.unit||'';
  x.qty=String(prev?.qty||x.a||'');
}
function emptyLine(){return {page,name:'',lotNo:'',expiry:'',total:'',unit:'',qty:'',drugKey:'',inv:''}}
by('Read').onclick=async()=>{
  if(!site()||busy||!pages.length||!replaceOK())return;
  const token=generation;lock(true);forgetLines();progress('เตรียมตัวอ่านเอกสาร');
  try{
    const results=await readPages(pages,progress,()=>token!==generation);
    if(token!==generation)return;
    const docs=[...new Set(results.map(r=>r.doc).filter(Boolean))],foot=results.find(r=>r.count>0);
    if(docs.length>1){fileWarning='เลขที่ใบเบิกที่อ่านได้ต่างกัน '+docs.join(' / ')+' กรุณาแยกเอกสารหรือตรวจเลขจริง';}
    by('Doc').value=docs.length===1?docs[0]:'';
    by('Count').value=foot?.count||'';by('Total').value=foot?.total||'';
    lines=results.flatMap((r,i)=>r.rows.map(row=>{const x={...emptyLine(),...row,page:i};suggest(x);return x})).sort((a,b)=>a.seq-b.seq);

    draw();
    progress('อ่านได้ '+lines.length+' รายการ จาก '+pages.length+' หน้า · ตรวจข้อมูลทุกแถวและเพิ่มรายการที่ขาดก่อนยืนยัน');
  }catch(err){if(token===generation){progress('อ่านภาพไม่สำเร็จ ลองใช้ภาพชัดขึ้น หรือเพิ่มแถวด้วยตนเอง · '+err.message);draw()}}
  finally{if(token===generation)lock(false)}
};
function draw(){
  const options=active().map(d=>`<option value="${esc(d.key)}">${esc(label(d))}</option>`).join('');
  by('Lines').innerHTML=lines.map((x,i)=>{
    const field=(text,k,type='text',attrs='')=>`<label>${text}<input data-key="${k}" type="${type}" value="${esc(x[k])}" ${attrs}></label>`;
    const h=x.history;
    const hint=h&&active().find(d=>d.key===h.drugKey);
    return `<article class="panel sr-line" data-row="${i}">
      <div class="sr-tools"><b>รายการ ${i+1}</b><button class="btn" data-act="show">ดูหน้า ${x.page+1}</button><button class="btn sr-remove" data-act="del">ลบแถว</button></div>
      ${x.raw?`<details class="sr-raw"><summary>ข้อความที่อ่านได้ · ${esc(x.pack||'ตรวจจำนวน')} · INV ${esc(x.inv)}</summary>${esc(x.raw)}</details>`:''}
      <div class="sr-fields"><label class="wide">ชื่อและความแรงตามใบเบิก<input maxlength="130" data-key="name" value="${esc(x.name)}"></label>
      <label class="wide">รายการในคลัง <select data-key="drugKey"><option value="">เลือกชื่อยาและความแรงให้ตรงกับใบเบิก</option>${options}</select></label>
      ${field('ล็อตตามเอกสาร','lotNo','text','maxlength="70"')}${field('วันหมดอายุ','expiry','date')}
      ${field('จำนวนรับจริงตามหน่วยคลัง','qty','number','min="0.0001" step="0.0001"')}${field('หน่วยคลัง','unit','text','maxlength="40"')}
      ${field('ยอดรวมบรรทัด (บาท)','total','number','min="0.01" step="0.01"')}
      <div class="sr-info" data-cost></div></div>
      ${h?`<div class="sr-info">เคยรับยอดและวันหมดอายุเดียวกัน · ${esc(h.date)}<br>${esc(label(drug(h.drugKey)))} · ล็อต <b>${esc(h.lotNo)}</b> · ${num(h.qty)} ${esc(h.unit)}${hint?` <button type="button" class="btn" data-act="suggest">เลือกรายการนี้จากประวัติ</button>`:""}</div>`:''}
      <div data-alerts></div>
      <label class="sr-check"><input type="checkbox" data-key="reviewed" ${x.reviewed?'checked':''}><span data-review>ตรวจรายการนี้แล้ว</span></label>
    </article>`;
  }).join('');
  for(const el of by('Lines').children)el.querySelector('select').value=lines[+el.dataset.row].drugKey;
  by('Accept').checked=false;check();
}
function check(){
  const no=by('Doc').value.trim(),date=by('Date').value,total=by('Total').value,count=+by('Count').value;
  const tx=state.transactions.filter(t=>t.type==='รับเข้า'),now=today(),issues=[];
  const sum=lines.reduce((s,x)=>s+cents(x.total),0),diff=cents(total)-sum;
  const validMoney=s=>/^\d{1,9}(\.\d{1,2})?$/.test(s)&&+s>0;
  const safe=s=>!!s?.trim()&&!/^[=+@-]/.test(s.trim());
  if(!safe(no))issues.push('ตรวจเลขที่ใบเบิก');
  if(no&&tx.some(t=>norm(t.documentNo)===norm(no)))issues.push('เลขที่ใบเบิกนี้เคยบันทึกแล้ว ห้ามรับซ้ำ');
  if(!date||date>now)issues.push('ตรวจวันที่รับเข้าจริง');
  if(!lines.length||count!==lines.length||count>200)issues.push('จำนวนแถวต้องตรงกับจำนวนรายการท้ายใบ (1–200)');
  if(!validMoney(total)||diff)issues.push('ตรวจยอดท้ายใบและมูลค่ารายบรรทัด');
  const keys=lines.map(x=>JSON.stringify([x.drugKey,norm(x.lotNo)])),set=new Set(keys);
  if(set.size!==keys.length&&lines.every(x=>x.drugKey&&x.lotNo))issues.push('มีชื่อยาและล็อตซ้ำในใบเดียวกัน');
  let invalid=0,prior=0;
  const messages=(arr,cls)=>arr.length?`<div class="${cls}">${arr.map(esc).join('<br>')}</div>`:'';
  for(const el of by('Lines').children){
    const x=lines[+el.dataset.row],q=Number(x.qty),v=cents(x.total),cost=q>0?v/100/q:0,warn=[],errors=[];
    const d=active().find(d=>d.key===x.drugKey);
    if(!d||!safe(x.name))errors.push('เลือกยาและตรวจชื่อในใบเบิก');
    if(!safe(x.lotNo))errors.push('ตรวจเลขล็อตตามเอกสาร');
    if(!safe(x.unit))errors.push('ระบุหน่วยคลัง');
    if(!x.expiry||x.expiry<=now)errors.push('ตรวจวันหมดอายุ ต้องยังไม่หมดอายุ ณ วันนี้');
    else if(x.expiry<=ymd(new Date(new Date(now+'T12:00:00').setMonth(+now.slice(5,7)+5))))warn.push('เหลืออายุไม่เกิน 6 เดือน');
    if(!(q>0&&q<=1e8&&/^\d+(\.\d{1,4})?$/.test(x.qty))||!validMoney(x.total))errors.push('กรอกจำนวนรับจริงและยอดรวมให้ถูกต้อง');
    if(x.estimate)warn.push('ยอดนี้อ่านไม่ครบ อาจเป็นค่าประมาณจากจำนวน × ราคา โปรดตรวจยอดรวมจากต้นฉบับ');
    if(x.uncertainDate)warn.push('ตัวอ่านให้วันหมดอายุไม่ตรงกัน ตรวจจากภาพ');
    if(x.uncertain)warn.push('ตัวอ่านให้เลขล็อตต่างกัน ตรวจอักขระ 0/O และ 1/I');
    if(x.a&&x.m&&x.m>1)warn.push('ใบเบิกระบุ '+x.pack+' ตรวจจำนวนบรรจุต่อหน่วยคลัง');
    if(d&&x.name&&!compact(x.name).includes(compact(d.name)))warn.push('ชื่อบนใบเบิกกับชื่อคลังเขียนต่างกัน ตรวจตัวยา รูปแบบ และความแรง');
    if(d&&x.history&&x.history.drugKey!==d.key)warn.push('ชื่อที่เลือกต่างจากคู่เทียบในประวัติ โปรดตรวจความแรงและรูปแบบ');
    if(d&&d.unit&&x.unit!==d.unit)warn.push('หน่วยหลักในคลังคือ '+d.unit+' ตรวจอัตราแปลง');
    if(!d&&x.history)warn.push('ชื่อที่อ่านได้ยังจับคู่ไม่ได้ กรุณาเทียบชื่อสาร รูปแบบ และความแรงกับฉลากก่อนเลือกรายการ');
    if(x.history&&norm(x.history.lotNo)!==norm(x.lotNo))warn.push('ล็อตต่างจากประวัติที่มียอดและวันหมดอายุเดียวกัน');
    const same=t=>t.drugKey===x.drugKey&&norm(t.lotNo)===norm(x.lotNo);
    if(state.inventory.some(t=>same(t)&&((t.expiry&&t.expiry!==x.expiry)||(t.unit&&String(t.unit).trim()!==x.unit.trim())||String(t.lotNo)!==x.lotNo.trim())))errors.push('ล็อตเดิมมีวันหมดอายุ หน่วย หรือตัวพิมพ์ต่างกัน ตรวจข้อมูลเดิมก่อน');
    const old=tx.filter(t=>t.drugKey===x.drugKey);
    const possible=old.filter(t=>String(t.date).slice(0,7)===date.slice(0,7)&&amount(t)===v&&(same(t)||t.expiry===x.expiry));
    const prev=old.filter(t=>t.unit===x.unit).sort((a,b)=>String(b.date).localeCompare(String(a.date)))[0];
    if(prev&&+prev.unitCost>0&&Math.abs(cost/prev.unitCost-1)>.10000001)warn.push('ราคาต่อหน่วยต่างจากครั้งก่อนเกิน 10% (เดิม '+money(prev.unitCost)+')');
    if(prev&&+prev.qty&&q>2*prev.qty)warn.push('มากกว่าสองเท่าของครั้งก่อน ('+prev.qty+' '+prev.unit+')');
    if(possible.some(t=>String(t.date)===date&&same(t)&&!norm(t.documentNo)))errors.push('เคยรับวันเดียวกัน ล็อตและยอดตรงกันโดยไม่มีเลขเอกสาร ตรวจประวัติก่อน');
    x.checkedPrior=!!possible.length;
    if(possible.length||x.history){
      prior++;
      warn.push('พบรายการคล้ายในประวัติ อย่ารับซ้ำหากเป็นใบเดียวกัน');
    }
    el.querySelector('[data-cost]').textContent='ราคาต่อหน่วย '+(cost?cost.toLocaleString('th-TH',{minimumFractionDigits:2,maximumFractionDigits:6})+' บาท':'—');
    el.querySelector('[data-alerts]').innerHTML=messages(errors,'sr-err')+messages(warn,'sr-warn');
    el.querySelector('[data-review]').textContent=(possible.length||x.history)?'ตรวจชื่อยา ล็อต หน่วย และยอดแล้ว ยืนยันว่าเป็นคนละรายการกับที่รับไว้':'ตรวจชื่อยา ล็อต วันหมดอายุ จำนวน หน่วย และยอดรวมแล้ว';
    el.classList.toggle('sr-reviewed',!!x.reviewed&&!errors.length);
    if(errors.length)invalid++;
  }
  const reviewed=lines.filter(x=>x.reviewed).length;
  if(invalid)issues.push('มีข้อมูลต้องแก้ '+invalid+' แถว');
  if(lines.length&&lines.length!==reviewed)issues.push('รอตรวจยืนยัน '+(lines.length-reviewed)+' แถว');
  if(fileWarning)issues.push(fileWarning);
  by('Summary').innerHTML=`<span>${lines.length} รายการ · ตรวจแล้ว ${reviewed}</span><b>รวม ${money(sum/100)}</b><span>ต่างจากท้ายใบ ${money(diff/100)}</span>`;
  by('Issues').innerHTML=messages(issues,'sr-err')+messages(prior?['ประวัติคล้ายกัน '+prior+' แถว โปรดตรวจสอบก่อนรับเข้า']:[],'sr-warn');
  txt('Final',(state.facility?.name||'')+' · '+lines.length+' รายการ · '+money(sum/100)+(issues.length?' · ตรวจข้อมูลที่แจ้งด้านบน':!loaded?' · ยังไม่เชื่อมต่อ GAS รุ่นรับทั้งใบ':''));
  by('Save').disabled=busy||!loaded||!pages.length||!site()||owner!==site()||state.facility?.id!==activeFacilityId()||!!issues.length||!by('Accept').checked;
  return !by('Save').disabled;
}
by('Add').onclick=()=>{if(!busy&&lines.length<200){lines.push(emptyLine());draw();by('Lines').lastElementChild.scrollIntoView({block:'center'})}};
by('Lines').onclick=e=>{
  const btn=e.target.closest('[data-act]');if(!btn||busy)return;
  const i=+btn.closest('[data-row]').dataset.row;
  if(btn.dataset.act==='suggest'){
    const source=lines[i],prev=drug(source.history.drugKey);
    if(!confirm('โปรดตรวจชื่อยาและความแรงจากฉลากจริง\nใบเบิก '+source.name+'\nประวัติ '+label(prev)+'\nยืนยันว่าเป็นยารายการเดียวกันหรือไม่'))return;
    const el=btn.closest('[data-row]').querySelector('select');
    el.value=lines[i].history.drugKey;
    el.dispatchEvent(new Event('input',{bubbles:true}));
  }
  if(btn.dataset.act==='show'){selectPhoto(lines[i].page);if(innerWidth<=1000)by('Image').closest('aside').scrollIntoView()}
  if(btn.dataset.act==='del'&&confirm('ลบเฉพาะแถวนี้ออกจากร่างหรือไม่')){lines.splice(i,1);draw()}
};
root.addEventListener('input',e=>{
  const el=e.target,k=el.dataset.key;
  if(busy||el.type==='file')return;
  if(el!==by('Accept'))by('Accept').checked=false;
  if(k){
    const row=el.closest('[data-row]'),x=lines[+row.dataset.row];
    if(k!=='reviewed'){x.reviewed=false;row.querySelector('[data-key=reviewed]').checked=false}
    x[k]=el.type==='checkbox'?el.checked:el.value;
    if(k==='drugKey'){
      choose(x,active().find(d=>d.key===el.value));
      for(const f of ['unit','qty'])row.querySelector('[data-key='+f+']').value=x[f];
    }
    if(k==='total')x.estimate=false;
  }else if(el===by('Doc')||el===by('Date')){
    for(const x of lines)x.reviewed=false;
    root.querySelectorAll('[data-key=reviewed]').forEach(c=>c.checked=false);
  }
  check();
});
by('Save').onclick=async()=>{
  if(!check())return;
  const token=generation,no=by('Doc').value.trim(),facility=activeFacilityId();
  if(!confirm('ยืนยันรับเข้าคลัง '+state.facility.name+'\nเลขที่ '+no+' · '+by('Date').value+'\n'+lines.length+' รายการ รวม '+money(by('Total').value)+'\nบันทึกทั้งใบพร้อมกันใช่หรือไม่'))return;
  if(!check())return;
  const payload={confirmed:true,version:1,reviewFacility:facility,documentNo:no,date:by('Date').value,count:lines.length,total:by('Total').value,
    lines:lines.map(x=>({drugKey:x.drugKey,source:((x.inv?'INV '+x.inv+' · ':'')+x.name.trim()),lotNo:x.lotNo.trim(),expiry:x.expiry,qty:x.qty,unit:x.unit.trim(),total:x.total,reviewed:x.reviewed,checkedPrior:x.checkedPrior}))};
  lock(true);txt('Result','กำลังบันทึกทั้งใบ กรุณารอสักครู่');
  try{
    const result=await api('receiveDocument',payload);
    if(token!==generation||site()!==owner)return;
    if(result?.count!==lines.length||result?.documentNo!==no)throw Error('ยังยืนยันผลไม่ได้');
    clearAll('บันทึกรับเข้า '+result.count+' รายการ รวม '+money(result.total)+' แล้ว · เลขที่ '+no);
    toast('บันทึกทั้งใบสำเร็จ');
    if(loadPromise)await loadPromise;
    await load({useCache:false});
  }catch(err){
    if(token!==generation)return;
    by('Accept').checked=false;
    txt('Result',err.message+' · รีเฟรชข้อมูลและตรวจเลขที่ '+no+' ในประวัติก่อนลองอีกครั้ง');lock(false);
  }
};
sync();
})();
