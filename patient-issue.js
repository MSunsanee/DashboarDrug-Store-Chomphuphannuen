// Patient issues. Keep drafts separate from evidence returned by the sheet.
const patientIssue=(()=>{
  const panel=$('#requisition .req-actions'),save=$('#saveReq'),print=$('#printReqA4');
  panel.insertAdjacentHTML('beforeend',`
    <div id="issueTools" hidden style="margin-top:12px">
      <div class="toolbar"><button class="btn" id="issueBrowse">เปิดไฟล์ร่างใบเบิก</button>
      <input hidden type="file" id="issueFile" accept=".json,application/json">
      <span id="issueChoices" class="toolbar"></span></div>
      <div id="issueStatus" role="status" style="padding:10px 12px;margin-top:8px;border-radius:10px;white-space:pre-line;line-height:1.6"></div>
    </div>`);
  const status=$('#issueStatus'),choices=$('#issueChoices'),file=$('#issueFile');
  const patient=()=>$('#reqType').value==='patient',scope=()=>String(activeFacilityId());
  let busy=false,archive=null,draft=null,owner='',lastFacility='';
  const fail=msg=>{throw Error(msg)};
  const check=(ok,msg)=>{if(!ok)fail(msg)};
  const cents=x=>Math.round(Number(x)*100);
  const sameQty=(a,b)=>Math.abs(a-b)<1e-7;
  function note(msg,kind='info'){
    status.style.background=kind==='error'?'#ffeded':kind==='ok'?'#e0f6ec':'#fff6de';
    status.style.color=kind==='error'?'#98232b':kind==='ok'?'#145941':'#67450e';
    status.textContent=msg;
  }
  function identity(){
    const el=$('#reqRequester');
    if(!el.value.trim())el.value=String(state.facility?.requester||'').trim()||String(authUser?.name||'').trim()||authUser?.username||'';
    if(!$('#reqUnit').value.trim())$('#reqUnit').value=state.facility?.name||authUser?.facilityName||'';
    return el.value.trim();
  }
  function ui(){
    const show=patient();
    $('#issueTools').hidden=!show;
    save.textContent=show?'บันทึกและตัดจ่าย':'บันทึกหลักฐาน';
    print.textContent=show?(archive?'พิมพ์หลักฐาน A4':'บันทึกและพิมพ์ A4'):'พิมพ์ A4';
    if(show){
      identity();
      save.disabled=busy||!!archive||!['admin','requisition'].includes(authUser?.role);
      if(!status.textContent)note('ร่างใบเบิก • ยังไม่ได้ตัดจ่าย กรุณาตรวจรายการแล้วกดบันทึก');
    }
    $('#issueBrowse').hidden=!['admin','requisition'].includes(authUser?.role);
    $('#requisition>.req-paper').inert=busy||!!archive;
    panel.inert=busy;
    $('#facilitySwitcher').inert=busy;
  }
  function reset(){
    if(archive)$('#reqRequester').value=state.facility?.requester||authUser?.name||'';
    archive=null;draft=null;status.textContent='';ui();
  }
  function refresh(){
    const user=scope()+'|'+(authUser?.username||'');
    if(lastFacility!==user){
      if(lastFacility){clearReqLines();$('#reqRequester').value='';$('#reqNo').value='';suggestReqNo(true)}
      lastFacility=user;choices.replaceChildren();owner='';reset();
    }
    if(archive&&patient())restore(archive);
    ui();
  }
  function restore(x){
    $('#reqNo').value=x.reqNo;$('#reqDate').value=x.date;$('#reqRequester').value=x.requester;
    $('#reqUnit').value=x.unit;$('#reqCategoryPrint').textContent=x.category;
    reqItems(x).forEach((item,i)=>{
      const tr=$('#reqBody').rows[i];
      tr.querySelector('.req-code').value=item.code;
      tr.querySelector('.req-drug-search').value=item.name;
      tr.querySelector('.req-qty').value=item.qty;
      tr.querySelector('.req-unit').textContent=item.unit;
      tr.querySelector('.req-cost').textContent=Number(item.unitCost).toFixed(2);
      tr.querySelector('.req-value').textContent=Number(item.value).toFixed(2);
      tr.dataset.value=item.value;
    });
    $('#reqTotal').textContent=num(x.total);
  }
  function readEvidence(x){
    archive=x.type==='patient'?x:null;draft=null;
    if(archive){
      restore(x);
      note('หลักฐาน '+x.reqNo+' • พิมพ์ซ้ำได้โดยไม่ตัดจ่ายเพิ่ม กดล้างแบบฟอร์มเพื่อทำรายการใหม่','ok');
    }
    ui();
  }
  function existing(data,f){
    const found=data.requisitions.filter(x=>x.type==='patient'&&
      (x.reqNo===f.reqNo||(x.date===f.date&&x.category===f.category)));
    const issued=data.transactions.filter(x=>x.type==='จ่ายออก'&&x.documentNo===f.reqNo);
    check(found.length<=1,'พบเลขใบเบิกซ้ำ กรุณาตรวจสอบหลักฐาน');
    const doc=found[0];
    if(!doc){check(!issued.length,'มีรายการจ่ายเลขนี้แล้วแต่ไม่พบหลักฐาน ห้ามตัดซ้ำ');return null}
    check(doc.reqNo===f.reqNo&&doc.date===f.date&&doc.category===f.category,'เลขใบเบิกหรือรอบเบิกเปลี่ยนแล้ว กรุณาโหลดข้อมูลใหม่');
    const lines=reqItems(doc);
    check(lines.length&&issued.length&&issued.every(x=>x.date===f.date&&lines.some(y=>String(y.code)===x.drugKey.split('|')[0]))&&
      lines.every(y=>sameQty(+y.qty,issued.filter(x=>x.drugKey.split('|')[0]===String(y.code)).reduce((a,x)=>a+Number(x.qty),0))),
      'หลักฐานกับยอดจ่ายเลข '+f.reqNo+' ไม่ตรงกัน กรุณาตรวจชีตก่อน ห้ามตัดซ้ำ');
    return doc;
  }
  function openDraft(f){
    check(owner===scope()&&state.facility?.id===owner,'ไฟล์ร่างคนละหน่วยบริการ');
    check(!existing(state,f),'มีหลักฐานและรายการตัดจ่ายเลขนี้แล้ว ให้เปิดจากประวัติ');
    check(f.date===latestReqDate(f.date)&&Array.isArray(f.items)&&f.items.length&&f.items.length<=250,'วันที่หรือจำนวนรายการไม่ถูกต้อง');
    check(cents(f.total)===f.items.reduce((s,x)=>s+cents(x.value),0),'ยอดรวมในไฟล์ไม่ตรงกับรายการ');
    for(const x of f.items){
      const d=state.master.find(m=>String(m.no)===x.code);
      check(d&&d.key===x.key&&Number.isFinite(x.qty)&&x.qty>0&&Number.isFinite(x.value)&&x.value>=0&&typeof x.unit==='string','ตรวจสอบรหัสและหน่วยนับ '+x.code+' กับทะเบียนยา');
    }
    if(!archive&&printableReqRows().length&&!confirm('แทนรายการที่ยังไม่ได้บันทึกด้วยร่าง '+f.reqNo+' หรือไม่'))return;
    $('#reqCategory').value=f.category;
    $('#reqCategory').dispatchEvent(new Event('change',{bubbles:true}));
    normalizeReqDate(f.date);
    check($('#reqNo').value===f.reqNo,'เลขที่ร่างไม่ตรงกับเลขถัดไปของหน่วยบริการ');
    draft=f;
    ensureReqRows(f.items.length);
    f.items.forEach((x,i)=>{
      const tr=$('#reqBody').rows[i];tr.querySelector('.req-code').value=x.code;
      tr.querySelector('.req-qty').value=x.qty;updateReqRow(tr);
      tr.querySelector('.req-unit').textContent=x.unit;
      tr.dataset.value=x.value;tr.querySelector('.req-value').textContent=x.value.toFixed(2);
      tr.querySelector('.req-cost').textContent=(x.value/x.qty).toFixed(2);
    });
    calcReqTotal();ui();
    note('ร่าง '+f.reqNo+' • '+f.items.length+' รายการ รวม '+money(f.total)+' ตามใบเดิม ยังไม่ได้บันทึก\nตรวจรหัส จำนวน และหน่วยก่อนยืนยัน ระบบจะแสดงล็อตและส่วนต่างให้ตรวจอีกครั้ง');
  }
  $('#issueBrowse').onclick=()=>file.click();
  file.onchange=async()=>{
    choices.replaceChildren();
    try{
      const src=file.files[0];if(!src)return;
      check(src.size<500000,'ไฟล์ขนาดใหญ่เกินกำหนด');
      const data=JSON.parse(await src.text());
      check(data.facilityId===scope()&&Array.isArray(data.forms)&&data.forms.length<=50,'ร่างไม่ตรงกับหน่วยบริการนี้ หรือไฟล์ไม่ถูกต้อง');
      owner=data.facilityId;
      for(const f of data.forms){
        const b=document.createElement('button');b.className='btn';b.textContent=f.reqNo+' · '+money(f.total);
        b.onclick=()=>{try{openDraft(f)}catch(e){note(e.message,'error')}};choices.append(b);
      }
      note('เลือกเลขใบเบิกเพื่อตรวจทีละใบ การเปิดร่างยังไม่ตัดคลัง');
    }catch(e){note(e.message,'error')}finally{file.value=''}
  };
  function review(f,data,previous){
    const issues=[],seen=new Set(),expected=new Map();
    let issued=0;
    const allowed=requisitionDrugs();
    if(draft)check(owner===scope()&&f.reqNo===draft.reqNo&&f.date===draft.date&&f.category===draft.category&&f.items.length===draft.items.length&&!previous,'ร่างไม่ตรงกับรอบหรือมีการเบิกแล้ว กรุณาตรวจประวัติ');
    for(const [i,x] of f.items.entries()){
      const d=allowed.find(y=>String(y.no)===x.code);
      check(d&&data.master.some(m=>m.key===d.key&&String(m.no)===x.code),'ตรวจรหัส '+x.code+' กับประเภทใบเบิก');
      check(!seen.has(x.code),'มีรหัสซ้ำ '+x.code);seen.add(x.code);
      if(!draft)check(x.name===reqDrugLabel(d).trim()||confirm('ชื่อที่กรอกต่างจากทะเบียน '+x.code+' '+reqDrugLabel(d)+' ยืนยันใช้รหัสนี้หรือไม่'),'ยกเลิก กรุณาตรวจรหัสและชื่อ');
      if(draft){
        const orig=draft.items[i];
        check(orig.key===d.key&&orig.qty===x.qty,'รายการหรือจำนวนเปลี่ยนจากต้นฉบับ กรุณาตรวจร่างใหม่');
        Object.assign(x,{unit:orig.unit,value:orig.value,unitCost:cents(orig.value/orig.qty)/100});
      }
      let left=x.qty,unitAlert=false;
      const lots=data.inventory.filter(l=>l.drugKey===d.key&&+l.balance>0)
        .sort((a,b)=>String(a.expiry||'9999').localeCompare(String(b.expiry||'9999')));
      const details=[];
      for(const l of lots){
        if(left<=0)break;
        check(!l.expiry||l.expiry>=f.date,'รหัส '+x.code+' มีล็อตหมดอายุก่อนวันจ่าย กรุณาตรวจคลัง');
        const take=Math.min(left,+l.balance);left-=take;
        if(String(l.unit||'').trim()!==String(x.unit||'').trim())unitAlert=true;
        details.push('ล็อต '+(String(l.lotNo).trim()||'ไม่ระบุ')+' × '+take+' '+l.unit);
        issued+=take*Number(l.unitCost);
        expected.set(d.key,(expected.get(d.key)||0)+take);
      }
      check(left<=0,'ยอดคงเหลือไม่พอสำหรับ '+x.code+' '+d.name);
      if(draft||unitAlert)issues.push({unitAlert,text:x.code+' '+d.name+' • ใบเบิก '+x.qty+' '+x.unit+' → '+details.join(', ')});
    }
    f.total=f.items.reduce((a,x)=>a+x.value,0);
    f.expectedPrior=previous?{id:previous.id,itemsJson:previous.itemsJson}:null;
    const prompt=[state.facility.name+' • '+f.reqNo+' • '+f.date,
      (previous?'เพิ่มในใบเดิม ':'เบิกจ่ายผู้ป่วย ')+f.items.length+' รายการ • ใบเบิก '+money(f.total)+' • ต้นทุนตามล็อต '+money(issued),
      issues.length?'ตรวจล็อตและหน่วยนับ หากหน่วยต่างกันต้องยืนยันว่าจำนวนเทียบกันได้ 1 ต่อ 1 มิฉะนั้นให้ยกเลิก':''].join('\n');
    return {prompt,issues,expected};
  }
  function consent(plan){
    const dlg=document.createElement('dialog');
    dlg.style.cssText='width:min(720px,92vw);max-height:88vh;border:0;border-radius:18px;color:#153a37;padding:22px;box-shadow:0 12px 50px #0004';
    dlg.innerHTML='<form method="dialog"><strong>ตรวจสอบก่อนบันทึกและตัดจ่าย</strong><p style="white-space:pre-line"></p><div style="overflow:auto;max-height:41vh;line-height:1.7;background:#f0f7f6;border-radius:10px;padding:8px"></div><label style="display:block;margin:16px 0"><input type="checkbox" required> ตรวจใบเบิก จำนวน และหน่วยนับกับคลังแล้ว ยืนยันให้ตัดจ่าย</label><div class="toolbar"><button class="btn" value="cancel" formnovalidate>ยกเลิก</button><button class="btn primary" value="ok">ยืนยันตัดจ่าย</button></div></form>';
    dlg.querySelector('p').textContent=plan.prompt;
    const list=dlg.querySelector('div');list.hidden=!plan.issues.length;
    for(const line of plan.issues){
      const row=document.createElement('label');
      row.style.cssText='display:block;padding:6px;border-bottom:1px solid #cee1dc';
      if(line.unitAlert){
        row.style.background='#ffedd1';
        row.innerHTML='<input type="checkbox" required> <b>ยืนยันหน่วย 1 ต่อ 1</b> ';
      }
      row.append(line.text);list.append(row);
    }
    document.body.append(dlg);
    return new Promise(resolve=>{
      dlg.onclose=()=>{dlg.remove();resolve(dlg.returnValue==='ok')};dlg.showModal();
    });
  }
  async function submit(andPrint=false){
    if(busy||!patient()||archive)return;
    const facility=scope(),session=authToken;
    const guard=()=>check(session&&session===authToken&&facility===scope()&&state.facility?.id===facility,'หน่วยบริการหรือบัญชีเปลี่ยน กรุณาโหลดข้อมูลใหม่');
    const fresh=async()=>{
      guard();const data=await api('bootstrap');guard();
      check(data.facility?.id===facility,'ข้อมูลตอบกลับไม่ตรงหน่วยบริการ');return data;
    };
    let sent=false;
    try{
      guard();
      check(['admin','requisition'].includes(authUser?.role),'บัญชีนี้ไม่มีสิทธิ์ตัดจ่าย');
      check($('#reqDate').value===latestReqDate($('#reqDate').value),'เลือกวันพุธรอบที่ 2 หรือ 4 ก่อนบันทึก');
      const items=collectReqItems();
      check(items.length&&items.length===printableReqRows().length,'กรุณาระบุรหัสและจำนวนให้ครบทุกบรรทัด');
      const f={type:'patient',category:$('#reqCategory').value,date:$('#reqDate').value,reqNo:$('#reqNo').value,requester:identity(),unit:$('#reqUnit').value,items};
      check(f.requester&&f.unit&&f.reqNo,'ข้อมูลผู้เบิก หน่วยงาน หรือเลขที่ใบเบิกไม่ครบ กรุณาเข้าสู่ระบบใหม่');
      busy=true;ui();note('กำลังตรวจข้อมูลล่าสุดและเลขที่ใบเบิก…');
      if(loadPromise)await loadPromise;
      const before=await fresh(),prior=existing(before,f);
      const old=prior?reqItems(prior):[];
      check(!items.some(x=>old.some(y=>String(y.code)===x.code)),'พบรหัสที่ตัดจ่ายในใบนี้แล้ว โปรดเปิดหลักฐานเดิมและเพิ่มเฉพาะรายการใหม่');
      const plan=review(f,before,prior);
      note('รอยืนยันการตัดจ่าย…');
      if(!await consent(plan)){note('ยกเลิกแล้ว ยังไม่ได้ส่งบันทึก');return}
      guard();
      const latest=await fresh();
      check(JSON.stringify(existing(latest,f))===JSON.stringify(prior)&&
        JSON.stringify(before.inventory)===JSON.stringify(latest.inventory),'ข้อมูลคลังเปลี่ยนระหว่างตรวจ กรุณาตรวจใหม่');
      const key='pending-issue:'+facility+':'+f.reqNo;
      check(Date.now()-Number(localStorage.getItem(key)||0)>120000,'เพิ่งส่งใบนี้ไป กรุณารอ 2 นาทีแล้วตรวจหลักฐานก่อนทำซ้ำ');
      localStorage.setItem(key,String(Date.now()));
      sent=true;note('กำลังบันทึก • อย่าปิดหน้าหรือส่งซ้ำ');
      let result,err;
      try{result=await api('createRequisition',f)}catch(e){err=e}
      note('กำลังตรวจหลักฐาน รายการจ่าย และยอดคงคลัง…');
      const after=await fresh(),doc=existing(after,f);
      const lines=doc?reqItems(doc):[];
      check(doc&&(!result?.id||doc.id===result.id)&&items.every(x=>lines.some(y=>String(y.code)===x.code&&sameQty(+y.qty,x.qty))),
        err?.message||'ยังตรวจไม่พบรายการครบทั้งใบ');
      const stock=(data,k)=>data.inventory.filter(l=>l.drugKey===k).reduce((a,l)=>a+Number(l.balance),0);
      for(const [k,q] of plan.expected)check(sameQty(stock(before,k)-stock(after,k),q),'พบหลักฐานแต่ยอดคงคลังเปลี่ยนไม่ตรงจำนวน '+k.split('|')[0]);
      localStorage.removeItem(key);
      state={...state,...after};normalize();
      $('#reqArchiveMonth').value=f.date.slice(0,7);
      render();loadRequisitionEvidence(doc);
      note('ตรวจพบหลักฐานและตัดคลังแล้ว '+doc.reqNo+' • '+lines.length+' รายการ • '+money(doc.total)+' ตามใบเบิก กดพิมพ์ซ้ำได้','ok');
      setSync(true,'บันทึกและตรวจยอดแล้ว');
      if(andPrint&&$('#requisition').classList.contains('active'))window.print();
    }catch(e){
      note((sent?'ยังยืนยันผลไม่ได้ ห้ามส่งซ้ำ ให้รีเฟรชแล้วตรวจหลักฐานและประวัติจ่ายก่อน\n':'ยังไม่ได้บันทึก • ')+e.message,'error');
      toast(e.message);
    }finally{busy=false;ui()}
  }
  print.onclick=()=>{if(patient()&&!archive)submit(true);else if(!busy)window.print()};
  $('#clearReq').addEventListener('click',reset);
  $('#reqType').addEventListener('change',()=>{if(archive||draft)clearReqLines();reset()});
  $('#reqCategory').addEventListener('change',reset);
  window.addEventListener('beforeprint',()=>{
    if(!patient())return;
    for(const el of $$('.req-patient-print-pages .req-page-no')){
      if(!archive)el.textContent='ฉบับร่าง • ยังไม่ยืนยันการตัดจ่าย • '+el.textContent;
    }
  });
  const syncPermissions=applyPermissions;
  applyPermissions=function(){syncPermissions();ui()};
  document.addEventListener('DOMContentLoaded',refresh);
  return {submit,refresh,readEvidence};
})();
