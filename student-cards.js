/* Staff-only work-study card printing; uses existing authenticated APIs. */
let cardRows = [], cardSelected = new Set(), cardGeneration = 0, cardPage = 1, cardPageSize = 10;
function clearStudentCards() {
  closeStudentCardZoom();
  cardGeneration++; cardPage = 1; cardRows = []; cardSelected.clear();
  document.getElementById('studentCardPrint')?.replaceChildren();
  document.body.classList.remove('student-card-printing');
}
function cardActive(token, generation) { return state.role === 'admin' && state.token === token && state.currentView === 'studentCards' && cardGeneration === generation; }
async function renderStudentCards() {
  if (state.role !== 'admin' || !state.token) throw new Error('ไม่มีสิทธิ์ใช้งานเมนูนี้');
  clearStudentCards();
  const token = state.token, generation = cardGeneration;
  setHeader('ออกบัตรประจำตัวนักศึกษา', 'นักศึกษาทำงานระหว่างเรียน · ปีงบประมาณ พ.ศ. 2570');
  const content = document.getElementById('content');
  content.innerHTML = '<div class="dashboard-skeleton"><div class="spinner-border text-primary"></div>กำลังโหลดรายชื่อผู้ผ่านการคัดเลือก</div>';
  const rows = await serverCall('getAdminAnnouncementApplicants', token);
  if (!cardActive(token,generation)) return;
  cardRows = sortAnnouncementApplicants(rows).filter(r => r.applicationId);
  content.innerHTML = `<div class="card p-4 mb-3"><h4>ออกบัตรประจำตัวนักศึกษาทำงานระหว่างเรียน</h4><p class="text-muted">ปีงบประมาณ พ.ศ. 2570 · เฉพาะผู้ผ่านการคัดเลือกที่หน่วยงานยืนยันแล้ว · บัตร 60 × 95 มม.</p><div class="row g-2"><div class="col-md-5"><input id="cardSearch" class="form-control" placeholder="ค้นหาชื่อหรือรหัสนักศึกษา" oninput="resetCardPage()"></div><div class="col-md-4"><select id="cardUnit" class="form-select" onchange="resetCardPage()"><option value="">ทุกหน่วยงาน</option>${[...new Set(cardRows.map(r=>r.selectionUnit||r.department).filter(Boolean))].sort().map(s=>`<option>${escapeHtml(s)}</option>`).join('')}</select></div><div class="col-md-3"><button class="btn btn-outline-secondary w-100" onclick="refreshStudentCards()">รีเฟรชรายชื่อ</button></div></div><div class="row g-2 mt-2"><div class="col-md-6"><label for="cardIssueDate" class="form-label">วันที่ออกบัตร</label><input type="date" id="cardIssueDate" class="form-control" value="${studentCardToday()}" onchange="invalidateCardPreview();updateCardDateWarning()"></div><div class="col-md-6"><label class="form-label">วันหมดอายุบัตร</label><input class="form-control" value="${escapeHtml(studentCardThaiDate(STUDENT_CARD_EXPIRY))}" readonly></div></div><div id="cardDateWarning" class="alert alert-warning mt-2 mb-0" role="alert"></div><div class="d-flex flex-wrap gap-2 mt-3"><button class="btn btn-outline-primary" onclick="selectCardRows()">เลือกหน้านี้ (สูงสุด 20)</button><button class="btn btn-outline-secondary" onclick="invalidateCardPreview();cardSelected.clear();drawCardRows()">ล้างการเลือก</button><button id="cardPrepare" class="btn btn-primary" onclick="prepareStudentCards()">สร้างตัวอย่างบัตร</button><span id="cardCount" class="align-self-center"></span></div></div><div class="card p-3 mb-3"><div class="table-responsive"><table class="table align-middle"><thead><tr><th>เลือก</th><th>รหัสนักศึกษา</th><th>ชื่อ–นามสกุล</th><th>คณะ</th><th>หน่วยงาน</th></tr></thead><tbody id="cardRows"></tbody></table></div><div class="d-flex flex-wrap align-items-center gap-2 mt-2"><label for="cardPageSize">แสดงต่อหน้า</label><select id="cardPageSize" class="form-select w-auto" onchange="changeCardPageSize(this.value)"><option value="10">10</option><option value="50">50</option></select><span id="cardPageInfo" class="me-auto" aria-live="polite"></span><button id="cardPrev" class="btn btn-outline-secondary btn-sm" onclick="moveCardPage(-1)">ก่อนหน้า</button><button id="cardNext" class="btn btn-outline-secondary btn-sm" onclick="moveCardPage(1)">ถัดไป</button></div></div><div id="cardPreview" class="card p-3 d-none"><div class="d-flex flex-wrap gap-2 align-items-center mb-3"><h5 class="mb-0 me-auto">ตัวอย่างก่อนพิมพ์</h5><button id="cardPrintBtn" class="btn btn-success" onclick="printStudentCards()">พิมพ์ / บันทึก PDF</button></div><div id="cardPreviewStatus" class="small text-muted mb-3"></div><div id="cardPreviewGrid" class="student-card-grid"></div></div>`;
  document.getElementById("cardPageSize").value=String(cardPageSize);
  drawCardRows();
  updateCardDateWarning();
}
function refreshStudentCards(){ if(window.UBUApi) window.UBUApi.clearMethodCache(['getAdminAnnouncementApplicants','getStaffApplicantPhotoBatch']); navigate('studentCards'); }
function filteredCardRows(){ const q=(document.getElementById('cardSearch')?.value||'').trim().toLowerCase(), u=document.getElementById('cardUnit')?.value||''; return cardRows.filter(r=>(!u||u===(r.selectionUnit||r.department))&&[r.studentId,r.fullName,r.faculty].some(v=>String(v||'').toLowerCase().includes(q))); }
function resetCardPage(){cardPage=1;drawCardRows();}
function changeCardPageSize(value){cardPageSize=Number(value)===50?50:10;resetCardPage();}
function moveCardPage(delta){cardPage+=delta;drawCardRows();}
function currentCardPageRows(){return filteredCardRows().slice((cardPage-1)*cardPageSize,cardPage*cardPageSize);}
function drawCardRows(){ const target=document.getElementById('cardRows'); if(!target)return; const rows=filteredCardRows(); const pages=Math.max(1,Math.ceil(rows.length/cardPageSize));cardPage=Math.max(1,Math.min(cardPage,pages));const start=(cardPage-1)*cardPageSize;const visible=rows.slice(start,start+cardPageSize);document.getElementById("cardPageInfo").textContent=`หน้า ${cardPage}/${pages} · ${rows.length?start+1:0}–${start+visible.length} จาก ${rows.length} คน`;document.getElementById("cardPrev").disabled=cardPage===1;document.getElementById("cardNext").disabled=cardPage===pages; target.innerHTML=visible.map(r=>`<tr><td><input type="checkbox" class="form-check-input" ${cardSelected.has(r.applicationId)?'checked':''} onchange="toggleStudentCard(${escapeHtml(JSON.stringify(r.applicationId))},this.checked)"></td><td>${escapeHtml(r.studentId)}</td><td>${escapeHtml(r.fullName)}</td><td>${escapeHtml(r.faculty)}</td><td>${escapeHtml(r.selectionUnit||r.department)}</td></tr>`).join('')||'<tr><td colspan="5" class="text-center text-muted">ไม่พบรายชื่อ</td></tr>'; document.getElementById('cardCount').textContent=`พบ ${rows.length} / ${cardRows.length} คน · เลือก ${cardSelected.size} คน`; }
function invalidateCardPreview(){ closeStudentCardZoom(); cardGeneration++; document.getElementById('cardPreview')?.classList.add('d-none'); document.getElementById('studentCardPrint')?.replaceChildren(); const b=document.getElementById('cardPrepare');if(b){b.disabled=false;b.textContent='สร้างตัวอย่างบัตร';} }
function toggleStudentCard(id,checked){ invalidateCardPreview(); if(checked&&cardSelected.size>=20){Swal.fire('เลือกได้สูงสุด 20 คนต่อครั้ง');}else if(checked)cardSelected.add(id);else cardSelected.delete(id);drawCardRows(); }
function selectCardRows(){ invalidateCardPreview(); for(const r of currentCardPageRows()){if(cardSelected.size>=20)break;cardSelected.add(r.applicationId);}drawCardRows(); }
const STUDENT_CARD_EXPIRY = '2027-09-30';
function studentCardToday(){return new Intl.DateTimeFormat('en-CA',{timeZone:'Asia/Bangkok',year:'numeric',month:'2-digit',day:'2-digit'}).format(new Date());}
function studentCardThaiDate(value){const m=/^(\d{4})-(\d{2})-(\d{2})$/.exec(value||'');if(!m)return '';const months=['ม.ค.','ก.พ.','มี.ค.','เม.ย.','พ.ค.','มิ.ย.','ก.ค.','ส.ค.','ก.ย.','ต.ค.','พ.ย.','ธ.ค.'];return `${Number(m[3])} ${months[Number(m[2])-1]} ${Number(m[1])+543}`;}
function updateCardDateWarning() {
  const el = document.getElementById('cardDateWarning');
  if (!el) return;
  const issue = document.getElementById('cardIssueDate')?.value || '';
  const expired = studentCardToday() > STUDENT_CARD_EXPIRY;
  const invalid = issue > STUDENT_CARD_EXPIRY;
  el.textContent = 'บัตรหมดอายุวันที่ ' + studentCardThaiDate(STUDENT_CARD_EXPIRY) + (invalid ? ' (วันหมดอายุอยู่ก่อนวันที่ออกบัตร)' : '') + (expired ? ' (บัตรหมดอายุแล้ว)' : '');
  el.classList.toggle('alert-warning', expired || invalid);
  el.classList.toggle('alert-info', !expired && !invalid);
}
// Code 39 for numeric student IDs, including start/stop symbols.
function studentCardBarcode(id){ const patterns={'0':'nnnwwnwnn','1':'wnnwnnnnw','2':'nnwwnnnnw','3':'wnwwnnnnn','4':'nnnwwnnnw','5':'wnnwwnnnn','6':'nnwwwnnnn','7':'nnnwnnwnw','8':'wnnwnnwnn','9':'nnwwnnwnn','*':'nwnnwnwnn'}; if(!/^\d{11}$/.test(String(id)))return ''; let x=10,bars='';for(const c of '*'+id+'*'){[...patterns[c]].forEach((p,i)=>{const w=p==='w'?3:1;if(i%2===0)bars+=`<rect x="${x}" y="0" width="${w}" height="28"/>`;x+=w;});x++;}return `<svg class="student-card-barcode" viewBox="0 0 ${x+10} 28" xmlns="http://www.w3.org/2000/svg" aria-label="บาร์โค้ดรหัสนักศึกษา">${bars}</svg>`; }
function studentCardMarkup(r,photo,issueDate){return `<article class="student-id-card" aria-label="บัตรประจำตัวนักศึกษาทำงานระหว่างเรียน ปีงบประมาณ พ.ศ. 2570 มหาวิทยาลัยอุบลราชธานี"><div class="student-card-photo">${photo?`<img src="${photo}" alt="รูปนักศึกษา">`:'ไม่มีรูปถ่าย'}</div><div class="student-card-data"><div class="student-card-name">${escapeHtml(r.fullName)}</div><div class="student-card-line student-card-id">รหัสนักศึกษา : ${escapeHtml(r.studentId)}</div><div class="student-card-line student-card-faculty">คณะ${r.major?'/สาขาวิชา':''} : ${escapeHtml([r.faculty,r.major].filter(Boolean).join(' / ')||'-')}</div><div class="student-card-line student-card-unit">หน่วยงาน : ${escapeHtml(r.selectionUnit||r.department||'-')}</div></div><div class="student-card-dates"><span>ออกบัตร : ${escapeHtml(studentCardThaiDate(issueDate))}</span><span>หมดอายุ : ${escapeHtml(studentCardThaiDate(STUDENT_CARD_EXPIRY))}</span></div><div class="student-card-accent"></div>${studentCardBarcode(r.studentId)}<div class="student-card-footer">${escapeHtml(r.studentId)}</div></article>`;}
/* V14: measure real, visible card boxes; never silently print clipped text. */
function fitStudentCardText(card){
  const data=card?.querySelector('.student-card-data');
  if(!data || !data.clientWidth || !data.clientHeight) return false;
  const fields=[...data.children];
  data.style.justifyContent='flex-start';
  const sizes=fields.map(el=>{
    el.style.removeProperty('font-size');
    el.style.removeProperty('line-height');
    el.style.removeProperty('letter-spacing');
    el.style.whiteSpace='nowrap';
    return parseFloat(getComputedStyle(el).fontSize);
  });
  const minSizes=fields.map(el=>el.classList.contains('student-card-name')?10:8.5);
  // Prefer one line, but allow a second line rather than overly small text.
  fields.forEach((el,i)=>{
    const original=sizes[i];
    while(el.scrollWidth>el.clientWidth && sizes[i]>minSizes[i]){
      sizes[i]=Math.max(minSizes[i],sizes[i]-.25);
      el.style.fontSize=sizes[i]+'px';
    }
    if(el.scrollWidth>el.clientWidth && !el.classList.contains('student-card-id')){
      el.style.whiteSpace='normal';
      sizes[i]=Math.max(minSizes[i],original*.9);
      el.style.fontSize=sizes[i]+'px';
    }
  });
  const fits=()=>data.scrollHeight<=data.clientHeight && fields.every(el=>el.scrollWidth<=el.clientWidth && el.offsetTop>=0 && el.offsetTop+el.offsetHeight<=data.clientHeight);
  for(let step=0;!fits() && step<48;step++){
    let changed=false;
    fields.forEach((el,i)=>{
      if(sizes[i]>8){sizes[i]=Math.max(8,sizes[i]-.25);el.style.fontSize=sizes[i]+'px';changed=true;}
      if(el.style.whiteSpace==='normal'){el.style.whiteSpace='nowrap';if(el.scrollWidth>el.clientWidth)el.style.whiteSpace='normal';}
    });
    if(!changed)break;
  }
  const ok=fits();
  if(ok)data.style.justifyContent='center';
  card.dataset.textFit=ok?'ok':'overflow';
  return ok;
}
function fitAllStudentCardText(root=document){
  return [...root.querySelectorAll('.student-id-card')].filter(card=>!fitStudentCardText(card)).length;
}

async function prepareStudentCards(){ if(state.role!=='admin'||!state.token||state.currentView!=='studentCards')return; const rows=cardRows.filter(r=>cardSelected.has(r.applicationId));if(!rows.length){Swal.fire('กรุณาเลือกรายชื่อ');return;}const issueDate=document.getElementById('cardIssueDate')?.value;if(!studentCardThaiDate(issueDate)){Swal.fire('กรุณาเลือกวันที่ออกบัตร');return;}if(rows.some(r=>!/^\d{11}$/.test(String(r.studentId)))){Swal.fire('พบรหัสนักศึกษาไม่ครบ 11 หลัก กรุณาตรวจสอบข้อมูล');return;}invalidateCardPreview();const token=state.token,generation=cardGeneration,b=document.getElementById('cardPrepare');b.disabled=true;let missing=0;const cards=[];try{for(const r of rows){b.textContent=`กำลังโหลดรูป ${cards.length+1}/${rows.length}`;let photo='';try{const result=await serverCall('getStaffApplicantPhotoBatch',token,[r.applicationId]);photo=safePhotoSrc(result?.[r.applicationId]);}catch(e){if(/เซสชัน/.test(e.message))throw e;}if(!cardActive(token,generation))return;if(!photo)missing++;cards.push(studentCardMarkup(r,photo,issueDate));}const grid=document.getElementById('cardPreviewGrid'), preview=document.getElementById('cardPreview'), printBtn=document.getElementById('cardPrintBtn');grid.innerHTML=cards.join('');printBtn.disabled=true;preview.classList.remove('d-none');void grid.offsetHeight;if(document.fonts)await document.fonts.ready;if(!cardActive(token,generation))return;const overflow=fitAllStudentCardText(grid);enableStudentCardZoom();document.getElementById('cardPreviewStatus').textContent=`${cards.length} บัตร · ${missing?`ไม่พบรูป ${missing} รายการ`:'รูปถ่ายครบ'}${overflow?` · ข้อความยาวเกินพื้นที่ ${overflow} บัตร กรุณาตรวจสอบข้อมูลก่อนพิมพ์`:missing?'':' · พร้อมพิมพ์'}`;printBtn.disabled=missing>0||overflow>0;}catch(e){if(cardActive(token,generation)){if(/เซสชัน/.test(e.message))await forceLogout(e.message);else Swal.fire('สร้างบัตรไม่สำเร็จ',e.message,'error');}}finally{if(cardActive(token,generation)){b.disabled=false;b.textContent='สร้างตัวอย่างบัตร';}}}
async function printStudentCards(){const b=document.getElementById('cardPrintBtn');if(!b||b.disabled||state.role!=='admin'||!state.token||state.currentView!=='studentCards')return;const token=state.token,g=cardGeneration;const root=document.getElementById('studentCardPrint');closeStudentCardZoom();root.replaceChildren(...Array.from(document.querySelectorAll('#cardPreviewGrid > .student-id-card'),card=>{const clone=card.cloneNode(true);clone.removeAttribute('tabindex');clone.removeAttribute('role');clone.removeAttribute('title');return clone;}));try{await Promise.all([...root.querySelectorAll('img')].map(i=>i.decode()));if(document.fonts)await document.fonts.ready;if(!cardActive(token,g)){root.replaceChildren();return;}root.classList.add('student-card-measuring');const overflow=fitAllStudentCardText(root);root.classList.remove('student-card-measuring');if(overflow){Swal.fire('ข้อความยาวเกินพื้นที่บัตร กรุณาตรวจสอบก่อนพิมพ์');return;}document.body.classList.add('student-card-printing');window.print();}catch(e){root.replaceChildren();Swal.fire('ไม่สามารถเตรียมรูปสำหรับพิมพ์ได้');}finally{root.classList.remove('student-card-measuring');document.body.classList.remove('student-card-printing');root.replaceChildren();}}

/* V7: accessible large preview; the original card remains the print source. */
function closeStudentCardZoom(){
  const dialog=document.getElementById('studentCardZoom');
  if(dialog?.open) dialog.close();
  dialog?.remove();
}
function enableStudentCardZoom(){
  const grid=document.getElementById('cardPreviewGrid');
  if(!grid)return;
  for(const card of grid.querySelectorAll('.student-id-card')){
    card.tabIndex=0;card.setAttribute('role','button');
    card.title='คลิกเพื่อดูบัตรขนาดใหญ่';
    card.setAttribute('aria-label','ดูบัตรขนาดใหญ่ '+(card.querySelector('.student-card-name')?.textContent||''));
    card.addEventListener('click',()=>openStudentCardZoom(card));
    card.addEventListener('keydown',e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();openStudentCardZoom(card);}});
  }
  const status=document.getElementById('cardPreviewStatus');
  if(status)status.dataset.zoomHint='คลิกที่บัตรเพื่อดูขนาดใหญ่';
}
function openStudentCardZoom(card){
  if(state.role!=='admin'||!state.token||state.currentView!=='studentCards'||!card.isConnected)return;
  closeStudentCardZoom();
  const dialog=document.createElement('dialog');dialog.id='studentCardZoom';
  dialog.setAttribute('aria-labelledby','studentCardZoomTitle');
  dialog.innerHTML='<div class="student-card-zoom-header"><strong id="studentCardZoomTitle">ตัวอย่างบัตรขนาดใหญ่</strong><button type="button" class="student-card-zoom-close" aria-label="ปิดตัวอย่างบัตร">✕</button></div><div class="student-card-zoom-stage"><div class="student-card-zoom-content"></div></div>';
  const clone=card.cloneNode(true);clone.removeAttribute('tabindex');clone.removeAttribute('role');clone.removeAttribute('title');
  dialog.querySelector('.student-card-zoom-content').append(clone);
  document.body.append(dialog);
  const stage=dialog.querySelector('.student-card-zoom-stage'),content=dialog.querySelector('.student-card-zoom-content');
  function fit(){const scale=Math.min(3,Math.max(0.1,(stage.clientWidth-24)/clone.offsetWidth),Math.max(0.1,(stage.clientHeight-24)/clone.offsetHeight));content.style.width=clone.offsetWidth*scale+'px';content.style.height=clone.offsetHeight*scale+'px';clone.style.transform='scale('+scale+')';}
  const observer=new ResizeObserver(fit);
  dialog.querySelector('button').addEventListener('click',()=>dialog.close());
  dialog.addEventListener('click',e=>{if(e.target===dialog)dialog.close();});
  dialog.addEventListener('close',()=>{observer.disconnect();dialog.remove();if(card.isConnected)card.focus({preventScroll:true});},{once:true});
  dialog.showModal();fitStudentCardText(clone);observer.observe(stage);fit();
}
