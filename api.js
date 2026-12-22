/*
 * เชื่อมหน้าเว็บบน GitHub Pages กับ Google Apps Script ของครอบครัว
 * ที่อยู่ของ Apps Script เก็บในเครื่องผู้ใช้เท่านั้น ไม่อยู่ในโค้ดนี้ เพราะ repo อาจเป็นสาธารณะ
 */
'use strict';
{
  const KEY = 'jarServer', idOf = (s) => (String(s).match(/^https:\/\/script\.google\.com\/macros\/s\/([\w-]{20,})\/exec/) || [])[1] || '';
  const read = () => { try { return localStorage.getItem(KEY) || ''; } catch (e) { return ''; } };
  let server = read(), offered = (location.hash.match(/^#s=([\w-]{20,})$/) || [])[1] || '';
  if (location.hash) history.replaceState(null, '', location.pathname);

  const send = async (name, token, a) => {
    if (!server) throw new Error('ยังไม่ได้เชื่อมต่อ');
    // text/plain เพื่อไม่ให้เบราว์เซอร์ส่งคำขอ preflight ซึ่ง Apps Script ไม่รองรับ
    const r = await fetch(`https://script.google.com/macros/s/${server}/exec?api=1`, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ name, token, a }) });
    return JSON.parse(await r.text());
  };
  /* รูปแบบเดียวกับ google.script.run เพื่อให้โค้ดหน้าเว็บใช้ร่วมกันได้ */
  window.google = { script: { get run() {
    let ok = () => { }, no = () => { };
    const run = { withSuccessHandler: (f) => { ok = f; return run; }, withFailureHandler: (f) => { no = f; return run; }, api: (n, t, a) => { send(n, t, a).then(ok, no); } };
    return run;
  } } };

  const ask = (value, note) => {
    const d = document.createElement('dialog');
    d.setAttribute('aria-label', 'เชื่อมต่อกับแอปของครอบครัว');
    d.innerHTML = `<form><div class="row"><button type="button" class="round" aria-label="ย้อนกลับ" style="background:#fff;font-size:22px">‹</button><h1>เชื่อมต่อครั้งแรก</h1></div><p></p><label for="srv">ลิงก์ Web app จาก Apps Script<input id="srv" type="url" required placeholder="https://script.google.com/macros/s/…/exec"></label><p class="err" role="alert"></p><button class="btn">เชื่อมต่อ</button></form>`;
    d.querySelector('p').textContent = note;
    d.querySelector('input').value = value;
    d.querySelector('button').onclick = () => { if (read()) d.close(); else history.back(); };
    d.addEventListener('cancel', (e) => { if (!read()) e.preventDefault(); });
    d.querySelector('form').addEventListener('submit', async (e) => {
      e.preventDefault(); e.stopPropagation();
      const err = d.querySelector('.err'), id = idOf(d.querySelector('input').value.trim()), b = d.querySelector('.btn');
      err.textContent = '';
      if (!id) { err.textContent = 'ลิงก์ต้องขึ้นต้นด้วย https://script.google.com/macros/s/ และลงท้ายด้วย /exec'; return; }
      b.disabled = true; const old = server; server = id;
      try {
        const r = await send('members'); if (!r.ok) throw new Error(r.error);
        try { localStorage.setItem(KEY, id); if (old !== id) { localStorage.removeItem('jarToken'); localStorage.removeItem('jarFaces'); } } catch (x) { /* ใช้ได้เฉพาะรอบนี้ */ }
        location.reload();
      } catch (x) { server = old; b.disabled = false; err.textContent = 'เชื่อมต่อไม่ได้ ตรวจว่าใช้โค้ดรุ่น 15 ขึ้นไป และ Deploy แบบ Who has access: Anyone'; }
    });
    document.body.append(d); d.showModal();
  };
  addEventListener('DOMContentLoaded', () => {
    const full = offered && `https://script.google.com/macros/s/${offered}/exec`;
    if (!server) ask(full, full ? 'ตรวจว่าได้ลิงก์นี้จากคนในครอบครัว แล้วแตะเชื่อมต่อ' : 'วางลิงก์ครั้งเดียว เครื่องนี้จะจำไว้ให้');
    else if (offered && offered !== server) ask(full, 'ลิงก์นี้เป็นคนละแอปกับที่ใช้อยู่ ถ้าไม่ได้ขอเปลี่ยน ให้แตะย้อนกลับ');
  });
}
