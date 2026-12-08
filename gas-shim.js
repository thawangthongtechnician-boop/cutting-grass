/* ============================================================
   gas-shim.js — ทำให้โค้ดเดิมที่เรียก google.script.run ใช้งานบน GitHub Pages ได้
   แปลงทุกการเรียกเป็น fetch POST ไปที่ Google Apps Script Web App (doPost ใน Code.gs)
   - ใช้ Content-Type: text/plain เพื่อไม่ให้เบราว์เซอร์ส่ง preflight (Apps Script ไม่รองรับ OPTIONS)
   - ข้อผิดพลาดส่งกลับเป็น Error ที่มี .message เหมือนเดิม (โค้ดเดิม เช่น isExpired() ใช้ต่อได้)
   ============================================================ */
(function(){
  'use strict';
  var CFG = window.APP_CONFIG || {};
  var TIMEOUT_MS = 120000;           // ส่งรูปหลายรูปอาจนาน — รอได้สูงสุด 2 นาที
  var LOGO_KEY = 'twt_logo_v1';

  // ฟังก์ชันที่ตอบได้ในเครื่องเลย ไม่ต้องถามเซิร์ฟเวอร์
  var LOCAL = {
    // เดิมคือ URL ของเว็บแอป — ตอนนี้คือโฟลเดอร์ที่หน้าเว็บนี้อยู่
    getAppUrl: function(){ return new URL('./', location.href).href; }
  };

  function post(fn, args){
    var url = String(CFG.API_URL || '');
    if(!/^https:\/\/script\.google\.com\/.+\/exec$/.test(url) && !/^https:\/\/script\.google\.com\/macros\/s\/.+/.test(url)){
      return Promise.reject(new Error('ยังไม่ได้ตั้งค่า API_URL ในไฟล์ config.js (ต้องเป็นลิงก์ Web App ของ Apps Script)'));
    }
    var ctl = ('AbortController' in window) ? new AbortController() : null;
    var timer = ctl ? setTimeout(function(){ ctl.abort(); }, TIMEOUT_MS) : null;
    return fetch(url, {
      method: 'POST',
      headers: {'Content-Type': 'text/plain;charset=utf-8'},
      body: JSON.stringify({fn: fn, args: args}),
      redirect: 'follow',
      credentials: 'omit',
      signal: ctl ? ctl.signal : undefined
    })
    .then(function(r){
      if(!r.ok) throw new Error('เซิร์ฟเวอร์ตอบกลับผิดปกติ (' + r.status + ')');
      return r.json().catch(function(){ throw new Error('เซิร์ฟเวอร์ตอบกลับไม่ถูกรูปแบบ — ตรวจว่า Deploy เป็น Web App แบบ "Anyone" และวาง Code.gs ล่าสุดแล้ว'); });
    })
    .then(function(j){
      if(!j || !j.ok) throw new Error((j && j.error) || 'เกิดข้อผิดพลาดจากเซิร์ฟเวอร์');
      return j.result;
    })
    .catch(function(e){
      if(e && e.name === 'AbortError') throw new Error('หมดเวลารอเซิร์ฟเวอร์ กรุณาลองใหม่อีกครั้ง');
      if(e instanceof TypeError) throw new Error('เชื่อมต่อเซิร์ฟเวอร์ไม่ได้ — ตรวจสอบอินเทอร์เน็ต');
      throw e;
    })
    .then(function(v){ if(timer) clearTimeout(timer); return v; },
          function(e){ if(timer) clearTimeout(timer); throw e; });
  }

  function call(fn, args){
    if(LOCAL[fn]) return Promise.resolve(LOCAL[fn]());
    if(fn === 'getLogo'){
      // โลโก้เปลี่ยนน้อยมาก: ใช้ค่าที่จำไว้ก่อน (เปิดแอปเร็ว/ออฟไลน์ได้) แล้วอัปเดตเงียบ ๆ ในเบื้องหลัง
      var cached = '';
      try{ cached = localStorage.getItem(LOGO_KEY) || ''; }catch(e){}
      var fresh = post(fn, args).then(function(u){
        try{ if(u) localStorage.setItem(LOGO_KEY, u); }catch(e){}
        return u;
      });
      if(cached){ fresh.catch(function(){}); return Promise.resolve(cached); }
      return fresh;
    }
    return post(fn, args);
  }

  function runner(ok, fail){
    return new Proxy({}, {
      get: function(_, name){
        if(typeof name !== 'string' || name === 'then') return undefined;
        if(name === 'withSuccessHandler') return function(f){ return runner(f, fail); };
        if(name === 'withFailureHandler') return function(f){ return runner(ok, f); };
        if(name === 'withUserObject')     return function(){ return runner(ok, fail); };
        return function(){
          var args = Array.prototype.slice.call(arguments);
          call(name, args).then(
            function(r){ if(ok) ok(r); },
            function(e){ if(fail) fail(e); else console.error(name, e); }
          );
        };
      }
    });
  }

  window.google = window.google || {};
  window.google.script = { run: runner(null, null) };

  /* จำการเข้าสู่ระบบ: เก็บเฉพาะโทเค็นใน localStorage (หน้าแรกและหน้าจัดการใช้ร่วมกัน) — ถูกต้องหรือไม่ให้เซิร์ฟเวอร์ตัดสินเสมอ
     เซิร์ฟเวอร์ตั้งอายุ 10 วันนับจากวันที่ล็อกอิน; t ฝั่งนี้เป็นแค่ตัวกรองเบื้องต้น */
  var SKEY = 'twt_session_v1', MAXAGE = 10 * 86400000;
  function readS(){ try{ return JSON.parse(localStorage.getItem(SKEY) || 'null'); }catch(e){ return null; } }
  window.TWT_SESSION = {
    save: function(r){
      if(!r || !r.token || !r.remember) return;
      var cur = readS(), t = (cur && cur.token === r.token && cur.t) ? cur.t : Date.now();   // ไม่ต่ออายุเอง
      try{ localStorage.setItem(SKEY, JSON.stringify({token: r.token, t: t})); }catch(e){}
    },
    load: function(){
      var s = readS();
      if(s && s.token && s.t && Date.now() - s.t < MAXAGE) return s;
      this.clear(); return null;
    },
    clear: function(){ try{ localStorage.removeItem(SKEY); }catch(e){} }
  };
})();
