/* ============================================================
   pwa.js — ลงทะเบียน Service Worker + แถบชวน "ติดตั้งแอป"
   (Android/Chrome/Edge: ปุ่มติดตั้ง · iPhone/iPad: คำแนะนำ "เพิ่มไปยังหน้าจอโฮม")
   ============================================================ */
(function(){
  'use strict';
  if('serviceWorker' in navigator && location.protocol !== 'file:'){
    window.addEventListener('load', function(){
      navigator.serviceWorker.register('./sw.js').catch(function(e){ console.warn('SW:', e); });
    });
  }

  var standalone = (window.matchMedia && matchMedia('(display-mode: standalone)').matches) || navigator.standalone === true;
  if(standalone) return;                                   // ติดตั้งแล้ว ไม่ต้องชวน

  var KEY = 'twt_install_dismissed';
  try{ var t = Number(localStorage.getItem(KEY) || 0); if(t && Date.now() - t < 7*86400000) return; }catch(e){}

  var deferred = null, bar = null;

  function hide(remember){
    if(bar){ bar.remove(); bar = null; }
    if(remember){ try{ localStorage.setItem(KEY, String(Date.now())); }catch(e){} }
  }
  function show(msg, btnText, onBtn){
    if(bar || !document.body) return;
    bar = document.createElement('div');
    bar.setAttribute('role', 'dialog');
    bar.style.cssText = 'position:fixed;left:12px;right:12px;bottom:12px;z-index:9000;max-width:520px;margin:0 auto;'
      + 'background:#1B3A6B;color:#fff;border-radius:14px;padding:12px 14px;display:flex;align-items:center;gap:10px;'
      + 'box-shadow:0 6px 24px rgba(0,0,0,.35);font:600 15px/1.45 Sarabun,system-ui,sans-serif';
    var img = document.createElement('img');
    img.src = 'icons/icon-192.png'; img.alt = ''; img.style.cssText = 'width:40px;height:40px;border-radius:9px;flex:none';
    var span = document.createElement('span'); span.style.flex = '1'; span.textContent = msg;
    bar.appendChild(img); bar.appendChild(span);
    if(btnText){
      var b = document.createElement('button'); b.textContent = btnText;
      b.style.cssText = 'background:#26A96B;color:#fff;border:0;border-radius:10px;padding:9px 14px;font:700 15px Sarabun,system-ui,sans-serif;cursor:pointer;flex:none';
      b.onclick = onBtn; bar.appendChild(b);
    }
    var x = document.createElement('button'); x.textContent = '✕'; x.setAttribute('aria-label', 'ปิด');
    x.style.cssText = 'background:none;border:0;color:#fff;font-size:20px;cursor:pointer;opacity:.8;flex:none;padding:4px 6px';
    x.onclick = function(){ hide(true); };
    bar.appendChild(x);
    document.body.appendChild(bar);
  }

  window.addEventListener('beforeinstallprompt', function(e){
    e.preventDefault(); deferred = e;
    show('ติดตั้งแอป "แจ้งตัดหญ้า" ไว้ที่หน้าจอเครื่อง เปิดใช้ได้เร็วขึ้น', 'ติดตั้ง', function(){
      if(!deferred) return;
      deferred.prompt();
      deferred.userChoice.then(function(){ deferred = null; hide(false); });
    });
  });
  window.addEventListener('appinstalled', function(){ hide(false); });

  // iOS Safari ไม่มี beforeinstallprompt — แสดงคำแนะนำเอง
  var ua = navigator.userAgent || '';
  var isIOS = /iphone|ipad|ipod/i.test(ua) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
  var isSafari = /safari/i.test(ua) && !/crios|fxios|edgios|chrome|android/i.test(ua);
  if(isIOS && isSafari){
    window.addEventListener('load', function(){
      setTimeout(function(){ show('ติดตั้งแอป: แตะปุ่มแชร์ ⬆️ ด้านล่างจอ แล้วเลือก "เพิ่มไปยังหน้าจอโฮม"'); }, 2500);
    });
  }
})();
