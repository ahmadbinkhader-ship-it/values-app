/* زر «ثبّت التطبيق على هاتفك» — يظهر في المتصفح فقط (https)، ولا يظهر داخل نسخة Microsoft Store/Electron أو بعد التثبيت */
(function () {
  if (!/^https?:$/.test(location.protocol)) return;
  var standalone = matchMedia('(display-mode: standalone)').matches || navigator.standalone;
  if (standalone) return;
  if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(function () {});
  var ua = navigator.userAgent, isIOS = /iphone|ipad|ipod/i.test(ua) || (/Macintosh/.test(ua) && navigator.maxTouchPoints > 1);
  var isMobile = isIOS || /android/i.test(ua);
  if (!isMobile) return;
  var deferred = null, btn = null;
  function css(el, o) { for (var k in o) el.style[k] = o[k]; }
  function show() {
    if (btn) return;
    btn = document.createElement('button');
    btn.type = 'button';
    btn.textContent = '📲 ثبّت التطبيق على هاتفك';
    css(btn, { position: 'fixed', insetInline: '16px', bottom: '16px', zIndex: 99999, padding: '14px 18px', border: '0', borderRadius: '14px', background: '#0f5a46', color: '#fff', font: '700 17px Tajawal,sans-serif', boxShadow: '0 6px 22px rgba(0,0,0,.3)' });
    var x = document.createElement('span'); x.textContent = ' ✕'; x.style.opacity = '.7'; x.style.marginInlineStart = '10px';
    x.onclick = function (e) { e.stopPropagation(); btn.remove(); try { sessionStorage.setItem('ip-x', '1'); } catch (_) {} };
    btn.appendChild(x);
    btn.onclick = onTap;
    document.body.appendChild(btn);
  }
  function onTap() {
    if (deferred) { deferred.prompt(); deferred.userChoice.then(function () { deferred = null; if (btn) btn.remove(); }); return; }
    help(isIOS
      ? 'اضغط زر المشاركة <b>⬆️</b> أسفل Safari، ثم اختر <b>«إضافة إلى الشاشة الرئيسية»</b>.'
      : 'اضغط قائمة المتصفح <b>⋮</b> أعلى الشاشة، ثم اختر <b>«تثبيت التطبيق»</b> أو <b>«إضافة إلى الشاشة الرئيسية»</b>.');
  }
  function help(html) {
    var d = document.createElement('div');
    css(d, { position: 'fixed', inset: '0', background: 'rgba(0,0,0,.55)', zIndex: 100000, display: 'grid', placeItems: 'center', padding: '20px' });
    d.innerHTML = '<div style="background:#fff;color:#17231f;border-radius:16px;padding:22px;max-width:360px;font:17px/1.9 Tajawal,sans-serif;direction:rtl;text-align:center">' + html + '<br><button style="margin-top:12px;padding:10px 22px;border:0;border-radius:10px;background:#0f5a46;color:#fff;font:inherit">حسنًا</button></div>';
    d.onclick = function (e) { if (e.target === d || e.target.tagName === 'BUTTON') d.remove(); };
    document.body.appendChild(d);
  }
  addEventListener('beforeinstallprompt', function (e) { e.preventDefault(); deferred = e; });
  addEventListener('appinstalled', function () { if (btn) btn.remove(); });
  var dismissed = false; try { dismissed = sessionStorage.getItem('ip-x'); } catch (_) {}
  if (!dismissed) addEventListener('load', function () { setTimeout(show, 1200); });
})();
