// ثيم الكرسمس ونهاية السنة: يشتغل بس بشهر 12 من 2026 ويختفي وحده بعده
(function () {
  const d = new Date();
  if (!(d.getFullYear() === 2026 && d.getMonth() === 11)) return;

  const css = `
  :root{--navy:#123B2C;--brown:#B3202A}
  .paper,.paper *{--navy:#2B2137;--brown:#B05E2D}
  .side{background:linear-gradient(180deg,#0E3024 0%,#123B2C 60%,#16482F 100%)!important;position:relative}
  .kpi.main,.dt.hi{background:#123B2C!important;border-color:#123B2C!important}
  .big{background:linear-gradient(135deg,#B3202A,#8E1820)!important;box-shadow:0 10px 30px rgba(179,32,42,.3)!important;position:relative;overflow:hidden}
  .big::after{content:"🎄";position:absolute;font-size:64px;opacity:.18;inset-inline-start:18px;bottom:8px}
  .nav a:hover{background:rgba(255,255,255,.08)!important}.nav a[aria-current=page]{background:#B3202A!important}
  .brand{position:relative}
  .brand .hat{position:absolute;top:-16px;inset-inline-start:2px;width:34px;transform:rotate(-18deg);pointer-events:none}
  .xm-greet{margin:-8px 8px 0;padding:8px 12px;border-radius:12px;background:rgba(255,255,255,.08);color:#F6E7B4;font-size:13px;font-weight:600;text-align:center}
  .xm-lights{position:absolute;top:0;inset-inline:0;height:14px;display:flex;justify-content:space-around;pointer-events:none}
  .xm-lights i{width:8px;height:11px;border-radius:50% 50% 50% 50%/60% 60% 40% 40%;margin-top:3px;animation:xmb 1.6s infinite}
  .xm-lights i:nth-child(4n+1){background:#FF4D4D}.xm-lights i:nth-child(4n+2){background:#FFD84D;animation-delay:.4s}
  .xm-lights i:nth-child(4n+3){background:#4DFF88;animation-delay:.8s}.xm-lights i:nth-child(4n){background:#4DB8FF;animation-delay:1.2s}
  @keyframes xmb{0%,100%{opacity:1;filter:drop-shadow(0 0 4px currentColor)}50%{opacity:.35}}
  #xm-snow{position:fixed;inset:0;pointer-events:none;z-index:60}
  .login{background:linear-gradient(180deg,#0E3024,#123B2C)!important}
  @media (prefers-reduced-motion:reduce){.xm-lights i{animation:none}#xm-snow{display:none}}
  @media print{#xm-snow,.xm-lights,.xm-greet,.brand .hat{display:none!important}}`;
  const st = document.createElement('style'); st.textContent = css; document.head.appendChild(st);

  const hat = '<svg class="hat" viewBox="0 0 64 56" aria-hidden="true"><path d="M8 44 C14 20 30 6 50 10 C44 16 42 26 44 40 Z" fill="#D7262F"/><rect x="2" y="40" width="48" height="12" rx="6" fill="#fff"/><circle cx="52" cy="12" r="7" fill="#fff"/></svg>';

  function decorate() {
    const brand = document.querySelector('.side .brand');
    if (brand && !brand.querySelector('.hat')) brand.insertAdjacentHTML('afterbegin', hat);
    const side = document.querySelector('.side');
    if (side && !side.querySelector('.xm-lights')) {
      side.insertAdjacentHTML('afterbegin', '<div class="xm-lights" aria-hidden="true">' + '<i></i>'.repeat(14) + '</div>');
      brand && brand.insertAdjacentHTML('afterend', '<div class="xm-greet">🎄 كل عام وانتم بخير · 2027 سعيدة ✨</div>');
    }
    // snow(); — الثلج مطفي: يرسم بلا توقف ويثقّل التلفون
  }

  function snow() {
    if (document.getElementById('xm-snow') || matchMedia('(prefers-reduced-motion: reduce)').matches) return;
    const c = document.createElement('canvas'); c.id = 'xm-snow'; c.setAttribute('aria-hidden', 'true');
    document.body.appendChild(c);
    const x = c.getContext('2d'); let W, H, flakes = [];
    const size = () => { W = c.width = innerWidth; H = c.height = innerHeight; };
    size(); addEventListener('resize', size);
    const n = Math.min(70, Math.round(innerWidth / 18));
    for (let i = 0; i < n; i++) flakes.push({ x: Math.random() * W, y: Math.random() * H, r: 1 + Math.random() * 2.6, s: .3 + Math.random() * .9, w: Math.random() * 6.28 });
    (function tick() {
      x.clearRect(0, 0, W, H); x.fillStyle = 'rgba(190,215,240,.9)';
      x.shadowColor = 'rgba(120,140,170,.5)'; x.shadowBlur = 2;
      for (const f of flakes) {
        f.y += f.s; f.w += .01; f.x += Math.sin(f.w) * .4;
        if (f.y > H + 5) { f.y = -5; f.x = Math.random() * W; }
        x.beginPath(); x.arc(f.x, f.y, f.r, 0, 6.28); x.fill();
      }
      requestAnimationFrame(tick);
    })();
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', decorate); else decorate();
})();
