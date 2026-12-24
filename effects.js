/* Hiệu ứng lễ hội. Dùng: <script src="effects.js" defer></script>
   Xem thử: thêm ?fx=noel | newyear | tet | women | liberation | national | moon | off */
(function () {
  // Ngày dương của mùng 1 Tết và rằm tháng 8 (Trung thu). Hết năm 2035 thì bổ sung thêm.
  var TET = ['2027-02-06','2028-01-26','2029-02-13','2030-02-02','2031-01-23','2032-02-11','2033-01-31','2034-02-19','2035-02-08'];
  var MOON = ['2027-09-15','2028-10-03','2029-09-22','2030-09-12','2031-10-01','2032-09-19','2033-09-08','2034-09-27','2035-09-16'];

  var THEMES = {
    noel:       { items: ['dot','dot','dot','❄'], text: '🎄 Giáng Sinh an lành!' },
    newyear:    { items: ['🎉','✨','🎊'],         text: '🎆 Chúc mừng năm mới!' },
    tet:        { items: ['🌼','🌸','🌼','🧧'],    text: '🧧 Chúc mừng năm mới, an khang thịnh vượng!' },
    women:      { items: ['🌸','🌷','💐'],         text: '🌷 Chúc mừng ngày Phụ nữ!' },
    liberation: { items: ['⭐','✨'],              text: '⭐ Mừng lễ 30/4 – 1/5!' },
    national:   { items: ['⭐','✨'],              text: '⭐ Mừng Quốc khánh 2/9!' },
    moon:       { items: ['🏮','✨','🥮'],         text: '🏮 Trung thu vui vẻ!' }
  };

  function near(list, now, before, after) {
    var today = Date.UTC(now.getFullYear(), now.getMonth(), now.getDate());
    return list.some(function (s) {
      var diff = (today - Date.parse(s)) / 86400000;
      return diff >= -before && diff <= after;
    });
  }

  function pick(now) {
    var md = (now.getMonth() + 1) * 100 + now.getDate();
    if (near(TET, now, 14, 9)) return 'tet';
    if (md >= 1201 && md <= 1226) return 'noel';
    if (md >= 1227 || md <= 103) return 'newyear';
    if ((md >= 307 && md <= 308) || (md >= 1019 && md <= 1020)) return 'women';
    if (md >= 425 && md <= 502) return 'liberation';
    if (md >= 828 && md <= 903) return 'national';
    if (near(MOON, now, 7, 1)) return 'moon';
    return null;
  }

  var forced = new URLSearchParams(location.search).get('fx');
  var theme = THEMES[forced === null ? pick(new Date()) : forced];
  if (!theme) return;

  var canvas = document.createElement('canvas');
  canvas.setAttribute('aria-hidden', 'true');
  canvas.style.cssText = 'position:fixed;inset:0;width:100%;height:100%;pointer-events:none;z-index:9998';
  var btn = document.createElement('button');
  btn.type = 'button';
  btn.style.cssText = 'position:fixed;left:10px;bottom:10px;z-index:9999;padding:7px 12px;border-radius:99px;border:1px solid #cbd5e1;background:#fff;color:#334155;font-size:12px;cursor:pointer';
  document.body.append(canvas, btn);

  var ctx = canvas.getContext('2d'), parts = [], frame = 0, last = 0, W, H;
  var on = !window.matchMedia('(prefers-reduced-motion: reduce)').matches;
  try { var saved = localStorage.getItem('fx'); if (saved) on = saved === 'on'; } catch (e) {}

  function resize() {
    var r = window.devicePixelRatio || 1;
    W = innerWidth; H = innerHeight;
    canvas.width = W * r; canvas.height = H * r;
    ctx.setTransform(r, 0, 0, r, 0, 0);
  }

  function make() {
    var item = theme.items[Math.floor(Math.random() * theme.items.length)];
    return { item: item, x: Math.random() * W, y: Math.random() * H,
             size: item === 'dot' ? 2 + Math.random() * 3 : 11 + Math.random() * 9,
             speed: 25 + Math.random() * 45, phase: Math.random() * 6.28 };
  }

  function draw(t) {
    var dt = Math.min((t - last) / 1000, 0.05); last = t;
    ctx.clearRect(0, 0, W, H);
    parts.forEach(function (p) {
      p.y += p.speed * dt;
      p.x += Math.sin(t / 900 + p.phase) * 20 * dt;
      if (p.y > H + 20) { p.y = -20; p.x = Math.random() * W; }
      ctx.globalAlpha = 0.75;
      if (p.item === 'dot') {
        ctx.fillStyle = '#9cc3ee';   // xanh nhạt để thấy được trên nền sáng
        ctx.beginPath(); ctx.arc(p.x, p.y, p.size, 0, 6.29); ctx.fill();
      } else {
        ctx.fillStyle = '#60a5fa';
        ctx.font = p.size + 'px sans-serif';
        ctx.fillText(p.item, p.x, p.y);
      }
    });
    frame = requestAnimationFrame(draw);
  }

  function apply() {
    cancelAnimationFrame(frame);
    btn.textContent = on ? theme.text + ' (tắt)' : 'Bật hiệu ứng lễ';
    if (!on) { ctx.clearRect(0, 0, W, H); return; }
    var count = Math.min(60, Math.round(W / 18));
    parts = Array.from({ length: count }, make);
    frame = requestAnimationFrame(draw);
  }

  btn.onclick = function () {
    on = !on;
    try { localStorage.setItem('fx', on ? 'on' : 'off'); } catch (e) {}
    apply();
  };
  addEventListener('resize', resize);
  resize(); apply();
})();
