// Shared helpers for the BSC letters pages.
window.BSC = (() => {
  const reduce = matchMedia('(prefers-reduced-motion: reduce)').matches;

  function hearts(x, y){
    if (reduce) return;
    const glyphs = ['♥','♥','✦','♥'];
    const colors = ['#ff5fa8','#45b8ff','#5fd46a','#ff5fa8'];
    for (let i = 0; i < 16; i++){
      const h = document.createElement('span');
      h.className = 'heart';
      h.textContent = glyphs[i % glyphs.length];
      h.style.color = colors[i % colors.length];
      h.style.left = x + 'px'; h.style.top = y + 'px';
      const a = Math.random() * Math.PI * 2, d = 90 + Math.random() * 140;
      h.style.setProperty('--dx', Math.cos(a) * d + 'px');
      h.style.setProperty('--dy', Math.sin(a) * d - 60 + 'px');
      h.style.setProperty('--r', (Math.random() * 120 - 60) + 'deg');
      document.body.appendChild(h);
      setTimeout(() => h.remove(), 1700);
    }
  }

  function api(){ return (window.BSC_API || '').trim(); }

  // Apps Script accepts a "simple" POST (text/plain), which avoids a CORS preflight.
  async function send(payload){
    const res = await fetch(api(), { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify(payload) });
    return res.json();
  }

  async function load(key){
    const res = await fetch(api() + '?d=' + encodeURIComponent(key));
    return res.json();
  }

  const wait = ms => new Promise(r => setTimeout(r, reduce ? 0 : ms));

  return { hearts, api, send, load, wait, reduce };
})();
