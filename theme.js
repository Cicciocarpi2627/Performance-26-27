/* Tema Day/Night condiviso da tutte le pagine (scelta salvata in localStorage: hubTheme = day | night) */
(function(){
  var KEY='hubTheme',root=document.documentElement;
  function get(){try{return localStorage.getItem(KEY)==='night'?'night':'day';}catch(e){return 'day';}}
  function apply(m){
    if(m==='night')root.setAttribute('data-theme','night');else root.removeAttribute('data-theme');
    var mt=document.querySelector('meta[name="theme-color"]');if(mt)mt.setAttribute('content',m==='night'?'#0F1115':'#c8102e');
    var b=document.getElementById('hubThemeBtn');if(b)b.textContent=m==='night'?'☀ Day':'☾ Night';
    try{if(window.Chart&&Chart.instances)Object.values(Chart.instances).forEach(function(c){nightChart(c);c.update('none');});}catch(e){}
  }
  window.setHubTheme=function(m){try{localStorage.setItem(KEY,m);}catch(e){}apply(m);};
  apply(get());

  var css='html[data-theme="night"]{color-scheme:dark;'+
   '--bg:#0F1115;--bg2:#1A1D24;--bg3:#232831;--border:#2B303A;--text:#E7E9EE;--text2:#9AA3B2;'+
   '--accent-light:rgba(220,38,38,.18);'+
   '--surface:#1A1D24;--surface-2:#232831;--surface-3:#2B303A;--line:#2B303A;--line-soft:#252A33;--text-dim:#9AA3B2;--text-faint:#6B7280;--red-light:rgba(200,16,46,.2);'+
   '--ink:#E7E9EE;--ink-2:#C9CED8;--cond:#9AA3B2;--pm:#9AA3B2;--red-bg:rgba(200,16,46,.18);--green-bg:rgba(22,163,74,.18);--yellow-bg:rgba(217,119,6,.18);'+
   '--muted:#9AA3B2;--sidebar:#14171C;--sidebar-t:#9AA3B2;--accent-osteo-light:rgba(200,16,46,.18);--accent-perf-light:rgba(200,16,46,.18);}'+
   'html[data-theme="night"] body{background:var(--bg);color:var(--text)}'+
   'html[data-theme="night"] input,html[data-theme="night"] select,html[data-theme="night"] textarea{background-color:var(--bg2);color:var(--text);border-color:var(--border)}'+
   'html[data-theme="night"] option{background:#1A1D24;color:#E7E9EE}'+
   'html[data-theme="night"] ::placeholder{color:#6B7280}'+
   'html[data-theme="night"] table,html[data-theme="night"] th,html[data-theme="night"] td{border-color:var(--border)}'+
   'html[data-theme="night"] table.dt tr.team-row td{background:rgba(220,38,38,.16)!important}'+
   'html[data-theme="night"] .kpi-tog.grp2{background:rgba(124,58,237,.16)}html[data-theme="night"] .kpi-tog.grp3{background:rgba(220,38,38,.16)}html[data-theme="night"] .kpi-tog.grp4{background:rgba(217,119,6,.16)}html[data-theme="night"] .kpi-tog.grp7{background:var(--bg3)}'+
   'html[data-theme="night"] #gate{background:var(--bg)}html[data-theme="night"] #gate .card{background:var(--bg2)}'+
   'html[data-theme="night"] #sidebar{background:var(--sidebar)}'+
   'html[data-theme="night"] .sb-item:hover,html[data-theme="night"] .sb-item.active-osteo,html[data-theme="night"] .sb-item.active-perf,html[data-theme="night"] .pill-perf,html[data-theme="night"] .es-link,html[data-theme="night"] .tag-purple{background:rgba(200,16,46,.2)}'+
   'html[data-theme="night"] .btn-danger:hover{background:rgba(220,38,38,.25)}'+
   'html[data-theme="night"] .tag-gray,html[data-theme="night"] .tabs,html[data-theme="night"] .es-img,html[data-theme="night"] .es-builder,html[data-theme="night"] thead,html[data-theme="night"] tbody tr:hover,html[data-theme="night"] table.tt th,html[data-theme="night"] table.injt th{background:var(--bg3)}'+
   'html[data-theme="night"] .tab.on-osteo,html[data-theme="night"] .tab.on-perf,html[data-theme="night"] .inp:focus,html[data-theme="night"] .gsi-btn,html[data-theme="night"] .tt-wrap,html[data-theme="night"] .scheda-view,html[data-theme="night"] #player-home .ph-rep select,html[data-theme="night"] #player-home .ph-rep button{background:var(--bg2);color:var(--text)}'+
   'html[data-theme="night"] img:not([src*="logo"]){opacity:.92}'+
   '#hubThemeBtn{position:fixed;right:14px;bottom:14px;z-index:99999;border:1px solid var(--border,#E5E7EB);background:var(--bg2,#fff);color:var(--text,#1F2937);font:700 12px "DM Sans",Inter,sans-serif;padding:8px 14px;border-radius:999px;cursor:pointer;box-shadow:0 4px 14px rgba(0,0,0,.18)}'+
   '@media print{#hubThemeBtn{display:none!important}}';
  var st=document.createElement('style');st.id='hubThemeCss';st.textContent=css;(document.head||root).appendChild(st);

  /* Chart.js: griglia e testi leggibili in Night */
  var orig=new WeakMap();
  function setCol(o,night,nightColor){
    if(!o)return;
    if(!orig.has(o))orig.set(o,{v:o.color});
    var d=orig.get(o).v;
    if(night)o.color=nightColor;else if(d===undefined)delete o.color;else o.color=d;
  }
  function nightChart(c){
    var n=root.getAttribute('data-theme')==='night';
    var co=(c.config&&c.config.options)||{};var sc=co.scales||{};
    Object.keys(sc).forEach(function(k){
      var s=sc[k];if(!s||typeof s!=='object')return;
      if(n){s.grid=s.grid||{};s.ticks=s.ticks||{};}
      setCol(s.grid,n,'#2B303A');setCol(s.ticks,n,'#9AA3B2');
    });
    var pl=co.plugins,lg=pl&&pl.legend&&pl.legend.labels;
    setCol(lg,n,'#9AA3B2');
  }
  function hookChart(){
    if(!window.Chart||window.__hubChartHooked)return;
    window.__hubChartHooked=true;
    Chart.register({id:'hubNight',beforeUpdate:function(c){nightChart(c);}});
    Object.values(Chart.instances||{}).forEach(function(c){nightChart(c);c.update('none');});
  }
  function ready(){
    if(!document.getElementById('hubThemeBtn')&&!document.getElementById('th-day')){
      var b=document.createElement('button');b.id='hubThemeBtn';b.type='button';b.title='Day / Night';
      b.onclick=function(){setHubTheme(root.getAttribute('data-theme')==='night'?'day':'night');};
      document.body.appendChild(b);apply(get());
    }
    hookChart();
    var n=0,iv=setInterval(function(){hookChart();if(window.__hubChartHooked||++n>40)clearInterval(iv);},250);
  }
  if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',ready);else ready();
})();
