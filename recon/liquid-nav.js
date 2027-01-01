/* Liquid navigation: progressive enhancement, no effect on routing or content. */
(function(){
  var reduce=window.matchMedia&&matchMedia('(prefers-reduced-motion: reduce)').matches;
  function liquid(host,itemSel){
    if(!host||host.classList.contains('lq-host'))return;
    host.classList.add('lq-host');
    var pill=document.createElement('span');pill.className='lq-pill';pill.setAttribute('aria-hidden','true');
    host.appendChild(pill);
    var cur=null,timer=0,hot=null;
    function box(el){/* offset* ignores hover lifts and reveal transforms */
      var l=0,t=0,n=el;while(n&&n!==host){l+=n.offsetLeft;t+=n.offsetTop;n=n.offsetParent;}
      return {l:l,t:t,w:el.offsetWidth,h:el.offsetHeight};}
    function go(el,animate){
      if(hot&&hot!==el)hot.classList.remove('lq-hot');
      if(!el||!el.offsetParent){pill.classList.remove('on');cur=null;hot=null;return;}
      hot=el;el.classList.add('lq-hot');
      var b=box(el),fast='.18s',slow='.42s';
      if(animate&&cur&&!reduce){
        /* leading edge fast, trailing edge slow = the stretch */
        var right=b.l>cur.l, down=b.t>cur.t;
        pill.style.setProperty('--lq-l',right?slow:fast);
        pill.style.setProperty('--lq-w',right?fast:slow);
        pill.style.setProperty('--lq-t',down?slow:fast);
        pill.style.setProperty('--lq-h',down?fast:slow);
        pill.classList.add('anim','moving');
        clearTimeout(timer);timer=setTimeout(function(){pill.classList.remove('moving')},200);
        /* stretch: extend toward target first, then settle on it */
        pill.style.left=b.l+'px';pill.style.top=b.t+'px';pill.style.width=b.w+'px';pill.style.height=b.h+'px';
      }else{
        pill.classList.remove('anim');
        pill.style.left=b.l+'px';pill.style.top=b.t+'px';pill.style.width=b.w+'px';pill.style.height=b.h+'px';
      }
      pill.classList.add('on');cur=b;
    }
    function active(){return host.querySelector(itemSel+'.active,'+itemSel+'[aria-current="page"]');}
    function home(animate){go(active(),animate);}
    host.addEventListener('mouseover',function(e){var a=e.target.closest(itemSel);if(a&&host.contains(a))go(a,true);});
    host.addEventListener('mouseleave',function(){home(true);});
    host.addEventListener('focusin',function(e){var a=e.target.closest(itemSel);if(a)go(a,true);});
    host.addEventListener('focusout',function(e){if(!host.contains(e.relatedTarget))home(true);});
    var last=active();
    new MutationObserver(function(){var a=active();if(a!==last){last=a;if(!host.matches(':hover'))home(true);}}).observe(host,{subtree:true,attributes:true,attributeFilter:['class'],childList:true});
    if(window.ResizeObserver)new ResizeObserver(function(){if(!host.matches(':hover'))home(false);}).observe(host);
    else window.addEventListener('resize',function(){home(false);});
    if(document.fonts&&document.fonts.ready)document.fonts.ready.then(function(){home(false);});
    home(false);
  }
  function init(){
    liquid(document.getElementById('navLinks')||document.querySelector('.rc-nav'),'a');
    var rail=document.getElementById('toolRail');
    if(rail){ if(rail.querySelector('.tool-tab'))liquid(rail,'.tool-tab');
      else new MutationObserver(function(m,o){if(rail.querySelector('.tool-tab')){o.disconnect();liquid(rail,'.tool-tab');}}).observe(rail,{childList:true}); }
  }
  if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',init);else init();
})();

/* copyright year */
(function(){var y=document.getElementById('yr');if(y)y.textContent=new Date().getFullYear();})();
