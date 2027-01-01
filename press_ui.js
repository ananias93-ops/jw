/* '기상'을 켜면 좌측 메뉴의 '위젯 다운로드' 칸이 '기압선' 버튼으로 바뀜(air_temp_ui.js 가 showPress 호출).
   기압선을 켜면 지도를 동아시아로 넓혀 고기압 세력을 보여주고, 날짜를 넘기거나 재생할 수 있음. 끄면 보던 위치로 돌아감
   저수온 화면: 해면기압(시베리아 고기압), 고수온 화면: 500hPa 고도(북태평양 고기압 5880선)
   자료는 press.js (press.py, 유럽중기예보센터 ECMWF 공개자료) */
(function(){
  var K={low:{k:'s',t:'시베리아 고기압',sub:'지상 기압',hi:1032,u:'hPa',c:'#5b95ff',step:8,fill:'1032hPa 이상',line:'등압선 (4hPa 간격)'},
         high:{k:'u',t:'북태평양 고기압',sub:'상공 약 5.5km',hi:5880,u:'m',c:'#ff8a5c',step:120,fill:'5880m 이상',line:'등고선 (60m 간격)'}};
  var css=document.createElement('style');
  css.textContent='.press-btn{display:none!important;width:100%;font:inherit;font-size:13.5px;background:none;cursor:pointer;text-align:left;}body.wx-on header .press-btn{display:flex!important;}body.wx-on header a.dl-btn{display:none!important;}.press-btn.active{background:#f1f1f1;color:#1b1b1b;border-color:#f1f1f1;}.press-btn.active .tab-sub{color:#555;}'
   +'.press-on .leaflet-marker-pane,.press-on .leaflet-shadow-pane,.press-on .leaflet-overlay-pane,.press-on .leaflet-wrn-pane,.press-on .leaflet-farm-pane-pane,.press-on .leaflet-air-pane-pane{display:none!important;}'
   +'body.press .wrn-lg,body.press .air-lg,body.press .farm-search,body.press .contour-traffic-badge{display:none!important;}body.press .map-action-controls>*:not(.air-toggle){display:none!important;}'
   +'.pr-lb{position:absolute;transform:translate(-50%,-50%);font-size:10px;font-weight:600;color:#c9c9c9;background:#1e1e1ecc;border-radius:5px;padding:0 4px;white-space:nowrap;line-height:1.4;}'
   +'.pr-c{position:absolute;transform:translate(-50%,-50%);text-align:center;font-weight:700;line-height:1.1;font-size:17px;text-shadow:0 0 4px #000,0 0 4px #000;white-space:nowrap;}.pr-c small{display:block;font-size:10px;font-weight:600;color:#e4e4e4;}'
   +'.pr-box{position:absolute;right:10px;bottom:22px;z-index:1001;width:224px;box-sizing:border-box;background:#262626;border:1px solid #ffffff1a;border-radius:14px;padding:11px 13px 10px;color:#d4d4d4;font-size:11px;line-height:1.55;box-shadow:0 2px 10px #0006;display:none;}'
   +'.pr-box b{font-size:13.5px;color:#fff;}.pr-box .r{display:flex;align-items:center;gap:7px;}.pr-box .r i{width:14px;height:10px;border-radius:3px;box-sizing:border-box;}.pr-box .r i.l{height:0;border-radius:0;border-top:1.5px solid #9a9a9a;}'
   +'.pr-box .nv{display:flex;align-items:center;gap:6px;margin-top:8px;padding-top:8px;border-top:1px solid #ffffff1a;}.pr-box .nv button{flex:none;display:flex;align-items:center;justify-content:center;width:32px;height:36px;border:0;border-radius:10px;background:#3a3a3a;color:#f1f1f1;font:inherit;font-size:16px;cursor:pointer;padding:0;}.pr-box .nv button:disabled{opacity:.35;cursor:default;}.pr-box .nv span{flex:1;white-space:nowrap;text-align:center;font-size:13px;font-weight:700;color:#fff;line-height:1.25;}.pr-box .nv small{display:block;font-size:10px;font-weight:400;color:#b5b5b5;}'
   +'.pr-box .nv svg{width:14px;height:14px;fill:currentColor;}.pr-box .s{margin-top:7px;white-space:nowrap;font-size:10px;color:#8a8a8a;line-height:1.4;}';
  document.head.appendChild(css);
  var avail=false,on=false,D=null,loading=false,i=-1,kk=0,lay=null,back=null,btn=null,box=[],timer=null;
  function el(t,c){var e=document.createElement(t);if(c)e.className=c;return e;}
  function mode(){return document.body.classList.contains('mode-high')?K.high:K.low;}
  function tab(){var p=document.getElementById('panel-1');return p&&p.classList.contains('active')?1:0;}
  function pts(a){var o=[];for(var j=0;j<a.length;j+=2)o.push([a[j]/10,a[j+1]/10]);return o;}
  function clear(){if(lay&&maps[kk])maps[kk].removeLayer(lay);lay=null;}
  function draw(){
    clear();var m=maps[kk];if(!on||!D||!m)return;
    var M=mode(),x=D.days[i],d=x[M.k],P='press-pane',g=L.layerGroup();
    if(!m.getPane(P)){var p=m.createPane(P);p.style.zIndex=390;p.style.pointerEvents='none';}
    var R=L.canvas({pane:P,padding:.3});
    if(d.a.length)L.polygon(d.a.map(function(r){return r.map(pts);}),{pane:P,renderer:R,interactive:false,stroke:false,fillColor:M.c,fillOpacity:.22}).addTo(g);
    Object.keys(d.l).forEach(function(v){
      var hi=+v===M.hi,ls=d.l[v].map(pts);
      L.polyline(ls,{pane:P,renderer:R,interactive:false,smoothFactor:.5,color:hi?M.c:'#a8a8a8',weight:hi?3:1,opacity:hi?1:.55}).addTo(g);
      if(!hi&&+v%M.step)return;
      // 값은 우리나라 동쪽 바다 근처에서 한 번만 적음
      var best=null,bd=1e9;ls.forEach(function(l){l.forEach(function(q){var e=Math.abs(q[1]-(hi?118:143))+(q[0]<20||q[0]>54?40:0);if(e<bd){bd=e;best=q;}});});
      if(best&&bd<30)L.marker(best,{pane:P,interactive:false,keyboard:false,icon:L.divIcon({className:'',iconSize:[0,0],html:'<div class="pr-lb"'+(hi?' style="color:'+M.c+';font-size:11px"':'')+'>'+v+'</div>'})}).addTo(g);
    });
    (d.c||[]).forEach(function(c){L.marker([c[1],c[2]],{pane:P,interactive:false,keyboard:false,icon:L.divIcon({className:'',iconSize:[0,0],html:'<div class="pr-c" style="color:'+(c[0]==='H'?'#7fb0ff':'#ff8080')+'">'+(c[0]==='H'?'고':'저')+'<small>'+c[3]+'</small></div>'})}).addTo(g);});
    g.addTo(m);lay=g;panel();
  }
  function panel(){
    var M=mode(),x=D.days[i],a=x.d.split('-'),w='일월화수목금토'.charAt(new Date(+a[0],a[1]-1,+a[2]).getDay()),b=box[kk];
    var st=x.d===D.today?'오늘':x.f?'예보':'지난 날';
    b.innerHTML='<b>'+M.t+'</b> '+M.sub+'<div class="r"><i style="background:'+M.c+'55;border:1.5px solid '+M.c+'"></i>'+M.fill+'</div><div class="r"><i class="l"></i>'+M.line+'</div>'
      +'<div class="nv"><button type="button" data-d="-1" aria-label="이전 날"'+(i?'':' disabled')+'>‹</button><button type="button" data-p aria-label="'+(timer?'멈춤':'재생')+'"><svg viewBox="0 0 24 24">'+(timer?'<path d="M6 4h4v16H6zM14 4h4v16h-4z"/>':'<path d="M7 4l13 8-13 8z"/>')+'</svg></button><span>'+(+a[1])+'/'+(+a[2])+' ('+w+')<small>'+st+' 오전 9시</small></span><button type="button" data-d="1" aria-label="다음 날"'+(i<D.days.length-1?'':' disabled')+'>›</button></div>'
      +'<div class="s">ECMWF · '+D.run.slice(5,10).replace('-','/')+' '+(+D.run.slice(11))+'시 예측 · CC BY 4.0</div>';
    b.style.display='block';
  }
  function stop(){if(timer){clearInterval(timer);timer=null;}}
  function play(){
    if(timer){stop();panel();return;}
    if(i>=D.days.length-1)i=0;
    timer=setInterval(function(){if(i>=D.days.length-1){stop();panel();return;}i++;draw();},900);draw();
  }
  function enter(){
    kk=tab();var m=maps[kk];if(!m)return;
    back={k:kk,c:m.getCenter(),z:m.getZoom(),b:typeof basemapMode!=='undefined'?basemapMode[kk]:null};
    if(back.b&&back.b!=='night')setBasemap(kk,'night');   // 백색·영상지도는 이렇게 넓게 볼 수 없음
    m.closePopup();m.getContainer().classList.add('press-on');
    m.setView(m.getSize().x<700?[37,119]:[40,118],m.getSize().x<700?3:4,{animate:false});draw();
  }
  function leave(){
    stop();clear();var b=back;back=null;if(!b)return;var m=maps[b.k];box[b.k].style.display='none';
    m.getContainer().classList.remove('press-on');m.setView(b.c,b.z,{animate:false});
    if(b.b&&b.b!=='night'&&basemapMode[b.k]==='night')setBasemap(b.k,b.b);
  }
  function mark(t){if(!btn)return;btn.classList.toggle('active',on);btn.setAttribute('aria-pressed',String(on));btn.querySelector('.tab-sub').textContent=t||(on?'끄기':'동아시아 고기압');}
  function set(v){
    if(v&&!D){
      if(loading)return;loading=true;mark('불러오는 중…');
      var s=el('script');s.src='press.js?v='+Math.floor(Date.now()/600000);
      s.onload=function(){loading=false;D=window.PRESS||null;if(D&&avail){set(true);}else mark();};
      s.onerror=function(){loading=false;s.remove();mark('자료를 못 불러왔어요');setTimeout(function(){mark();},2500);};
      document.head.appendChild(s);return;
    }
    if(v===on)return;if(v&&window.sstOff)window.sstOff();on=v;document.body.classList.toggle('press',on);mark();
    if(on){
      var P2=document.querySelector('.damage-panel.active');if(P2&&typeof switchTab==='function')switchTab(0);
      i=0;D.days.forEach(function(x,j){if(x.d<=D.today)i=j;});
      if(innerWidth<=700&&!document.body.classList.contains('side-closed')){var sb=document.getElementById('side-btn');if(sb)sb.click();}
      setTimeout(function(){if(on)enter();},60);
    }else leave();
  }
  window.pressOff=function(){if(on)set(false);};
  window.showPress=function(v){avail=v;if(!v)set(false);else if(on)draw();};
  function start(){
    var a=document.querySelector('a.dl-btn');if(!a)return;
    btn=el('button','dl-btn press-btn side-only');btn.type='button';btn.innerHTML='<span><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M3 8c4-4 7 3 11 0s4-3 7-1M3 13c4-4 7 3 11 0s4-3 7-1M3 18c4-4 7 3 11 0s4-3 7-1"/></svg>기압선</span><span class="tab-sub">동아시아 고기압</span>';
    btn.setAttribute('aria-pressed','false');btn.addEventListener('click',function(){set(!on);});a.after(btn);
    [0,1].forEach(function(k){var p=document.getElementById('panel-'+k),b=el('div','pr-box');p.appendChild(b);box[k]=b;
      b.addEventListener('click',function(e){var t=e.target.closest('button');if(!t||t.disabled)return;if(t.hasAttribute('data-p'))play();else{stop();i+=+t.dataset.d;draw();}});
      if(window.L){L.DomEvent.disableClickPropagation(b);L.DomEvent.disableScrollPropagation(b);}});
    if(typeof window.switchTab==='function'){var t=window.switchTab;window.switchTab=function(n){if(on&&n!==kk)leave();var r=t.apply(this,arguments);if(on&&!back){if(n===2)set(false);else setTimeout(function(){if(on)enter();},120);}return r;};}
  }
  if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',start);else start();
})();
