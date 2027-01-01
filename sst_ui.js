/* '기상'을 켜면 좌측 메뉴에 '해황' 버튼이 나옴(air_temp_ui.js 가 showSst 호출). 위성 수온을 지도에 색으로 칠하고, 수과원 「주간 해황정보」 8곳의 관측·예측을 표시. 끄면 보던 위치로 돌아감
   자료는 sst.js (sst.py, NOAA CoralTemp), sea_week.js (수과원 주간 해황정보 표) */
(function(){
  var RT=[[0,'#6a1fb0'],[4,'#a63cff'],[5.5,'#2f6bff'],[8,'#2fb6e6'],[12,'#22b8a0'],[16,'#3aa657'],[20,'#a3b93a'],[24,'#e6b800'],[27,'#e07020'],[29,'#e63946'],[32,'#a3122a']];
  var RA=[[-4,'#2f6bff'],[-2,'#3f79c4'],[-.5,'#3b4754'],[.5,'#4b433d'],[2,'#d07a2c'],[4,'#e63946']];
  var css=document.createElement('style');
  css.textContent='.sst-btn{display:none!important;width:100%;font:inherit;font-size:13.5px;background:none;cursor:pointer;text-align:left;}body.wx-on header .sst-btn{display:flex!important;}.sst-btn.active{background:#f1f1f1!important;color:#1b1b1b!important;border-color:#f1f1f1;}.sst-btn.active .tab-sub{color:#555;}'
   +'.sst-on .leaflet-marker-pane,.sst-on .leaflet-shadow-pane,.sst-on .leaflet-overlay-pane,.sst-on .leaflet-wrn-pane,.sst-on .leaflet-farm-pane-pane,.sst-on .leaflet-air-pane-pane{display:none!important;}'
   +'body.sst .wrn-lg,body.sst .air-lg,body.sst .farm-search,body.sst .contour-traffic-badge{display:none!important;}body.sst .map-action-controls>*:not(.air-toggle){display:none!important;}'
   +'.ss-pt{position:absolute;transform:translate(-50%,-50%);display:flex;flex-direction:column;align-items:center;padding:3px 8px;border-radius:10px;background:#1e1e1ee6;border:1px solid #ffffff2e;color:#fff;font-size:13px;font-weight:700;line-height:1.25;white-space:nowrap;cursor:pointer;}.ss-pt small{font-size:10px;font-weight:400;color:#cfcfcf;}'
   +'.ss-lb{position:absolute;transform:translate(-50%,-50%);font-size:10px;font-weight:600;color:#fff;text-shadow:0 0 3px #000,0 0 3px #000;}'
   +'.ss-seg{display:flex;gap:3px;padding:3px;margin-bottom:9px;border-radius:10px;background:#1b1b1b;}.ss-seg button{flex:1;height:32px;border:0;border-radius:8px;background:none;color:#b5b5b5;font:inherit;font-size:12.5px;cursor:pointer;}.ss-seg button.on{background:#f1f1f1;color:#1b1b1b;font-weight:700;}'
   +'.ss-bar{height:8px;border-radius:4px;}.ss-tk{position:relative;height:15px;font-size:10px;color:#b5b5b5;}.ss-tk span{position:absolute;transform:translateX(-50%);}.ss-tk span:first-child{transform:none;}.ss-tk span:last-child{transform:translateX(-100%);}'
   +'.pr-box.ss .s{white-space:normal;}.ss-pop b{font-size:14px;}.ss-pop table{margin-top:6px;border-collapse:collapse;font-size:12.5px;}.ss-pop td{padding:2px 0;}.ss-pop td:last-child{padding-left:18px;text-align:right;font-weight:700;}.ss-pop small{display:block;margin-top:6px;font-size:10.5px;color:#9e9e9e;}';
  document.head.appendChild(css);
  var avail=false,on=false,D=null,loading=false,i=0,kk=0,an=false,lay=null,back=null,btn=null,box=[],timer=null,G={},M=null,url={};
  function el(t,c){var e=document.createElement(t);if(c)e.className=c;return e;}
  function bytes(s){var b=atob(s),o=new Uint8Array(b.length);for(var j=0;j<b.length;j++)o[j]=b.charCodeAt(j);return o;}
  function hex(h){return [1,3,5].map(function(k){return parseInt(h.substr(k,2),16);});}
  function lut(R){var a=R[0][0],b=R[R.length-1][0],o=[];for(var j=0;j<256;j++){var t=a+(b-a)*j/255,k=0;while(k<R.length-2&&t>R[k+1][0])k++;var f=(t-R[k][0])/(R[k+1][0]-R[k][0]),p=hex(R[k][1]),q=hex(R[k+1][1]);o.push([0,1,2].map(function(c){return p[c]+(q[c]-p[c])*f;}));}return {a:a,s:255/(b-a),o:o};}
  var LT=lut(RT),LA=lut(RA);
  function grid(k){if(!G[k])G[k]=bytes(k[0]==='c'?D.c[+k[1]]:D.days[+k].v);return G[k];}
  function samp(g,x,y){x=Math.max(0,Math.min(D.nx-1.001,x));y=Math.max(0,Math.min(D.ny-1.001,y));var a=x|0,b=y|0,f=x-a,h=y-b,n=b*D.nx+a;return ((g[n]*(1-f)+g[n+1]*f)*(1-h)+(g[n+D.nx]*(1-f)+g[n+D.nx+1]*f)*h)*.15-3;}
  function sea(x,y){var w=D.nx*2,a=Math.floor(x),b=Math.floor(y);if(a<0||b<0||a>=w||b>=D.ny*2)return 0;var n=b*w+a;return M[n>>3]>>(7-(n&7))&1;}
  function val(la,lo,d){var x=(lo-D.box[1])*10-.5,y=(D.box[2]-la)*10-.5,t=samp(grid(String(d)),x,y),f=d/(D.days.length-1);return {t:t,a:t-(samp(grid('c0'),x,y)*(1-f)+samp(grid('c1'),x,y)*f)};}
  function merc(l){return Math.log(Math.tan(Math.PI/4+l*Math.PI/360));}
  function img(d){
    var key=d+(an?'a':'t');if(url[key])return url[key];
    var W=D.nx*4,y0=merc(D.box[2]),y1=merc(D.box[0]),H=Math.round(W*(y0-y1)/((D.box[3]-D.box[1])*Math.PI/180)),c=el('canvas');c.width=W;c.height=H;
    var x=c.getContext('2d'),I=x.createImageData(W,H),p=I.data,g=grid(String(d)),c0=grid('c0'),c1=grid('c1'),f=d/(D.days.length-1),T=an?LA:LT,n=0;
    for(var r=0;r<H;r++){var la=360/Math.PI*Math.atan(Math.exp(y0+(y1-y0)*(r+.5)/H))-90,gy=(D.box[2]-la)*10-.5,my=gy*2+1;
      for(var q=0;q<W;q++,n+=4){var gx=(q+.5)/4-.5,mx=gx*2+1,ax=Math.floor(mx-.5),ay=Math.floor(my-.5),u=mx-.5-ax,v=my-.5-ay;
        var al=(sea(ax,ay)*(1-u)+sea(ax+1,ay)*u)*(1-v)+(sea(ax,ay+1)*(1-u)+sea(ax+1,ay+1)*u)*v;if(al<.25)continue;
        var t=samp(g,gx,gy);if(an)t-=samp(c0,gx,gy)*(1-f)+samp(c1,gx,gy)*f;
        var o=T.o[Math.max(0,Math.min(255,Math.round((t-T.a)*T.s)))];p[n]=o[0];p[n+1]=o[1];p[n+2]=o[2];p[n+3]=Math.min(1,(al-.25)*4)*215;}}
    x.putImageData(I,0,0);return url[key]=c.toDataURL();
  }
  function sg(v){return (v>0?'+':'')+(Math.abs(v)<.05?'0.0':v.toFixed(1));}
  function clear(){if(lay&&maps[kk])maps[kk].removeLayer(lay);lay=null;}
  function draw(){
    clear();var m=maps[kk];if(!on||!D||!m)return;
    ['sst-a:160','sst-b:391'].forEach(function(s){s=s.split(':');if(!m.getPane(s[0])){var p=m.createPane(s[0]);p.style.zIndex=s[1];if(s[0]==='sst-a')p.style.pointerEvents='none';}});
    var g=L.layerGroup(),b=D.box,W=window.SEA_WEEK;
    L.imageOverlay(img(i),[[b[0],b[1]],[b[2],b[3]]],{pane:'sst-a',interactive:false}).addTo(g);
    if(!an){
      var R=L.svg({pane:'sst-a',padding:.3}),l=D.days[i].l;
      Object.keys(l).forEach(function(t){var best=null,bd=9;l[t].forEach(function(a){var p=[];for(var j=0;j<a.length;j+=2)p.push([a[j]/100,a[j+1]/100]);
        L.polyline(p,{pane:'sst-a',renderer:R,interactive:false,color:'#fff',weight:1,opacity:.6}).addTo(g);p.forEach(function(q){var e=Math.abs(q[1]-133);if(e<bd){bd=e;best=q;}});});
        if(best)L.marker(best,{pane:'sst-a',interactive:false,keyboard:false,icon:L.divIcon({className:'',iconSize:[0,0],html:'<div class="ss-lb">'+t+'°</div>'})}).addTo(g);});
    }
    if(W&&fresh())W.p.forEach(function(p){
      L.marker([p[1],p[2]],{pane:'sst-b',title:p[0],icon:L.divIcon({className:'',iconSize:[0,0],html:'<div class="ss-pt"><small>'+p[0]+'</small>'+(an?sg(p[5]):p[3].toFixed(1)+'°')+'</div>'})})
       .bindPopup('<div class="ss-pop"><b>'+p[0]+'</b><table><tr><td>위성 관측 ('+W.obs+')</td><td>'+p[3].toFixed(1)+'°</td></tr><tr><td>예측 ('+W.fc+')</td><td>'+p[4].toFixed(1)+'°</td></tr><tr><td>예측 평년차</td><td>'+sg(p[5])+'°</td></tr><tr><td>예측 전년차</td><td>'+sg(p[6])+'°</td></tr></table><small>국립수산과학원 주간 해황정보 '+W.no+'</small></div>',{offset:[0,-10]}).addTo(g);});
    g.addTo(m);lay=g;panel();
  }
  function tap(e){
    if(!on||!D)return;var a=e.latlng.lat,o=e.latlng.lng,b=D.box;if(a<=b[0]||a>=b[2]||o<=b[1]||o>=b[3]||!sea((o-b[1])*20,(b[2]-a)*20))return;
    var v=val(a,o,i),d=D.days[i].d.split('-');
    L.popup().setLatLng(e.latlng).setContent('<div class="ss-pop"><b>'+v.t.toFixed(1)+'°</b> 위성 수온<table><tr><td>평년차</td><td>'+sg(v.a)+'°</td></tr></table><small>'+(+d[1])+'/'+(+d[2])+' · NOAA</small></div>').openOn(maps[kk]);
  }
  function panel(){
    var x=D.days[i],a=x.d.split('-'),w='일월화수목금토'.charAt(new Date(+a[0],a[1]-1,+a[2]).getDay()),b=box[kk],R=an?RA:RT,lo=R[0][0],hi=R[R.length-1][0],tk=an?[-4,-2,0,2,4]:[0,8,16,24,32];
    b.innerHTML='<div class="ss-seg"><button type="button" data-a="0" class="'+(an?'':'on')+'">수온</button><button type="button" data-a="1" class="'+(an?'on':'')+'">평년차</button></div>'
      +'<div class="ss-bar" style="background:linear-gradient(90deg,'+R.map(function(r){return r[1]+' '+((r[0]-lo)/(hi-lo)*100).toFixed(1)+'%';}).join(',')+')"></div><div class="ss-tk">'+tk.map(function(t){return '<span style="left:'+((t-lo)/(hi-lo)*100)+'%">'+(an&&t>0?'+':'')+t+'°</span>';}).join('')+'</div>'
      +'<div class="nv"><button type="button" data-d="-1" aria-label="이전 날"'+(i?'':' disabled')+'>‹</button><button type="button" data-p aria-label="'+(timer?'멈춤':'재생')+'"><svg viewBox="0 0 24 24">'+(timer?'<path d="M6 4h4v16H6zM14 4h4v16h-4z"/>':'<path d="M7 4l13 8-13 8z"/>')+'</svg></button><span>'+(+a[1])+'/'+(+a[2])+' ('+w+')<small>'+(i===D.days.length-1?'최신 위성 수온':'위성 수온')+'</small></span><button type="button" data-d="1" aria-label="다음 날"'+(i<D.days.length-1?'':' disabled')+'>›</button></div>'
      +'<div class="s">바탕색 : NOAA CoralTemp'+(window.SEA_WEEK&&fresh()?'<br>해역 카드 : 수과원 '+(an?SEA_WEEK.fc+' 예측 평년차':SEA_WEEK.obs+' 위성 관측'):'')+'</div>';
    b.style.display='block';
  }
  function fresh(){return new Date(Date.now()+324e5).toISOString().slice(0,10)<=window.SEA_WEEK.end;}   // 예측 기간이 지난 주간 값은 표시하지 않음
  function stop(){if(timer){clearInterval(timer);timer=null;}}
  function play(){if(timer){stop();panel();return;}if(i>=D.days.length-1)i=0;timer=setInterval(function(){if(i>=D.days.length-1){stop();panel();return;}i++;draw();},900);draw();}
  function tab(){var p=document.getElementById('panel-1');return p&&p.classList.contains('active')?1:0;}
  function enter(){
    kk=tab();var m=maps[kk];if(!m)return;
    back={k:kk,c:m.getCenter(),z:m.getZoom(),b:typeof basemapMode!=='undefined'?basemapMode[kk]:null};
    if(back.b&&back.b!=='night')setBasemap(kk,'night');
    m.closePopup();m.getContainer().classList.add('sst-on');m.on('click',tap);
    var s=m.getSize().x<700;m.setView(s?[34.6,129.4]:[35.6,127.2],s?5:6,{animate:false});draw();
  }
  function leave(){
    stop();clear();var b=back;back=null;if(!b)return;var m=maps[b.k];box[b.k].style.display='none';m.off('click',tap);m.closePopup();
    m.getContainer().classList.remove('sst-on');m.setView(b.c,b.z,{animate:false});
    if(b.b&&b.b!=='night'&&basemapMode[b.k]==='night')setBasemap(b.k,b.b);
  }
  function mark(t){btn.classList.toggle('active',on);btn.setAttribute('aria-pressed',String(on));btn.querySelector('.tab-sub').textContent=t||(on?'끄기':'위성 수온·주간 예측');}
  function load(f,ok,no){var s=el('script');s.src=f+'?v='+Math.floor(Date.now()/600000);s.onload=ok;s.onerror=function(){s.remove();no();};document.head.appendChild(s);}
  function set(v){
    if(v&&!D){
      if(loading)return;loading=true;mark('불러오는 중…');
      var go=function(){load('sst.js',function(){loading=false;D=window.SST||null;if(D){M=bytes(D.m);i=D.days.length-1;if(avail)set(true);else mark();}else mark();},function(){loading=false;mark('자료를 못 불러왔어요');setTimeout(function(){mark();},2500);});};
      load('sea_week.js',go,go);return;
    }
    if(v===on)return;if(v&&window.pressOff)window.pressOff();
    on=v;document.body.classList.toggle('sst',on);mark();
    if(on){
      var P2=document.querySelector('.damage-panel.active');if(P2&&typeof switchTab==='function')switchTab(0);
      if(innerWidth<=700&&!document.body.classList.contains('side-closed')){var sb=document.getElementById('side-btn');if(sb)sb.click();}
      setTimeout(function(){if(on)enter();},60);
    }else leave();
  }
  window.sstOff=function(){if(on)set(false);};
  window.showSst=function(v){avail=v;if(!v)set(false);};
  function start(){
    var a=document.querySelector('.press-btn')||document.querySelector('a.dl-btn');if(!a)return;
    btn=el('button','dl-btn sst-btn side-only');btn.type='button';btn.innerHTML='<span><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M10 14.5V5a2 2 0 0 1 4 0v9.5a4 4 0 1 1-4 0zM12 9v8"/></svg>해황</span><span class="tab-sub">위성 수온·주간 예측</span>';
    btn.setAttribute('aria-pressed','false');btn.addEventListener('click',function(){set(!on);});a.after(btn);
    [0,1].forEach(function(k){var p=document.getElementById('panel-'+k),b=el('div','pr-box ss');p.appendChild(b);box[k]=b;
      b.addEventListener('click',function(e){var t=e.target.closest('button');if(!t||t.disabled)return;if(t.dataset.a){an=t.dataset.a==='1';maps[kk].closePopup();draw();}else if(t.hasAttribute('data-p'))play();else{stop();i+=+t.dataset.d;maps[kk].closePopup();draw();}});
      if(window.L){L.DomEvent.disableClickPropagation(b);L.DomEvent.disableScrollPropagation(b);}});
    if(typeof window.switchTab==='function'){var t=window.switchTab;window.switchTab=function(n){if(on&&n!==kk)leave();var r=t.apply(this,arguments);if(on&&!back){if(n===2)set(false);else setTimeout(function(){if(on)enter();},120);}return r;};}
  }
  if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',start);else start();
})();
