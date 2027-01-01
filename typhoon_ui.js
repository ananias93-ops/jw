/* '기상' 버튼을 켜면(air_temp_ui.js 가 showTyphoon 호출) 태풍의 현재 위치와 강풍·폭풍반경을 표시하고,
   태풍을 누르면 지나온 길·예상 경로와 설명을 보여줌. 다시 누르거나 × 를 누르면 닫힘
   자료는 typhoon.js (typhoon.py, 기상청_태풍정보 조회서비스). 태풍이 없으면 아무것도 나타나지 않음 */
(function(){
  var RED='#ff6b6b',ORG='#ffa94d',on=false,sel=-1,D=null,loaded=false,back=null,lay=[null,null],lgs=[],chips=[];
  var css=document.createElement('style');
  css.textContent='.ty-hit{display:flex;align-items:center;gap:5px;width:max-content;height:40px;padding:0 6px 0 7px;margin:-20px 0 0 -20px;border:0;background:none;color:#f1f1f1;font:inherit;font-size:12px;font-weight:700;cursor:pointer;}.ty-hit span{background:#262626e6;border:1px solid #ffffff2e;border-radius:8px;padding:2px 7px;white-space:nowrap;}.ty-hit:focus-visible{outline:2px solid #9e9e9e;border-radius:10px;}'
   +'.ty-chip{position:absolute;right:12px;top:60px;z-index:1000;display:none;align-items:center;gap:6px;height:34px;padding:0 12px 0 8px;background:#262626;border:1px solid #ffffff2e;border-radius:12px;color:#f1f1f1;font:inherit;font-size:12px;font-weight:700;cursor:pointer;box-shadow:0 2px 10px #0007;}.ty-chip svg{width:18px;height:18px;}@media (max-width:700px){.ty-chip{left:10px;right:auto;top:auto;bottom:62px;}}'
   +'.ty-card .x{float:right;margin:-3px -5px 0 8px;width:30px;height:30px;border:0;border-radius:9px;background:#3a3a3a;color:#f1f1f1;font-size:16px;cursor:pointer;}'
   +'.ty-lb{position:absolute;transform:translate(10px,-50%);background:#262626e6;border:1px solid #ffffff2e;border-radius:8px;color:#f1f1f1;font-size:11px;font-weight:700;padding:2px 7px;white-space:nowrap;}'
   +'.ty-now svg{flex:none;display:block;width:26px;height:26px;animation:ty 4s linear infinite;}@keyframes ty{to{transform:rotate(-360deg);}}@media (prefers-reduced-motion:reduce){.ty-now svg{animation:none;}}'
   +'.ty-card{position:absolute;right:12px;top:60px;z-index:1001;background:#262626;border:1px solid #ffffff2e;border-radius:12px;color:#d4d4d4;padding:10px 13px;font-size:12px;line-height:1.6;display:none;box-shadow:0 2px 10px #0007;max-width:min(300px,calc(100% - 150px));box-sizing:border-box;}'
   +'.ty-card b{color:#f1f1f1;font-size:14px;}.ty-card hr{border:0;border-top:1px solid #ffffff1a;margin:7px 0;}.ty-card .k{display:flex;flex-wrap:wrap;gap:2px 11px;font-size:11px;color:#b5b5b5;}.ty-card .k i{display:inline-block;width:14px;border-top:2.5px solid;vertical-align:3px;margin-right:5px;}.ty-card .k i.c{width:9px;height:9px;border:1.5px solid;border-radius:50%;vertical-align:-1px;}'
   +'@media (max-width:700px){.ty-card{left:10px;right:auto;top:54px;}}';
  document.head.appendChild(css);
  function el(t,c){var e=document.createElement(t);if(c)e.className=c;return e;}
  function esc(s){return String(s).replace(/[&<>"]/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c];});}
  function tm(t){return t?(+t.slice(4,6))+'/'+(+t.slice(6,8))+' '+t.slice(8,10)+'시':'';}
  var DIR={N:'북',NNE:'북북동',NE:'북동',ENE:'동북동',E:'동',ESE:'동남동',SE:'남동',SSE:'남남동',S:'남',SSW:'남남서',SW:'남서',WSW:'서남서',W:'서',WNW:'서북서',NW:'북서',NNW:'북북서'};
  var SW='<svg viewBox="0 0 24 24"><path d="M12 7.5a4.5 4.5 0 1 1 0 9 4.5 4.5 0 0 1 0-9z" fill="'+RED+'"/><path d="M7.6 11.2C7.6 6.6 11.4 3 17.5 2.2M16.4 12.8c0 4.6-3.8 8.2-9.9 9" fill="none" stroke="'+RED+'" stroke-width="3" stroke-linecap="round"/><circle cx="12" cy="12" r="1.8" fill="#262626"/></svg>';
  function pin(k,t,i){
    var b=el('button','ty-hit');b.type='button';b.innerHTML=SW+'<span>'+esc(t.name)+'</span>';b.setAttribute('aria-expanded',String(sel===i));
    b.setAttribute('aria-label',t.name+' 현재 위치, 누르면 지나온 길과 예상 경로 보기');
    L.DomEvent.disableClickPropagation(b);b.addEventListener('click',function(){pick(k,sel===i?-1:i);});
    var w=el('div','ty-now');w.appendChild(b);
    return L.marker([t.now.lat,t.now.lon],{pane:'ty-pane',interactive:false,keyboard:false,zIndexOffset:1000,icon:L.divIcon({className:'',iconSize:[0,0],html:w})});
  }
  function draw(k,fit){
    var m=maps[k];if(!m)return;
    if(lay[k]){m.removeLayer(lay[k]);lay[k]=null;}
    var S=on&&D&&sel>=0?D.ty[sel]:null,air=m.getPane('air-pane');
    if(air)air.style.display=S?'none':'';   // 경로를 보는 동안 기온 카드는 가림
    if(lgs[k]){lgs[k].style.display=S?'block':'none';if(S)card(lgs[k],S,k);}
    if(!on||!D){chip(k);return;}
    if(!m.getPane('ty-pane'))m.createPane('ty-pane').style.zIndex=695;
    if(!m.getPane('ty-area')){var a=m.createPane('ty-area');a.style.zIndex=395;a.style.pointerEvents='none';}
    var g=L.featureGroup(),P='ty-pane';
    if(S)(function(t){
      var n=t.now,cur=[n.lat,n.lon],past=t.track.map(function(x){return [x[1],x[2]];}),fc=t.fc.filter(function(f){return f.t>n.t;});
      if(!past.length||past[past.length-1].join()!==cur.join())past.push(cur);
      fc.forEach(function(f){if(f.r70)L.circle([f.lat,f.lon],{pane:'ty-area',interactive:false,radius:f.r70*1000,color:'#f1f1f1',weight:1,opacity:.55,dashArray:'3 5',fillColor:'#f1f1f1',fillOpacity:.05}).addTo(g);});
      L.polyline(past,{pane:P,interactive:false,color:RED,weight:3}).addTo(g);
      L.polyline([cur].concat(fc.map(function(f){return [f.lat,f.lon];})),{pane:P,interactive:false,color:RED,weight:3,dashArray:'2 7'}).addTo(g);
      past.slice(0,-1).forEach(function(p){L.circleMarker(p,{pane:P,interactive:false,radius:2.5,color:RED,fillColor:RED,fillOpacity:1,weight:0}).addTo(g);});
      fc.forEach(function(f){
        L.circleMarker([f.lat,f.lon],{pane:P,interactive:false,radius:4.5,color:RED,fillColor:'#262626',fillOpacity:1,weight:2}).addTo(g);
        L.marker([f.lat,f.lon],{pane:P,interactive:false,keyboard:false,icon:L.divIcon({className:'',iconSize:[0,0],html:'<div class="ty-lb">'+tm(f.t)+'</div>'})}).addTo(g);
      });
    })(S);
    D.ty.forEach(function(t,i){
      var n=t.now,c=[n.lat,n.lon];   // 현재 강풍·폭풍반경은 누르지 않아도 표시
      if(n.r15)L.circle(c,{pane:'ty-area',interactive:false,radius:n.r15*1000,color:ORG,weight:1.5,fillColor:ORG,fillOpacity:.12}).addTo(g);
      if(n.r25)L.circle(c,{pane:'ty-area',interactive:false,radius:n.r25*1000,color:RED,weight:1.5,fillColor:RED,fillOpacity:.16}).addTo(g);
      pin(k,t,i).addTo(g);
    });
    g.addTo(m);lay[k]=g;
    g.eachLayer(function(l){var e=l.getElement&&l.getElement();if(e&&e.querySelector&&e.querySelector('.ty-hit')){e.style.pointerEvents='none';e.querySelector('.ty-hit').style.pointerEvents='auto';}});
    if(fit&&S){var b=L.latLngBounds([[33,125],[38.5,130]]);[S.now].concat(S.fc).forEach(function(p){if(p.lat<48&&p.lon<150&&p.lat>10)b.extend([p.lat,p.lon]);});m.fitBounds(b,{paddingTopLeft:[30,60],paddingBottomRight:[100,30],animate:false});if(m.getSize().x<700)m.panBy([30,0],{animate:false});}
    chip(k);
  }
  // 태풍이 지금 보이는 지도 밖에 있으면 좌측 상단에 이름을 띄워 바로 갈 수 있게 함
  function chip(k){
    var c=chips[k],m=maps[k];if(!c||!m)return;
    var i=-1;if(on&&D&&sel<0&&m.getSize().x)D.ty.forEach(function(t,j){if(i<0&&!m.getBounds().contains([t.now.lat,t.now.lon]))i=j;});
    c.style.display=i<0?'none':'flex';if(i>=0){c.innerHTML=SW+esc(D.ty[i].name);c.onclick=function(){pick(k,i);};}
  }
  // 경로를 닫으면 누르기 전에 보던 지도 위치로 돌아감
  function pick(k,i){
    var m=maps[k];if(i>=0&&sel<0)back={k:k,c:m.getCenter(),z:m.getZoom()};
    sel=i;draw(k,i>=0);draw(1-k,false);
    if(i<0&&back){if(back.k===k)m.setView(back.c,back.z,{animate:false});back=null;}
  }
  function card(c,t,k){
    var n=t.now,r=[];
    if(n.loc)r.push(esc(n.loc));
    r.push('중심기압 '+(n.ps||'-')+'hPa · 최대풍속 '+(n.ws||'-')+'m/s');
    if(n.r15)r.push('강풍반경 '+n.r15+'km'+(n.e15?' ('+(DIR[n.d15]||esc(n.d15))+'쪽 '+n.e15+'km)':''));
    if(n.sp)r.push((DIR[n.dir]||esc(n.dir))+'쪽으로 시속 '+n.sp+'km');
    c.innerHTML='<button type="button" class="x" aria-label="태풍 경로 닫기">×</button><b>'+(t.seq?'제'+esc(t.seq)+'호 ':'')+esc(t.name)+'</b><br>'+r.join('<br>')+'<br><span style="color:#8a8a8a">'+tm(t.tm)+' 기상청 발표</span>'
      +'<hr><div class="k"><span><i style="color:'+RED+'"></i>지나온 길</span><span><i style="color:'+RED+';border-top-style:dotted"></i>예상 경로</span><span><i class="c" style="color:'+ORG+'"></i>강풍반경</span><span><i class="c" style="color:'+RED+'"></i>폭풍반경</span><span><i class="c" style="color:#f1f1f1;border-style:dashed"></i>70% 확률</span></div>';
    c.querySelector('.x').onclick=function(){pick(k,-1);};
  }
  function show(v){on=v;if(!v){if(sel>=0)pick(back?back.k:0,-1);sel=-1;}if(v&&!loaded){loaded=true;load();return;}draw(0);draw(1);}
  function start(){
    D=window.TYPHOON;if(!D||!D.ty||!D.ty.length){D=null;return;}
    // 갱신이 끊겨 하루 넘게 묵은 자료는 보여주지 않음
    if(!window.TYPHOON_SRC&&Date.now()-Date.parse(D.up.replace(' ','T')+':00+09:00')>864e5){D=null;return;}
    [0,1].forEach(function(k){
      var p=document.getElementById('panel-'+k),m=maps[k];if(!p)return;
      var c=el('div','ty-card'),h=el('button','ty-chip');h.type='button';p.appendChild(c);p.appendChild(h);lgs[k]=c;chips[k]=h;
      if(m)m.on('moveend resize',function(){chip(k);});
    });
    if(typeof window.switchTab==='function'){var t=window.switchTab;window.switchTab=function(i){var r=t.apply(this,arguments);if(on&&(i===0||i===1))setTimeout(function(){draw(i,false);},90);return r;};}
    draw(0);draw(1);
  }
  function load(){var s=el('script');s.src=(window.TYPHOON_SRC||'typhoon.js')+'?v='+Math.floor(Date.now()/600000);s.onload=start;document.head.appendChild(s);}
  window.showTyphoon=show;
})();
