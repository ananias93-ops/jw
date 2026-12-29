/* 지도 우측 상단 '기온' 버튼: 연안 10개 지점의 기온 그래프를 각 위치에 표시
   자료는 air_temp.js (air_temp.py 가 하루 세 번 갱신). 저수온 화면이면 최저, 고수온 화면이면 최고를 숫자로 보여줌 */
(function(){
  var LABEL='기온<sup class="tg-ref">기상청</sup>', RED='#ff6b6b', BLUE='#5b95ff', W=136, H=88, CW=82, CH=26;
  // 지점별 카드 위치: 점에서 카드 왼쪽 위까지의 거리(px). c=큰 카드, s=작은 이름표
  var POS={
    '인천':{c:[22,-30],s:[12,-13]},'보령':{c:[22,-44],s:[12,-13]},'영광':{c:[-158,-60],s:[12,-30]},
    '진도':{c:[-152,-62],s:[-72,-34]},'완도':{c:[-88,30],s:[-62,18]},'고흥':{c:[-34,66],s:[-34,46]},
    '여수':{c:[-112,-150],s:[-84,-46]},'남해':{c:[-2,-166],s:[-30,-78]},'거제':{c:[-54,46],s:[-20,24]},'부산':{c:[26,-24],s:[-58,-70]}};
  var css=document.createElement('style');
  css.textContent='.air-pin{position:relative;width:0;height:0;}'
   +'.air-pin svg.ln{position:absolute;left:0;top:0;overflow:visible;pointer-events:none;}'
   +'.air-card{position:absolute;box-sizing:border-box;background:#262626;border:1px solid #ffffff2e;border-radius:12px;color:#f1f1f1;font:inherit;padding:7px 9px 5px;text-align:left;cursor:pointer;box-shadow:0 2px 10px #0007;}'
   +'.air-card:hover,.air-card:focus-visible{border-color:#9e9e9e;outline:none;}'
   +'.air-card .h{display:flex;justify-content:space-between;align-items:baseline;font-size:12.5px;font-weight:700;line-height:1.25;white-space:nowrap;}'
   +'.air-card .h small{font-size:10.5px;font-weight:400;color:#b5b5b5;margin-right:3px;}'
   +'.air-card svg{display:block;margin-top:3px;}'
   +'.air-card.s{border-radius:9px;padding:0 8px;display:flex;align-items:center;justify-content:space-between;font-size:12px;font-weight:700;white-space:nowrap;}'
   +'.air-lg{position:absolute;left:50%;bottom:22px;transform:translateX(-50%);z-index:1000;background:#262626;border:1px solid #ffffff1a;border-radius:10px;color:#d4d4d4;padding:7px 11px;font-size:11px;line-height:1.55;display:none;pointer-events:none;white-space:nowrap;box-shadow:0 2px 8px #0003;}'
   +'.air-lg i{display:inline-block;width:14px;border-top:2.5px solid;vertical-align:3px;margin:0 4px 0 9px;}.air-lg i:first-child{margin-left:0;}.air-lg em{font-style:normal;color:#ffc857;}'
   +'@media (max-width:700px){.air-lg{left:10px;transform:none;}}'
   +'.air-dlg{position:fixed;inset:0;z-index:2000;background:#0009;display:flex;align-items:center;justify-content:center;padding:16px;}'
   +'.air-dlg .bx{width:min(560px,100%);box-sizing:border-box;background:#262626;border:1px solid #ffffff1a;border-radius:16px;padding:18px 18px 14px;color:#f1f1f1;}'
   +'.air-dlg .tp{display:flex;align-items:center;gap:10px;margin-bottom:10px;}.air-dlg h2{font-size:18px;margin:0;flex:1;}.air-dlg .v{font-size:22px;font-weight:700;}.air-dlg .v small{font-size:13px;font-weight:400;color:#b5b5b5;}'
   +'.air-dlg .x{border:0;background:#3a3a3a;color:#f1f1f1;width:32px;height:32px;border-radius:10px;font-size:18px;cursor:pointer;}'
   +'.air-dlg .cv{position:relative;height:min(280px,50vh);}.air-dlg p{margin:10px 0 0;font-size:11.5px;color:#b5b5b5;line-height:1.6;}';
  document.head.appendChild(css);

  var D=null, on=false, layers=[null,null], btns=[], lgs=[], hooked=[false,false], loading=false;
  function el(t,c){var e=document.createElement(t);if(c)e.className=c;return e;}
  function day(i){var a=D.start.split('-'),d=new Date(+a[0],a[1]-1,+a[2]+i);return (d.getMonth()+1)+'/'+d.getDate();}
  function hot(){return document.body.classList.contains('mode-high');}
  // 예보 구간의 최저(저수온) 또는 최고(고수온). 같은 값이면 빠른 날짜
  function peak(s){var a=hot()?s.hi:s.lo,b=-1;for(var i=D.past;i<a.length;i++){if(a[i]==null)continue;if(b<0||(hot()?a[i]>a[b]:a[i]<a[b]))b=i;}return b<0?{d:'',v:'-'}:{d:day(b),v:a[b].toFixed(1)+'°'};}
  function range(){var a=[];D.st.forEach(function(s){a=a.concat(s.hi,s.lo);});a=a.filter(function(v){return v!=null;});return [Math.floor(Math.min.apply(null,a))-1,Math.ceil(Math.max.apply(null,a))+1];}
  function spark(s,w,h,r){
    var n=s.hi.length,x=function(i){return 1+i*(w-2)/(n-1);},y=function(v){return h-(v-r[0])/(r[1]-r[0])*h;},p=D.past;
    function line(a,c){
      function seg(f,t){var o='',m=true;for(var i=f;i<=t;i++){if(a[i]==null){m=true;continue;}o+=(m?'M':'L')+x(i).toFixed(1)+' '+y(a[i]).toFixed(1);m=false;}return o;}
      var st='" fill="none" stroke="'+c+'" stroke-width="2" stroke-linejoin="round" stroke-linecap="round"';
      return '<path d="'+seg(0,p-1)+st+'/><path d="'+seg(p-1,n-1)+st+' stroke-dasharray="2 3.6"/>';
    }
    var sx=x(p-.5),z=r[0]<0&&r[1]>0?'<line x1="0" x2="'+w+'" y1="'+y(0).toFixed(1)+'" y2="'+y(0).toFixed(1)+'" stroke="#6a6a6a" stroke-width="1"/>':'';
    return '<svg width="'+w+'" height="'+h+'" viewBox="0 0 '+w+' '+h+'" aria-hidden="true"><rect x="'+sx.toFixed(1)+'" y="0" width="'+(w-sx).toFixed(1)+'" height="'+h+'" rx="3" fill="#383838"/>'+z+line(s.hi,RED)+line(s.lo,BLUE)+'</svg>';
  }
  function small(m){return m.getZoom()<8||m.getSize().x<700;}
  function draw(k){
    var m=maps[k];if(!m)return;
    if(layers[k]){m.removeLayer(layers[k]);layers[k]=null;}
    if(lgs[k])lgs[k].style.display=on&&D?'block':'none';
    if(!on||!D)return;
    if(!m.getPane('air-pane')){m.createPane('air-pane').style.zIndex='690';}
    var sm=small(m),r=range(),col=hot()?RED:BLUE,g=L.layerGroup();
    D.st.forEach(function(s){
      var o=(POS[s.n]||{c:[20,-40],s:[12,-13]})[sm?'s':'c'],w=sm?CW:W,h=sm?CH:H,q=peak(s);
      var cx=Math.max(o[0],Math.min(0,o[0]+w)),cy=Math.max(o[1],Math.min(0,o[1]+h));
      var pin=el('div','air-pin');
      pin.innerHTML='<svg class="ln" width="1" height="1"><line x1="0" y1="0" x2="'+cx+'" y2="'+cy+'" stroke="#f1f1f1" stroke-width="1.5"/><circle r="4.5" fill="#f1f1f1" stroke="#1b1b1b" stroke-width="2"/></svg>';
      var b=el('button','air-card'+(sm?' s':''));b.type='button';
      b.style.cssText='left:'+o[0]+'px;top:'+o[1]+'px;width:'+w+'px;height:'+h+'px';
      b.setAttribute('aria-label',s.n+' 기온, 예보 중 '+(hot()?'최고 ':'최저 ')+q.d+' '+q.v+', 자세히 보기');
      b.innerHTML=sm?'<span>'+s.n+'</span><span style="color:'+col+'">'+q.v+'</span>'
        :'<div class="h"><span>'+s.n+'</span><span><small>'+q.d+'</small><span style="color:'+col+'">'+q.v+'</span></span></div>'+spark(s,W-20,H-35,r);
      L.DomEvent.disableClickPropagation(b);
      b.addEventListener('click',function(){detail(s,b);});
      pin.appendChild(b);
      L.marker([s.lat,s.lon],{pane:'air-pane',keyboard:false,interactive:false,icon:L.divIcon({className:'',html:pin,iconSize:[0,0]})}).addTo(g);
    });
    g.addTo(m);layers[k]=g;
    // 표시를 끄면 클릭이 지도 표식으로 통과하도록, 카드에서만 클릭을 받음
    g.eachLayer(function(l){var e=l.getElement();if(e){e.style.pointerEvents='none';e.querySelector('.air-card').style.pointerEvents='auto';}});
    if(!hooked[k]){hooked[k]=true;var was=sm;m.on('zoomend resize',function(){var z=small(m);if(on&&z!==was){was=z;draw(k);}else was=z;});}
  }
  function detail(s,from){
    var q=peak(s),n=s.hi.length,p=D.past,lab=[];for(var i=0;i<n;i++)lab.push(day(i));
    var d=el('div','air-dlg');d.setAttribute('role','dialog');d.setAttribute('aria-modal','true');d.setAttribute('aria-label',s.n+' 기온');
    d.innerHTML='<div class="bx"><div class="tp"><h2>'+s.n+' 기온</h2><span class="v"><small>'+q.d+'</small> <span style="color:'+(hot()?RED:BLUE)+'">'+q.v+'</span></span><button type="button" class="x" aria-label="닫기">×</button></div><div class="cv"><canvas role="img" aria-label="'+s.n+' 일 최고·최저기온 그래프"></canvas></div><p>빨강 최고 · 파랑 최저(℃), 점선은 예보. 관측은 기상청 '+s.n+' 관측소('+s.s+'), 예보는 가까운 읍면동 기준입니다.<br>단기예보 '+D.short+' · 중기예보 '+D.mid+' 발표</p></div>';
    var ch=null;function close(){if(ch)ch.destroy();d.remove();document.removeEventListener('keydown',key);if(from.isConnected)from.focus();}
    function key(e){if(e.key==='Escape')close();}
    d.addEventListener('click',function(e){if(e.target===d||e.target.classList.contains('x'))close();});
    document.addEventListener('keydown',key);document.body.appendChild(d);d.querySelector('.x').focus();
    var set=function(l,a,c){return {label:l,data:a,borderColor:c,backgroundColor:c,borderWidth:2.5,borderCapStyle:'round',cubicInterpolationMode:'monotone',pointRadius:0,pointHoverRadius:5,segment:{borderDash:function(x){return x.p1DataIndex>=p?[3,5]:undefined;}}};};
    var narrow=d.querySelector('.cv').clientWidth<420;
    ch=new Chart(d.querySelector('canvas'),{type:'line',data:{labels:lab,datasets:[set('최고',s.hi,RED),set('최저',s.lo,BLUE)]},
      options:{responsive:true,maintainAspectRatio:false,interaction:{mode:'index',intersect:false},
        plugins:{legend:{display:false},tooltip:{backgroundColor:'#3a3a3a',cornerRadius:10,padding:10,callbacks:{title:function(t){var i=t[0].dataIndex;return lab[i]+(i<p?' 관측':i===p?' 오늘 (예보)':' 예보');},label:function(t){return ' '+t.dataset.label+' '+t.parsed.y.toFixed(1)+'℃';}}}},
        scales:{x:{border:{display:false},grid:{display:false},ticks:{autoSkip:false,maxRotation:0,color:function(c){return c.tick&&c.tick.value===p?BLUE:'#b5b5b5';},font:function(c){var t=c.tick&&c.tick.value===p;return {size:t?12.5:11,weight:t?'bold':'normal'};},callback:function(v,i){var k=Math.abs(i-p);return k%(narrow?4:2)===0?lab[i]:null;}}},
          y:{border:{display:false},grid:{color:function(c){return c.tick.value===0?'#7a7a7a':'#3a3a3a';}},ticks:{color:'#b5b5b5',font:{size:11},callback:function(v){return v+'°';}}}}},
      plugins:[{id:'fc',beforeDatasetsDraw:function(c){var x=c.scales.x,a=c.chartArea,g=c.ctx,l=(x.getPixelForValue(p-1)+x.getPixelForValue(p))/2;g.save();g.fillStyle='#333';g.fillRect(l,a.top,a.right-l,a.bottom-a.top);g.fillStyle='#b5b5b5';g.font='11px sans-serif';g.textAlign='right';g.textBaseline='top';g.fillText('예보',a.right-6,a.top+5);g.restore();}}]});
  }
  function note(){
    var t=new Date(Date.now()+9*3600e3).toISOString().slice(0,10),old=D.today!==t;
    return '<i style="color:'+RED+'"></i>최고<i style="color:'+BLUE+'"></i>최저<i style="color:#d4d4d4;border-top-style:dotted"></i>예보<br>'+(old?'<em>'+D.today.slice(5).replace('-','/')+' 자료 (갱신 지연)</em>':'기상청 · '+D.up.slice(5).replace('-','/')+' 갱신');
  }
  function paint(){btns.forEach(function(b){b.classList.toggle('active',on);b.setAttribute('aria-pressed',String(on));});if(D)lgs.forEach(function(l){l.innerHTML=note();});draw(0);draw(1);}
  function toggle(){
    if(D||on){on=!on;paint();return;}
    if(loading)return;loading=true;
    var s=el('script');s.src='air_temp.js?v='+Math.floor(Date.now()/600000);
    s.onload=function(){loading=false;D=window.AIR_TEMP||null;if(D){on=true;paint();}else fail();};
    s.onerror=function(){loading=false;s.remove();fail();};
    document.head.appendChild(s);
  }
  function fail(){btns.forEach(function(b){b.title='기온 자료를 불러오지 못했습니다. 잠시 뒤 다시 눌러 주세요.';b.textContent='기온 오류';setTimeout(function(){b.innerHTML=LABEL;},2500);});}
  function start(){
    [0,1].forEach(function(k){
      var p=document.getElementById('panel-'+k),bar=p&&p.querySelector('.map-action-controls');if(!bar)return;
      var b=el('button','contour-toggle air-toggle');b.type='button';b.id='air-toggle'+(k?'-1':'');b.innerHTML=LABEL;b.title='연안 10개 지점 기온 그래프';b.setAttribute('aria-pressed','false');
      b.addEventListener('click',toggle);bar.appendChild(b);btns.push(b);
      var l=el('div','air-lg');p.appendChild(l);lgs[k]=l;
    });
    if(typeof window.setTempMode==='function'){var o=window.setTempMode;window.setTempMode=function(m){o(m);if(on)paint();};}
    if(typeof window.switchTab==='function'){var t=window.switchTab;window.switchTab=function(i){var r=t.apply(this,arguments);if(on&&(i===0||i===1))setTimeout(function(){draw(i);},60);return r;};}
  }
  if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',start);else start();
})();
