/* 지도 우측 상단 '기상' 버튼: 연안 12개 지점의 기온 그래프를 각 위치에 표시
   자료는 air_temp.js(기상청, air_temp.py)와 air_temp_eu.js(유럽 ECMWF, air_temp_eu.py), 하루 세 번 갱신. 저수온 화면이면 최저, 고수온 화면이면 최고를 숫자로 보여줌 */
(function(){
  var LABEL='기상', RED='#ff6b6b', BLUE='#5b95ff', SKY='#6fe3ff', RAIN='#2fcfa8', SNOW='#e8f1ff', W=136, H=88, CW=82, CH=26;
  // 지점별 카드 위치: 점에서 카드 왼쪽 위까지의 거리(px). c=큰 카드, s=작은 이름표
  var POS={
    '인천':{c:[22,-30],s:[12,-13]},'보령':{c:[22,-44],s:[12,-13]},'영광':{c:[-158,-60],s:[12,-30]},
    '진도':{c:[-152,-62],s:[-72,-34]},'완도':{c:[-88,30],s:[-62,18]},'고흥':{c:[-34,66],s:[4,46]},
    '여수':{c:[-112,-150],s:[-84,-46]},'남해':{c:[-2,-166],s:[-30,-112]},'거제':{c:[-54,46],s:[-20,24]},'부산':{c:[26,-24],s:[-54,-40]},
    '제주 서부':{c:[-176,-44],s:[-58,-46]},'제주 동부':{c:[22,-44],s:[30,-44]}};
  var OBS={'제주 서부':'고산','제주 동부':'성산'};   // 지점 이름과 관측소 이름이 다른 곳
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
   +'.air-lg b{font-weight:700;}.air-lg em{font-style:normal;color:#ffc857;}'
   +'.air-card .vs{display:flex;gap:5px;}'
   +'@media (max-width:700px){.air-lg{left:10px;transform:none;}}'
   +'.air-dlg{position:fixed;inset:0;z-index:2000;background:#0009;display:flex;align-items:center;justify-content:center;padding:16px;}'
   +'.air-dlg .bx{width:min(560px,100%);box-sizing:border-box;background:#262626;border:1px solid #ffffff1a;border-radius:16px;padding:18px 18px 14px;color:#f1f1f1;}'
   +'.air-dlg .tp{display:flex;align-items:center;gap:10px;margin-bottom:10px;}.air-dlg h2{font-size:18px;margin:0;flex:1;}.air-dlg .v{font-size:22px;font-weight:700;}.air-dlg .v small{font-size:13px;font-weight:400;color:#b5b5b5;}'
   +'.air-dlg .x{border:0;background:#3a3a3a;color:#f1f1f1;width:32px;height:32px;border-radius:10px;font-size:18px;cursor:pointer;}'
   +'.air-dlg .cv{position:relative;height:min(330px,54vh);}.air-dlg p{margin:8px 0 0;font-size:11.5px;color:#b5b5b5;line-height:1.6;}.air-dlg p a{color:inherit;}'
   +'.air-dlg .tb{display:flex;gap:4px;background:#1b1b1b;border-radius:11px;padding:4px;margin-bottom:12px;}'
   +'.air-dlg .tb button{flex:1;border:0;background:none;color:#b5b5b5;font:inherit;font-size:13.5px;font-weight:700;height:36px;border-radius:8px;cursor:pointer;}'
   +'.air-dlg .tb small{font-size:10.5px;font-weight:400;opacity:.8;}.air-dlg .tb button[aria-selected=true]{background:#3a3a3a;color:var(--c);}.air-dlg button:focus-visible{outline:2px solid #9e9e9e;outline-offset:1px;}';
  document.head.appendChild(css);

  var D=null, on=false, layers=[null,null], btns=[], lgs=[], hooked=[false,false], loading=false;
  function el(t,c){var e=document.createElement(t);if(c)e.className=c;return e;}
  function day(i){var a=D.start.split('-'),d=new Date(+a[0],a[1]-1,+a[2]+i);return (d.getMonth()+1)+'/'+d.getDate();}
  function hot(){return document.body.classList.contains('mode-high');}
  // 유럽 자료를 기상청과 같은 모양으로: 지난 7일은 기상청 관측, 오늘부터 10일은 유럽 예보(날짜로 맞춤)
  function euro(s){
    var E=window.AIR_TEMP_EU,x=E&&E.st.filter(function(v){return v.n===s.n;})[0];if(!x)return null;
    var k=Math.round((Date.parse(D.today)-Date.parse(E.today))/864e5);if(k<0||k>3)return null;
    function f(a,b){var o=a.slice(0,D.past);for(var i=0;i<10;i++)o.push(b[i+k]==null?null:b[i+k]);return o;}
    // 유럽 모델의 지난 값(phi, plo): 관측 구간에만 놓음
    function g(b){var o=[];for(var i=0;i<D.past;i++)o.push(b&&b[i+k]!=null?b[i+k]:null);return o;}
    // 강수량·눈: 지난 7일은 기상청 관측, 오늘부터 유럽 예보
    function h(a,b){if(!b)return null;var o=[];for(var i=0;i<D.past+10;i++){var v=i<D.past?(a?a[i]:null):b[i+k];o.push(v==null?null:v);}return o;}
    return {n:s.n,s:s.s,hi:f(s.hi,x.hi),lo:f(s.lo,x.lo),phi:g(x.phi),plo:g(x.plo),pr:h(s.pr,x.pr),sn:h(s.sn,x.sn)};
  }
  // 기상청이 강수량을 발표하지 않는 날(글피 이후)은 미국 기상청 GFS 값으로 채움. us[i]=채운 날
  function fill(s){
    var U=window.AIR_TEMP_EU&&window.AIR_TEMP_EU.us,x=U&&U.st.filter(function(v){return v.n===s.n;})[0];if(!x||!s.pr)return s;
    var k=Math.round((Date.parse(D.today)-Date.parse(U.today))/864e5);if(k<0||k>2)return s;
    var o={};for(var q in s)o[q]=s[q];o.pr=s.pr.slice();o.sn=(s.sn||[]).slice();o.us=[];
    for(var i=D.past+1;i<s.hi.length;i++){var v=x.pr[i-D.past+k];if(o.pr[i]==null&&v!=null){o.pr[i]=v;o.sn[i]=x.sn[i-D.past+k];o.us[i]=true;}}
    return o;
  }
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
      var o=(POS[s.n]||{c:[20,-40],s:[12,-13]})[sm?'s':'c'],h=sm?CH:H,q=peak(s);   // 지도 카드에는 기상청 값만. 유럽은 카드를 눌렀을 때 탭으로
      // 작은 카드는 -12.0°처럼 글자가 길면 그만큼 넓힘
      var w=sm?CW+7*Math.max(0,q.v.length-5)+(s.n.length-2)*9:W+(s.n.length-2)*6;
      var cx=Math.max(o[0],Math.min(0,o[0]+w)),cy=Math.max(o[1],Math.min(0,o[1]+h));
      var pin=el('div','air-pin');
      pin.innerHTML='<svg class="ln" width="1" height="1"><line x1="0" y1="0" x2="'+cx+'" y2="'+cy+'" stroke="#f1f1f1" stroke-width="1.5"/><circle r="4.5" fill="#f1f1f1" stroke="#1b1b1b" stroke-width="2"/></svg>';
      var b=el('button','air-card'+(sm?' s':''));b.type='button';
      b.style.cssText='left:'+o[0]+'px;top:'+o[1]+'px;width:'+w+'px;height:'+h+'px';
      b.setAttribute('aria-label',s.n+' 기온, 예보 중 '+(hot()?'최고 ':'최저 ')+'기상청 '+q.d+' '+q.v+', 자세히 보기');
      b.innerHTML=sm?'<span>'+s.n+'</span><span class="vs"><span style="color:'+col+'">'+q.v+'</span>'+'</span>'
        :'<div class="h"><span>'+s.n+'</span><span style="color:'+col+'">'+q.v+'</span></div>'+spark(s,w-20,H-35,r);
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
  // '01.01.(금) 23:00' → '1/1 23시'
  function pub(t){var m=/(\d+)\.(\d+)\.\(.\) (\d+)/.exec(t||'');return m?+m[1]+'/'+ +m[2]+' '+ +m[3]+'시':t;}
  function detail(s,from){
    var e=euro(s);s=fill(s);var src=[s,e],p=D.past,n=Math.max(s.hi.length,e?e.hi.length:0),lab=[],all=[];for(var i=0;i<n;i++)lab.push(day(i));
    src.forEach(function(v){if(v)all=all.concat(v.hi,v.lo,v.phi||[],v.plo||[]);});all=all.filter(function(v){return v!=null;});
    // 탭을 바꿔도 세로축이 같아야 두 예보를 비교할 수 있음
    // 값에 바짝 맞추되, 아래에는 조금만 여유를 둠
    var mn=Math.min.apply(null,all),mx=Math.max.apply(null,all),y0=Math.floor(mn-Math.max(1,(mx-mn)*.09)),y1=Math.ceil(mx+.5),stp=mx-mn<12?2:5;
    var d=el('div','air-dlg');d.setAttribute('role','dialog');d.setAttribute('aria-modal','true');d.setAttribute('aria-label',s.n+' 기온');
    d.innerHTML='<div class="bx"><div class="tp"><h2>'+s.n+' 기온</h2><span class="v"></span><button type="button" class="x" aria-label="닫기">×</button></div>'
      +(e?'<div class="tb" role="tablist"><button type="button" role="tab" style="--c:'+(hot()?RED:BLUE)+'">기상청</button><button type="button" role="tab" style="--c:'+SKY+'">유럽 <small>ECMWF</small></button>'+'</div>':'')
      +'<div class="cv"><canvas role="img"></canvas></div><p></p></div>';
    function show(k){
      d.querySelectorAll('.tb button').forEach(function(b,i){b.setAttribute('aria-selected',String(i===k));});
      var v=src[k],q=peak(v);
      d.querySelector('.v').innerHTML='<small>'+q.d+'</small> <span style="color:'+(k?SKY:hot()?RED:BLUE)+'">'+q.v+'</span>';
      d.querySelector('p').innerHTML=k?'지난 7일 기상청 관측 · 흐린 선 유럽 모델 · '+window.AIR_TEMP_EU.up.slice(5).replace('-','/').replace(/^0/,'').replace('/0','/')+' 갱신<br>출처: 유럽 ECMWF · <a href="https://open-meteo.com/" target="_blank" rel="noopener">Open-Meteo.com</a> (CC BY 4.0)'
        :'기상청 '+(OBS[s.n]||s.n)+'('+s.s+') · 단기 '+pub(D.short)+' · 중기 '+pub(D.mid)+' 발표<br>'+(s.us?'글피부터 강수량 : 미국 기상청 GFS · <a href="https://open-meteo.com/" target="_blank" rel="noopener">Open-Meteo</a>':'강수량 예보는 모레까지');
      d.querySelector('canvas').setAttribute('aria-label',s.n+' 일 최고·최저기온 그래프, '+(k?'유럽':'기상청')+' 예보');
      
      if(!ch)ch=lines();
      if(ch){ch.data.datasets[0].data=v.hi;ch.data.datasets[1].data=v.lo;ch.data.datasets[2].data=v.phi||[];ch.data.datasets[3].data=v.plo||[];ch.data.datasets[4].data=v.pr||[];ch.data.datasets[5].data=v.sn||[];ch.data.datasets[4].hidden=!v.pr;ch.update('none');}
    }
    var ch=null;function close(){if(ch)ch.destroy();d.remove();document.removeEventListener('keydown',key);if(from.isConnected)from.focus();}
    function key(e){if(e.key==='Escape')close();}
    d.addEventListener('click',function(e){if(e.target===d||e.target.classList.contains('x'))close();});
    document.addEventListener('keydown',key);document.body.appendChild(d);d.querySelector('.x').focus();
    d.querySelectorAll('.tb button').forEach(function(b,i){b.addEventListener('click',function(){show(i);});});
    var set=function(l,a,c){return {label:l,data:a,yAxisID:'y',borderColor:c,backgroundColor:c,borderWidth:2.5,borderCapStyle:'round',cubicInterpolationMode:'monotone',pointRadius:0,pointHoverRadius:5,segment:{borderDash:function(x){return x.p1DataIndex>=p?[3,5]:undefined;}}};};
    var dim=function(l,c){var o=set(l,[],c+'73');o.borderWidth=2;o.segment={};return o;};
    // 강수는 기온과 겹치지 않게 아래의 얇은 띠에 막대로. 눈(cm)은 같은 폭의 흰 막대로 앞에 겹침(1mm 가 대략 1cm). 예보는 기온처럼 점선(테두리)으로
    var bar=function(l,c,w,o){return {type:'bar',label:l,data:[],yAxisID:'y2',grouped:false,order:o,backgroundColor:c,borderRadius:{topLeft:3,topRight:3},maxBarThickness:20*w,categoryPercentage:.9,barPercentage:.85*w,minBarLength:function(x){return x.raw>0?3:0;}};};
    var wet=Math.max.apply(null,[10].concat(s.pr||[],s.sn||[],e&&e.pr||[],e&&e.sn||[]).map(function(v){return v||0;}));
    var FF=getComputedStyle(document.body).fontFamily;
    var strip={id:'strip',beforeDatasetsDraw:function(c){
      var g=c.ctx,a=c.chartArea,y=c.scales.y2;g.save();g.fillStyle='#262626';g.fillRect(a.left,y.top-12,a.right-a.left,10);
      g.strokeStyle='#4a4a4a';g.lineWidth=1;g.beginPath();g.moveTo(a.left,y.bottom-.5);g.lineTo(a.right,y.bottom-.5);g.stroke();
      g.fillStyle='#b5b5b5';g.font='11px '+FF;g.textAlign='right';g.textBaseline='middle';g.fillText('강수',a.left-8,(y.top+y.bottom)/2);g.restore();
    },afterDatasetsDraw:function(c){
      var g=c.ctx,x=c.scales.x,y=c.scales.y2,d=c.data.datasets[4].data;g.save();g.textAlign='center';g.fillStyle='#e4e4e4';
      [[4,RAIN],[5,SNOW]].forEach(function(z){c.getDatasetMeta(z[0]).data.forEach(function(b,i){
        if(i<p||!(c.data.datasets[z[0]].data[i]>0))return;
        var w=b.width/2-.75,T=Math.min(b.y+.75,b.base-1),r=Math.min(3,b.base-T);g.beginPath();g.moveTo(b.x-w,b.base);g.lineTo(b.x-w,T+r);g.quadraticCurveTo(b.x-w,T,b.x-w+r,T);g.lineTo(b.x+w-r,T);g.quadraticCurveTo(b.x+w,T,b.x+w,T+r);g.lineTo(b.x+w,b.base);
        g.setLineDash([2.5,2.5]);g.lineWidth=1.5;g.strokeStyle=z[1];g.stroke();g.setLineDash([]);});});
      // 막대 위에 강수량 숫자만 작게. 글꼴은 화면과 같게, 글자 폭은 막대보다 좁게
      var sn=c.data.datasets[5].data,bw=(c.getDatasetMeta(4).data[0]||{}).width||14;g.textBaseline='alphabetic';
      d.forEach(function(v,i){if(!(v>=.5))return;var tx=String(Math.round(v)),z=10;
        do{g.font='600 '+z+'px '+FF;}while(g.measureText(tx).width>bw-2&&(z-=.5)>7);
        g.fillText(tx,x.getPixelForValue(i),Math.min(y.getPixelForValue(Math.max(v,sn[i]||0)),y.bottom-3)-3);});
      g.restore();
    }};
    var narrow=d.querySelector('.cv').clientWidth<420;
    var xax={border:{display:false},grid:{display:false},ticks:{autoSkip:false,maxRotation:0,color:function(c){return c.tick&&c.tick.value===p?BLUE:'#b5b5b5';},font:function(c){var t=c.tick&&c.tick.value===p;return {size:t?12.5:11,weight:t?'bold':'normal'};},callback:function(v,i){var k=Math.abs(i-p);return k%(narrow?4:2)===0?lab[i]:null;}}};
    var fc={id:'fc',beforeDatasetsDraw:function(c){var x=c.scales.x,a=c.chartArea,g=c.ctx,l=(x.getPixelForValue(p-1)+x.getPixelForValue(p))/2;g.save();g.fillStyle='#333';g.fillRect(l,a.top,a.right-l,a.bottom-a.top);g.restore();}};
    // 가로축과 '예보' 음영은 기온·강수가 같이 씀
    function lines(){return new Chart(d.querySelector('canvas'),{type:'line',data:{labels:lab,datasets:[set('최고',s.hi,RED),set('최저',s.lo,BLUE),dim('유럽 모델 최고',RED),dim('유럽 모델 최저',BLUE),bar('강수량',function(x){return x.dataIndex<p?RAIN:RAIN+'33';},1,9),bar('눈',function(x){return x.dataIndex<p?SNOW:SNOW+'40';},1,8)]},
      options:{responsive:true,maintainAspectRatio:false,interaction:{mode:'index',intersect:false},
        plugins:{legend:{display:false},tooltip:{backgroundColor:'#3a3a3a',cornerRadius:10,padding:10,footerFont:{weight:'normal',size:11},filter:function(t){return t.datasetIndex<4||t.raw>0;},callbacks:{footer:function(t){var i=t[0].dataIndex;if(t[0].chart.data.datasets[4].data!==s.pr||i<p||!(s.pr[i]>0))return '';return s.us&&s.us[i]?'강수량은 미국 기상청 GFS':'(강수량은 1mm 미만을 0.5mm로 셈)';},title:function(t){var i=t[0].dataIndex;return lab[i]+(i<p?' 관측':i===p?' 오늘 (예보)':' 예보');},label:function(t){return ' '+t.dataset.label+' '+t.parsed.y.toFixed(1)+(t.datasetIndex===4?'mm':t.datasetIndex===5?'cm':'℃');},labelColor:function(t){var c=[RED,BLUE,RED+'73',BLUE+'73',RAIN,SNOW][t.datasetIndex];return {borderColor:c,backgroundColor:c};}}}},
        scales:{x:xax,
          y2:{stack:'a',stackWeight:1,offset:false,min:0,max:wet*1.3,border:{display:false},grid:{display:false},ticks:{display:false}},
          y:{stack:'a',stackWeight:4,min:y0,max:y1,border:{display:false},grid:{color:function(c){return c.tick.value===0?'#7a7a7a':'#3a3a3a';}},ticks:{stepSize:stp,includeBounds:false,color:'#b5b5b5',font:{size:11},callback:function(v){return v-y0<(y1-y0)*.08?'':v+'°';}}}}},
      plugins:[fc,strip]});}
    show(0);
  }
  function note(){
    var t=new Date(Date.now()+9*3600e3).toISOString().slice(0,10); 
    function row(n,c,x){return '<b style="color:'+c+'">'+n+'</b> · '+(x.today!==t?'<em>'+x.today.slice(5).replace('-','/')+' 자료 (갱신 지연)</em>':x.up.slice(5).replace('-','/')+' 갱신');}
    return row('기상청',hot()?RED:BLUE,D);
  }
  function paint(){document.body.classList.toggle('wx-on',on);if(window.showTyphoon)window.showTyphoon(on);if(window.showPress)window.showPress(on);if(window.showSst)window.showSst(on);btns.forEach(function(b){b.classList.toggle('active',on);b.setAttribute('aria-pressed',String(on));});if(D)lgs.forEach(function(l){l.innerHTML=note();});draw(0);draw(1);}
  function toggle(){
    if(D||on){on=!on;paint();return;}
    if(loading)return;loading=true;
    function get(f,ok,no){var s=el('script');s.src=f+'?v='+Math.floor(Date.now()/600000);s.onload=ok;s.onerror=function(){s.remove();no();};document.head.appendChild(s);}
    function done(){loading=false;D=window.AIR_TEMP||null;if(D){on=true;paint();}else fail();}
    // 유럽 자료를 못 받아도 기상청 화면은 그대로 보여줌
    get('air_temp.js',function(){get('air_temp_eu.js',done,done);},function(){loading=false;fail();});
  }
  function fail(){btns.forEach(function(b){b.title='기온 자료를 불러오지 못했습니다. 잠시 뒤 다시 눌러 주세요.';b.textContent='기온 오류';setTimeout(function(){b.innerHTML=LABEL;},2500);});}
  function start(){
    [0,1].forEach(function(k){
      var p=document.getElementById('panel-'+k),bar=p&&p.querySelector('.map-action-controls');if(!bar)return;
      var b=el('button','contour-toggle air-toggle');b.type='button';b.id='air-toggle'+(k?'-1':'');b.innerHTML=LABEL;b.title='연안 12개 지점 기온 그래프';b.setAttribute('aria-pressed','false');
      b.addEventListener('click',toggle);bar.appendChild(b);btns.push(b);
      var l=el('div','air-lg');p.appendChild(l);lgs[k]=l;
    });
    if(typeof window.setTempMode==='function'){var o=window.setTempMode;window.setTempMode=function(m){o(m);if(on)paint();};}
    if(typeof window.switchTab==='function'){var t=window.switchTab;window.switchTab=function(i){var r=t.apply(this,arguments);if(on&&(i===0||i===1))setTimeout(function(){draw(i);},60);return r;};}
  }
  if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',start);else start();
})();
