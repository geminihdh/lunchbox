// 메뉴 글자를 밥 / 국 / 메인 / 반찬 / 김치 / 후식으로 나눠서 깔끔한 표 모양으로 보여 줘요.
// (AI가 읽어 온 메뉴도, 직접 입력한 메뉴도 똑같이 나눠요. 못 나눈 것은 "반찬"에 들어가요.)
(function(root){
  var GROUPS=[
    {key:'rice',label:'밥',color:'#d9822b'},
    {key:'soup',label:'국',color:'#2f7fc1'},
    {key:'main',label:'메인',color:'#d9480f'},
    {key:'side',label:'반찬',color:'#2f7d5b'},
    {key:'kimchi',label:'김치',color:'#c2255c'},
    {key:'dessert',label:'후식',color:'#7048e8'}
  ];
  var SOUP=/(국|탕|찌개|전골|수프|스프|국밥|해장국|죽국)$/;
  var RICE=/(밥|죽|라이스|리조또|볶음밥|덮밥|비빔밥|주먹밥|김밥|오므라이스)$/;
  var KIMCHI=/(김치|깍두기|겉절이|총각|석박지|동치미|열무)/;
  var DESSERT=/(과일|요거트|요구르트|우유|주스|음료|푸딩|쿠키|떡$|젤리|수박|사과|귤|바나나|포도|딸기|참외|오렌지|키위|배$|토마토$|방울토마토|아이스크림|케이크|빵$|식혜|두유)/;
  var MAIN=/(불고기|돈까스|돈가스|까스|가스|치킨|닭|제육|갈비|스테이크|함박|탕수육|너겟|커틀릿|고등어|갈치|삼치|조기|오징어|새우|동그랑땡|떡갈비|보쌈|수육|족발|오리|불닭|찜닭|닭갈비|생선|구이|조림|튀김|훈제|샤브|바비큐|소시지|스팸|햄)/;
  function clean(s){ return String(s||'').replace(/\([^)]*\)/g,'').replace(/\s+/g,' ').trim(); }
  function split(menu){
    var items=[], title='';
    String(menu||'').replace(/\r/g,'').split('\n').forEach(function(line){
      var t=line.trim(); if(!t) return;
      if(/^(중식|석식|조식|점심|저녁|아침)\s*[:：]?$/.test(t)){ title=t.replace(/[:：]/,''); return; }   // "중식" 같은 제목 줄
      t.split(/\s*[,，、·ㆍ/]\s*|\s{2,}/).forEach(function(x){ x=clean(x); if(x) items.push(x); });
    });
    return {title:title,items:items};
  }
  // 어느 칸에 들어갈지 정해요. 순서가 중요해요: 국 → 후식 → 김치 → 밥 → (메인 후보)
  function kind(name){
    if(SOUP.test(name)) return 'soup';
    if(KIMCHI.test(name)&&!/(김치볶음밥|김치전|김치찌개|김치국|김치말이)/.test(name)) return 'kimchi';
    if(DESSERT.test(name)) return 'dessert';
    if(RICE.test(name)) return 'rice';
    if(MAIN.test(name)) return 'mainCand';
    return 'side';
  }
  function parse(menu){
    var sp=split(menu), by={rice:[],soup:[],main:[],side:[],kimchi:[],dessert:[]}, haveMain=false;
    sp.items.forEach(function(it){
      var k=kind(it);
      if(k==='mainCand'){ if(!haveMain){ by.main.push(it); haveMain=true; } else by.side.push(it); }
      else by[k].push(it);
    });
    if(!haveMain && by.side.length && by.rice.length===0 && by.soup.length===0 && sp.items.length===1){ by.main.push(by.side.shift()); }   // 한 그릇 메뉴(예: 비빔밥 하나)는 메인으로
    return {title:sp.title,count:sp.items.length,groups:GROUPS.map(function(g){ return {key:g.key,label:g.label,color:g.color,items:by[g.key]}; }).filter(function(g){ return g.items.length; })};
  }
  function render(menu,h){
    var p=parse(menu), box=h('div',{class:'mcard'});
    if(p.title) box.append(h('div',{class:'mtitle'},p.title));
    p.groups.forEach(function(g){
      var cls='mdish'+(g.key==='side'&&g.items.length>=4?' two':'');
      box.append(h('div',{class:'mrow '+g.key},h('span',{class:'mtag',style:'--tc:'+g.color},g.label),h('div',{class:cls},g.items.map(function(x){ return h('span',null,x); }))));
    });
    return box;
  }
  var api={parse:parse,render:render,GROUPS:GROUPS};
  if(typeof module!=='undefined'&&module.exports) module.exports=api; else root.MenuView=api;
})(typeof window!=='undefined'?window:this);
