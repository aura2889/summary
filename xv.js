/* Новый вид «Пульт» для «Выход ТС». Включается кнопкой в шапке; обычный вид не меняется. Данные берёт у страницы (DATA, DRV) и из history.json, repair.json, prod.json, pickups.json. */
(function(){
var X=window.XV={on:false},CTX=null,HIST=null,REP=null,PRD=null,PKP=null,root=null,booted=false;
var S={tab:'ov',dep:null,type:null,veh:null,q:'',seg:'all',win:14,hm:'dep',more:'disp',disp:null,ak:null,norm:4200,tw:30};
var $=function(s){return document.querySelector(s)};
function esc(s){return String(s==null?'':s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;')}
function word(n,a,b,c){var m=Math.abs(n)%100,k=m%10;return m>10&&m<20?c:k==1?a:k>1&&k<5?b:c}
function fk(n){return String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g,'\u00a0')}
function fmtD(i){var p=String(i).split('-');return p.length==3?p[2]+'.'+p[1]+'.'+p[0]:i}
function sg(n){return (n>0?'+':'')+n}
function NOR(s){return String(s||'').toUpperCase().replace(/[A-Z]/g,function(c){return({A:'А',B:'В',C:'С',E:'Е',H:'Н',K:'К',M:'М',O:'О',P:'Р',T:'Т',X:'Х',Y:'У'})[c]||c}).replace(/[^0-9А-ЯЁӘІҢҒҮҰҚӨҺ]/g,'')}
function D(){return CTX.DATA}function DR(){return CTX.DRV||{}}
function tot(v){return (v.d||0)+(v.n||0)}
function get(u){return fetch(u+'?'+Date.now(),{cache:'no-store'}).then(function(r){if(!r.ok)throw 0;return r.json()})}
/* ---------- модель ---------- */
function model(){var d=D(),pd={},pdD={},pdN={},fd={},fdD={},fdN={},tp={};
 d.types.forEach(function(t){tp[t.p]=t;for(var k in (t.dp||{})){var x=t.dp[k];pd[k]=(pd[k]||0)+x[0]+x[1];pdD[k]=(pdD[k]||0)+x[0];pdN[k]=(pdN[k]||0)+x[1]}});
 (d.veh||[]).forEach(function(v){fd[v.dep]=(fd[v.dep]||0)+tot(v);fdD[v.dep]=(fdD[v.dep]||0)+(v.d||0);fdN[v.dep]=(fdN[v.dep]||0)+(v.n||0)});
 var ks={};Object.keys(pd).concat(Object.keys(fd)).forEach(function(k){ks[k]=1});
 var deps=Object.keys(ks).map(function(k){return{b:k,plan:pd[k]||0,fact:fd[k]||0,pD:pdD[k]||0,pN:pdN[k]||0,fD:fdD[k]||0,fN:fdN[k]||0,nd:(d.nd||[]).indexOf(k)>-1}}).sort(function(a,b){return Math.max(b.plan,b.fact)-Math.max(a.plan,a.fact)});
 return{deps:deps,tp:tp}}
function hi(){return HIST?HIST.dates.indexOf(D().date):-1}
function series(arr,i,n,f){var o=[];for(var j=Math.max(0,i-n+1);j<=i;j++)o.push(arr[j]?f(arr[j]):null);return o}
/* ---------- графика ---------- */
function spark(a,col){a=a.filter(function(x){return x!=null});if(a.length<2)return'';var mn=Math.min.apply(0,a),mx=Math.max.apply(0,a),r=(mx-mn)||1,w=100,h=34;
 var p=a.map(function(v,i){return(i*w/(a.length-1)).toFixed(1)+','+(h-3-(v-mn)/r*(h-8)).toFixed(1)});
 return'<svg viewBox="0 0 100 34" preserveAspectRatio="none"><polygon points="0,34 '+p.join(' ')+' 100,34" fill="'+col+'" opacity=".12"/><polyline points="'+p.join(' ')+'" fill="none" stroke="'+col+'" stroke-width="2" vector-effect="non-scaling-stroke" stroke-linejoin="round"/></svg>'}
function dl(v,good){if(v==null||isNaN(v))return'';if(!v)return'<span class="dl">без изм.</span>';var ok=good>0?v>0:v<0;return'<span class="dl '+(ok?'g':'r')+'">'+(v>0?'▲':'▼')+' '+Math.abs(v)+'</span>'}
function cls(diff){return diff>=0?'':diff>=-2?'w':'r'}
function barRow(name,sub,plan,fact,go,extra){var p=plan?Math.min(100,Math.round(fact/plan*100)):(fact?100:0);
 return'<button class="rw" '+go+'><div class="n">'+name+(sub?'<small>'+sub+'</small>':'')+'</div><div class="pb"><i class="'+(plan?cls(fact-plan):'')+'" style="width:'+p+'%"></i></div><div class="v">'+fact+'<small> / '+plan+'</small>'+(extra||'')+'</div></button>'}
function vtags(a){return'<div class="tg">'+a.map(function(v){return'<button data-veh="'+esc(v.num)+'">'+esc(v.num)+(v.n?'<b>'+(v.d?'д/н':'н')+'</b>':'')+'</button>'}).join('')+'</div>'}
function drvOf(n){return (DR().map||{})[n]||[]}
function vcard(num){var v=(D().veh||[]).filter(function(x){return x.num==num})[0];if(!v)return'';var dr=drvOf(num),fl=(DR().fleet||{})[num]||{};
 function tel(t){return t?' · <a href="tel:'+esc(String(t).replace(/[^\d+]/g,''))+'">'+esc(t)+'</a>':''}
 var inf=[fl.m&&esc(fl.m),fl.y&&fl.y+' г.',fl.o&&'владелец: '+esc(fl.o),fl.ok!=null&&'пробег за октябрь: '+fk(fl.ok)+' км'].filter(Boolean).join(' · ');
 return'<div class="vc"><span><b>'+esc(num)+'</b> · '+esc(v.t)+' · '+esc(v.dep)+' · '+(v.d&&v.n?'день и ночь':v.n?'ночь':'день')+'</span>'+dr.map(function(x){return'<span><b>'+esc(x.n)+'</b>'+(x.sh?' <small class="m">('+esc(x.sh)+')</small>':'')+tel(x.t)+tel(x.t2)+'</span>'}).join('')+(dr.length?'':'<span class="m">водитель в файлах не указан</span>')+(inf?'<span class="m">'+inf+'</span>':'')+'<button data-act="cv" style="margin-left:auto">✕</button></div>'}
function crumb(a){return'<div class="crumb">'+a.map(function(x,i){return i==a.length-1?'<b>'+esc(x[0])+'</b>':'<button data-act="'+x[1]+'">'+esc(x[0])+'</button><span>›</span>'}).join('')+'</div>'}
function chart(vals,plans,labels){var mx=Math.max.apply(0,vals.concat(plans).filter(function(x){return x!=null}).concat([1]));
 return'<div class="ch">'+vals.map(function(v,i){var pl=plans[i],h=v==null?0:Math.round(v/mx*100);return'<div title="'+esc(labels[i])+': '+(v==null?'-':v)+(pl!=null?' из '+pl:'')+'"><i class="'+(pl!=null&&v!=null?(v<pl-2?'r':v<pl?'':'g'):'')+'" style="height:'+h+'%"></i>'+(pl!=null?'<em style="bottom:'+Math.round(pl/mx*100)+'%"></em>':'')+'</div>'}).join('')+'</div><div class="cl">'+labels.map(function(l,i){return'<span>'+(vals.length>16&&i%2?'':esc(l.slice(0,2)))+'</span>'}).join('')+'</div>'}
function search(){return'<div class="sr"><input type="search" id="xq" placeholder="Поиск: номер машины или фамилия водителя" value="'+esc(S.q)+'" autocomplete="off"><div id="xr"></div></div>'}
function doSearch(){var q=NOR(S.q),raw=S.q.trim().toLowerCase(),el=$('#xr');if(!el)return;if(q.length<2&&raw.length<3){el.innerHTML='';return}
 var out=[],seen={};(D().veh||[]).forEach(function(v){if(q.length>=2&&NOR(v.num).indexOf(q)>-1){out.push({k:v.num,a:v.num+' · '+v.t,b:v.dep});seen[v.num]=1}});
 var m=DR().map||{};Object.keys(m).forEach(function(n){if(seen[n])return;if(m[n].some(function(x){return String(x.n).toLowerCase().indexOf(raw)>-1})){var v=(D().veh||[]).filter(function(x){return x.num==n})[0];if(v)out.push({k:n,a:m[n].map(function(x){return x.n}).join(', '),b:n+' · '+v.dep})}});
 el.innerHTML=out.length?out.slice(0,12).map(function(x){return'<button data-veh="'+esc(x.k)+'">'+esc(x.a)+'<small>'+esc(x.b)+'</small></button>'}).join(''):'<p>Ничего не найдено</p>'}
function chkItems(){var c=D().chk;return c?c.items.filter(function(i){return i.k!=='newdept'}):[]}
function chkTxt(i){var w='<b>'+esc(i.dep||'')+' · '+esc(i.t||'')+'</b>';
 if(i.k=='total')return'<b>Всего ТС</b>: сегодня '+i.now+', обычно около '+i.med;
 var v=i.veh&&i.veh.length?' <small class="m">'+i.veh.map(esc).join(', ')+'</small>':'';
 var t={drop:'сегодня '+i.now+', обычно ~'+i.med+' (вчера '+i.prev+') - резко меньше',move:'сегодня '+i.now+', обычно ~'+i.med+(i.to&&i.to.length?' - похоже, переведены в '+i.to.map(esc).join(', '):' - перевод в другой цех?'),jump:'сегодня '+i.now+', обычно ~'+i.med+' - резко больше',night:'ночь '+i.now+', обычно её нет - возможно, лишняя «н»'+v,nogo:'ночи нет, обычно ~'+i.med+' - возможно, забыли «н»',shift:'ночь '+i.now+' при обычных '+i.med+' (вчера '+i.prev+')'+v}[i.k]||'';
 return w+': '+t}
function ov(){var d=D(),T=d.totals,m=model(),i=hi(),pv=i>0?HIST.tot[i-1]:null,ck=chkItems().filter(function(x){return x.k!=='move'});
 var lack=T.plan-T.fact,N=30,sF=HIST?series(HIST.tot,i,N,function(x){return x[1]}):[],sD=HIST?series(HIST.tot,i,N,function(x){return x[0]-x[1]}):[],sN=HIST?series(HIST.tot,i,N,function(x){return x[3]}):[];
 var h='<p class="st">Сегодня вышло <mark>'+T.fact+'</mark> из <mark class="g">'+T.plan+'</mark> ТС ('+Math.round(T.fact/T.plan*100)+'%): днём '+T.day+', ночью '+T.night+'.'+(lack>0?' Не хватает <mark class="r">'+lack+'</mark>.':lack<0?' Выше плана на '+(-lack)+'.':' План выполнен.')+'</p>';
 h+='<div class="kp"><div class="k"><small>Вышло</small><b>'+T.fact+'<i>из '+T.plan+'</i></b>'+(pv?dl(T.fact-pv[1],1):'')+spark(sF,'var(--xa)')+'</div>'+
 '<div class="k"><small>Не хватает</small><b>'+Math.max(0,lack)+'<i>ТС</i></b>'+(pv?dl(lack-(pv[0]-pv[1]),-1):'')+spark(sD,'var(--xr)')+'</div>'+
 '<div class="k"><small>Ночью</small><b>'+T.night+'<i>ТС</i></b>'+(pv?dl(T.night-pv[3],1):'')+spark(sN,'var(--xw)')+'</div>'+
 '<div class="k"><small>Проверка</small><b>'+ck.length+'<i>'+word(ck.length,'пункт','пункта','пунктов')+'</i></b><small style="margin-top:6px">'+(ck.length?'есть что уточнить у диспетчеров':'расхождений нет')+'</small></div></div>';
 var att=[];d.types.filter(function(t){return t.diff<=-2}).sort(function(a,b){return a.diff-b.diff}).slice(0,5).forEach(function(t){var p=HIST&&HIST.types[t.p]&&i>0&&HIST.types[t.p].v[i-1];att.push('<button class="card w1" data-type="'+esc(t.p)+'" style="width:100%;text-align:left"><b>'+esc(t.name)+'</b>: не хватает '+(-t.diff)+' (план '+t.plan+', вышло '+t.fact+')'+(p?' <span class="dl">вчера '+sg(p[1]-p[0])+'</span>':'')+'</button>')});
 ck.forEach(function(x){att.push('<div class="card w1">'+chkTxt(x)+'</div>')});
 if((d.nd||[]).length)att.push('<div class="card w1">Новые отделы в файлах: <b>'+esc(d.nd.join(', '))+'</b> - показаны отдельно, в плане их нет</div>');
 h+='<h2>Требует внимания</h2>'+(att.length?att.join(''):'<div class="card">Всё в норме: заметных недовыходов и подозрительных расхождений нет.</div>');
 h+='<h2>Цеха</h2><div class="sg">'+[['all','Всего'],['day','День'],['night','Ночь']].map(function(x){return'<button data-seg="'+x[0]+'" class="'+(S.seg==x[0]?'on':'')+'">'+x[1]+'</button>'}).join('')+'</div>';
 m.deps.forEach(function(x){var pl=S.seg=='day'?x.pD:S.seg=='night'?x.pN:x.plan,fc=S.seg=='day'?x.fD:S.seg=='night'?x.fN:x.fact;if(!pl&&!fc)return;
  h+=barRow(esc(x.b)+(x.nd?' <small class="m">новый</small>':''),'',pl,fc,'data-dep="'+esc(x.b)+'"',fc-pl?'<span class="dl '+(fc<pl?'r':'g')+'">'+sg(fc-pl)+'</span>':'')});
 return search()+h+(S.veh?vcard(S.veh):'')}
function depV(){var d=D(),m=model(),dep=S.dep,z=m.deps.filter(function(x){return x.b==dep})[0]||{plan:0,fact:0,fN:0,fD:0},vs=(d.veh||[]).filter(function(v){return v.dep==dep}),by={};
 vs.forEach(function(v){(by[v.p]=by[v.p]||[]).push(v)});var ps={};Object.keys(by).forEach(function(p){ps[p]=1});d.types.forEach(function(t){if(t.dp&&t.dp[dep])ps[t.p]=1});
 var i=hi(),H=HIST&&HIST.deps[dep],n=S.tw,h=crumb([[S.tab=='hm'?'По датам':'Обзор','ov0'],[dep]])+'<h1 style="margin:0 0 6px">'+esc(dep)+'</h1><p class="st">Вышло <mark>'+z.fact+'</mark> из <mark class="g">'+z.plan+'</mark> ТС: днём '+z.fD+', ночью '+z.fN+'.'+(z.plan>z.fact?' Не хватает <mark class="r">'+(z.plan-z.fact)+'</mark>.':'')+'</p>';
 if(H&&i>=0){var a=H.v.slice(Math.max(0,i-n+1),i+1),ds=HIST.dates.slice(Math.max(0,i-n+1),i+1);h+='<div class="card"><b>Динамика за '+a.length+' дн.</b> <small class="m">столбик - вышло, пунктир - план</small>'+chart(a.map(function(x){return x?x[1]:null}),a.map(function(x){return x?x[0]:null}),ds.map(function(x){return x.slice(8)}))+'</div>'}
 h+='<h2>По технике</h2>';
 Object.keys(ps).map(function(p){return{p:p,t:m.tp[p],a:by[p]||[]}}).sort(function(a,b){return b.a.length-a.a.length}).forEach(function(g){var pl=g.t&&g.t.dp&&g.t.dp[dep]?g.t.dp[dep][0]+g.t.dp[dep][1]:0,fc=g.a.reduce(function(s,v){return s+tot(v)},0);
  h+='<div class="card"><div style="display:flex;justify-content:space-between;gap:8px"><b>'+esc(g.t?g.t.name:g.p)+'</b><span><b>'+fc+'</b> <small class="m">/ '+pl+'</small>'+(fc-pl?' <span class="dl '+(fc<pl?'r':'g')+'">'+sg(fc-pl)+'</span>':'')+'</span></div>'+(g.a.length?'<div style="margin-top:8px">'+vtags(g.a)+'</div>':'')+'</div>'});
 return h+(S.veh?vcard(S.veh):'')}
function tyL(){var d=D(),i=hi(),h='<h2>Типы техники · нажмите для динамики</h2>';
 d.types.slice().sort(function(a,b){return a.diff-b.diff||b.plan-a.plan}).forEach(function(t){var H=HIST&&HIST.types[t.p],sp=H&&i>=0?series(H.v,i,14,function(x){return x[1]}):[],pv=H&&i>0&&H.v[i-1];
  h+='<button class="rw" data-type="'+esc(t.p)+'" style="grid-template-columns:minmax(0,1.3fr) 70px auto"><div class="n">'+esc(t.name)+'<small>'+esc(t.p)+' · день '+t.day+' / ночь '+t.night+'</small></div><div class="k" style="border:0;padding:0;background:none">'+spark(sp,t.diff<0?'var(--xr)':'var(--xa)')+'</div><div class="v">'+t.fact+'<small> / '+t.plan+'</small>'+(t.diff?' <span class="dl '+cls2(t.diff)+'">'+sg(t.diff)+'</span>':'')+'</div></button>'});
 return h}
function cls2(d){return d>=0?'g':d>=-2?'w':'r'}
function tyV(){var d=D(),m=model(),t=m.tp[S.type];if(!t){S.type=null;return tyL()}var vs=(d.veh||[]).filter(function(v){return v.p==t.p}),i=hi(),H=HIST&&HIST.types[t.p],n=S.tw;
 var h=crumb([[S.tab=='hm'?'По датам':'Типы','ty0'],[t.name]])+'<h1 style="margin:0 0 6px">'+esc(t.name)+'</h1><p class="st">План <mark class="g">'+t.plan+'</mark>, вышло <mark>'+t.fact+'</mark> (днём '+t.day+', ночью '+t.night+').'+(t.diff<0?' Не хватает <mark class="r">'+(-t.diff)+'</mark>.':'')+'</p>';
 h+='<div class="sg">'+[10,20,30].map(function(x){return'<button data-tw="'+x+'" class="'+(S.tw==x?'on':'')+'">'+x+' дн.</button>'}).join('')+'</div>';
 if(H&&i>=0){var a=H.v.slice(Math.max(0,i-n+1),i+1),ds=HIST.dates.slice(Math.max(0,i-n+1),i+1);
  h+='<div class="card"><b>Вышло по дням</b> <small class="m">пунктир - план дня</small>'+chart(a.map(function(x){return x?x[1]:null}),a.map(function(x){return x?x[0]:null}),ds.map(function(x){return x.slice(8)}))+'</div>';
  h+='<div class="hm"><table class="pv"><tr><th>Дата</th><th>План</th><th>Факт</th><th>Откл.</th><th>Д/Н</th></tr>'+a.map(function(x,j){return{x:x,d:ds[j]}}).reverse().map(function(o){var x=o.x;return x?'<tr><td>'+esc(fmtD(o.d).slice(0,5))+'</td><td>'+x[0]+'</td><td><b>'+x[1]+'</b></td><td style="color:var(--'+(x[1]<x[0]?'xr':'xg')+')">'+(x[1]-x[0]?sg(x[1]-x[0]):'0')+'</td><td>'+x[2]+'/'+x[3]+'</td></tr>':''}).join('')+'</table></div>'}
 h+='<h2>По цехам сегодня</h2>';var deps={};vs.forEach(function(v){(deps[v.dep]=deps[v.dep]||[]).push(v)});Object.keys(t.dp||{}).forEach(function(k){deps[k]=deps[k]||[]});
 Object.keys(deps).sort(function(a,b){return deps[b].length-deps[a].length}).forEach(function(k){var a=deps[k],pl=t.dp&&t.dp[k]?t.dp[k][0]+t.dp[k][1]:0,fc=a.reduce(function(s,v){return s+tot(v)},0);
  h+='<div class="card"><div style="display:flex;justify-content:space-between"><b>'+esc(k)+'</b><span><b>'+fc+'</b> <small class="m">/ '+pl+'</small></span></div>'+(a.length?'<div style="margin-top:8px">'+vtags(a)+'</div>':'')+'</div>'});
 return h+(S.veh?vcard(S.veh):'')}
function heat(){if(!HIST)return'<p class="st">Загрузка истории…</p>';var i=hi(),n=S.win,src=S.hm=='dep'?HIST.deps:HIST.types,ds=HIST.dates.slice(Math.max(0,i-n+1),i+1),from=Math.max(0,i-n+1);
 var rows=Object.keys(src).map(function(k){var v=src[k].v.slice(from,i+1),sum=0,any=0;v.forEach(function(x){if(x){sum+=Math.min(0,x[1]-x[0]);if(x[0]||x[1])any=1}});return{k:k,n:S.hm=='dep'?k:src[k].n,v:v,sum:sum,any:any}}).filter(function(r){return r.any}).sort(function(a,b){return a.sum-b.sum});
 var h='<h1 style="margin:0 0 6px">По датам</h1><p class="st">Недовыход (факт минус план) по дням: видно, где стабильно не хватает, а где случайный провал. Нажмите на строку.</p><div class="sg">'+[['dep','Цеха'],['type','Типы']].map(function(x){return'<button data-hm="'+x[0]+'" class="'+(S.hm==x[0]?'on':'')+'">'+x[1]+'</button>'}).join('')+'</div> <div class="sg">'+[7,14,30].map(function(x){return'<button data-win="'+x+'" class="'+(S.win==x?'on':'')+'">'+x+' дн.</button>'}).join('')+'</div>';
 h+='<div class="lg"><span><i class="c0"></i>по плану или больше</span><span><i class="c1"></i>не хватает 1-2</span><span><i class="c2"></i>3 и больше</span><span><i class="cp"></i>вне плана</span></div>';
 h+='<div class="hm"><table class="h"><tr><th class="l">'+(S.hm=='dep'?'Цех':'Тип')+'</th>'+ds.map(function(x){return'<th title="'+esc(fmtD(x))+'">'+x.slice(8)+'</th>'}).join('')+'</tr>';
 rows.forEach(function(r){h+='<tr><td class="l"><button '+(S.hm=='dep'?'data-dep':'data-type')+'="'+esc(r.k)+'">'+esc(r.n)+'</button></td>'+r.v.map(function(x,j){if(!x)return'<td class="c cn">·</td>';var df=x[1]-x[0],c=!x[0]&&x[1]?'cp':df>=0?'c0':df>=-2?'c1':'c2';return'<td class="c '+c+'" title="'+esc(fmtD(ds[j]))+': план '+x[0]+', факт '+x[1]+'">'+(df?sg(df):'')+'</td>'}).join('')+'</tr>'});
 return h+'</table></div>'}
function more(){var h='<div class="sg">'+[['disp','Диспетчеры'],['nach','Ремонт'],['prod','Производство']].map(function(x){return'<button data-more="'+x[0]+'" class="'+(S.more==x[0]?'on':'')+'">'+x[1]+'</button>'}).join('')+'</div>';
 return h+(S.more=='disp'?disp():S.more=='nach'?nach():prod())}
function disp(){var d=D(),L=d.disp||[],m=model();
 if(S.disp!=null&&L[S.disp]){var g=+S.disp,a=(d.veh||[]).filter(function(v){return v.g==g}),by={};a.forEach(function(v){(by[v.p]=by[v.p]||[]).push(v)});
  return crumb([['Диспетчеры','dp0'],[L[g].name]])+'<p class="st"><b>'+esc(L[g].name)+'</b> <small class="m">'+esc(L[g].src||'')+'</small><br>В сводке <mark>'+a.length+'</mark> '+word(a.length,'машина','машины','машин')+', с ночью: '+a.filter(function(v){return v.n}).length+'.</p>'+Object.keys(by).sort(function(p,q){return by[q].length-by[p].length}).map(function(p){return'<div class="card"><b>'+esc(m.tp[p]?m.tp[p].name:p)+'</b> <small class="m">'+by[p].length+'</small><div style="margin-top:8px">'+vtags(by[p])+'</div></div>'}).join('')+(S.veh?vcard(S.veh):'')}
 return'<p class="st">Сводку собрали из <mark>'+L.length+'</mark> '+word(L.length,'файла','файлов','файлов')+'. Нажмите на диспетчера, чтобы увидеть его технику.</p>'+L.map(function(x,i){var a=(d.veh||[]).filter(function(v){return v.g==i});return'<button class="rw" data-disp="'+i+'" style="grid-template-columns:minmax(0,1fr) auto"><div class="n">'+esc(x.name)+'<small>'+esc(x.src||'')+'</small></div><div class="v">'+a.length+'<small> машин · ночью '+a.filter(function(v){return v.n}).length+'</small></div></button>'}).join('')}
function rv(v){var c=v.days>=60?'r':v.days>=30?'w':'g';return'<div class="card"><b>'+esc(v.num)+'</b> '+esc(v.type||'')+' '+esc(v.make||'')+(v.year?' · '+esc(v.year)+' г.':'')+' <span class="dl '+c+'" style="float:right">'+(v.days||0)+' дн.</span><br><small class="m">'+(v.from?'с '+fmtD(v.from)+' · ':'')+esc(v.work||'')+'</small></div>'}
function nach(){if(!REP)return'<p class="st">Загрузка…</p>';var aks=REP.aks||[],all=[];aks.forEach(function(a){a.vehs.forEach(function(v){all.push(v)})});
 if(S.ak!=null){var a=aks.filter(function(x){return x.n==S.ak})[0];if(a)return crumb([['Ремонт','ak0'],['Автоколонна №'+a.n]])+'<p class="st m">'+esc(a.chief||'')+'</p>'+a.vehs.slice().sort(function(p,q){return(q.days||0)-(p.days||0)}).map(rv).join('')}
 var lg=all.filter(function(v){return(v.days||0)>=30}).sort(function(a,b){return b.days-a.days});
 return'<p class="st">Сейчас в ремонте <mark class="r">'+all.length+'</mark> '+word(all.length,'машина','машины','машин')+'; дольше месяца стоят <mark>'+lg.length+'</mark>'+(lg[0]?', дольше всех - '+esc(lg[0].num)+' ('+lg[0].days+' дн.)':'')+'.</p><h2>Автоколонны</h2>'+aks.map(function(a){var l=a.vehs.filter(function(v){return(v.days||0)>=30}).length;return'<button class="rw" data-ak="'+a.n+'" style="grid-template-columns:minmax(0,1fr) auto"><div class="n">Автоколонна №'+a.n+'<small>'+esc(a.chief||'')+'</small></div><div class="v">'+a.vehs.length+'<small> в ремонте'+(l?' · <span style="color:var(--xr)">'+l+' дольше 30 дн.</span>':'')+'</small></div></button>'}).join('')+(lg.length?'<h2>Дольше всего в ремонте</h2>'+lg.slice(0,10).map(rv).join(''):'')}
function prod(){if(!PRD)return'<p class="st">Загрузка…</p>';var a=PRD.aks||[],t=PRD.tot||{};
 return'<p class="st">План <mark class="g">'+(t.plan||0)+'</mark>, факт <mark>'+(t.fact||0)+'</mark>'+(t.dev?(t.dev>0?', выше плана на '+t.dev:', не хватает <mark class="r">'+(-t.dev)+'</mark>'):'')+'. В ремонте '+(t.rep||0)+(t.kip?'. КИП '+Math.round(t.kip*100)+'%':'')+'.</p><h2>Автоколонны</h2>'+a.map(function(x){return barRow(esc(x.name),'в ремонте '+(x.rep||0)+(x.kip?' · КИП '+Math.round(x.kip*100)+'%':'')+(x.ktg?' · КТГ '+Math.round(x.ktg*100)+'%':'')+' · линия '+(x.line||0),x.plan||0,x.fact||0,'',(x.dev||0)?'<span class="dl '+((x.dev||0)<0?'r':'g')+'">'+sg(x.dev)+'</span>':'')}).join('')}
/* ---------- пикапы ---------- */
function pkCuts(norm){var R=PKP.rows,by={};R.forEach(function(r){if(r.p=='13'&&r.km!=null)(by[r.dep]=by[r.dep]||[]).push(r)});var out=[],per=[];
 Object.keys(by).forEach(function(dep){var a=by[dep],n=a.length,t=a.reduce(function(s,x){return s+x.km},0),need=Math.max(1,Math.ceil(t/norm)),idle=a.filter(function(x){return x.cls=='стоит'}).length,k=Math.max(idle,n>1?Math.min(n-need,Math.floor(n/4)):0);k=n>1?Math.min(k,n-1):0;
  var pick=a.slice().sort(function(x,y){var ox=(x.o=='Мобил'||x.o=='MetaCortex')?0:-300,oy=(y.o=='Мобил'||y.o=='MetaCortex')?0:-300;return((x.km>PKP.idle)-(y.km>PKP.idle))||((x.km+ox)-(y.km+oy))||((x.y||0)-(y.y||0))}).slice(0,k);
  pick.forEach(function(x){out.push(x)});if(k)per.push({dep:dep,n:n,k:k,avg:Math.round(t/n),pick:pick})});
 per.sort(function(a,b){return b.k-a.k||b.n-a.n});return{all:out,per:per}}
function pk(){if(!PKP)return'<p class="st">Загрузка анализа…</p>';var P=PKP,R=P.rows,r13=R.filter(function(r){return r.p=='13'}),r131=R.filter(function(r){return r.p=='13.1'}),c=pkCuts(S.norm),idle=r13.filter(function(r){return r.cls=='стоит'}),own=function(r){return r.o!='Мобил'&&r.o!='MetaCortex'};
 var h='<h1 style="margin:0 0 6px">Пикапы: где можно сократить</h1><p class="st">В сводке <mark>'+R.length+'</mark> пикапов: <mark>'+r13.length+'</mark> с водителем (13) и <mark>'+r131.length+'</mark> самовождение (13.1). По пробегу за октябрь парк загружен ровно: медиана <mark>'+fk(P.q13.med)+'</mark> км на машину с водителем. При норме '+fk(S.norm)+' км/мес можно сократить около <mark class="r">'+c.all.length+'</mark> машин с водителем.</p>';
 h+='<div class="kp"><div class="k"><small>С водителем (13)</small><b>'+r13.length+'</b></div><div class="k"><small>Самовождение (13.1)</small><b>'+r131.length+'</b></div><div class="k"><small>Кандидатов на сокращение</small><b>'+c.all.length+'</b><small>при норме '+fk(S.norm)+' км</small></div><div class="k"><small>Стоят (≤'+P.idle+' км)</small><b>'+idle.length+'</b><small>из них свои: '+idle.filter(own).length+'</small></div></div>';
 h+='<h2>Норма загрузки</h2><div class="sg">'+P.sens.map(function(s){return'<button data-norm="'+s.norm+'" class="'+(S.norm==s.norm?'on':'')+'">'+fk(s.norm)+'</button>'}).join('')+'</div> <small class="m">км в месяц на одну машину. Чем выше норма, тем больше можно сократить. Средняя загрузка парка - '+fk(P.q13.med)+'.</small>';
 h+='<h2>С водителем (13): по цехам</h2>'+(c.per.length?c.per.map(function(p){return'<div class="card"><div style="display:flex;justify-content:space-between"><b>'+esc(p.dep)+'</b><span><b>'+p.n+' → '+(p.n-p.k)+'</b> <span class="dl r">−'+p.k+'</span></span></div><small class="m">в среднем '+fk(p.avg)+' км на машину</small><div class="tg" style="margin-top:8px">'+p.pick.map(function(x){return'<button data-veh="'+esc(x.num)+'">'+esc(x.num)+'<b>'+fk(x.km)+' км</b></button>'}).join('')+'</div></div>'}).join(''):'<div class="card">При такой норме сокращать нечего.</div>');
 h+='<p class="st m" style="font-size:13px">Сначала убираются стоящие, затем с наименьшим пробегом; свои машины раньше арендных; в цехе остаётся не меньше трёх четвертей машин и не меньше одной. Высвободившегося водителя можно закрепить за самовождением или передать в другой цех.</p>';
 var lowPool=P.watch131;h+='<h2>Самовождение (13.1): не сокращаем</h2><div class="card">У этих машин нет водителя - они закреплены за сотрудниками, сокращение оставит человека без транспорта. Смотреть стоит только на почти не используемые ('+lowPool.length+' шт.): возможно, машину можно передать другому сотруднику того же цеха.</div>';
 if(lowPool.length)h+='<div class="hm"><table class="pv"><tr><th>Номер</th><th>Цех</th><th>км окт.</th><th>Год</th></tr>'+lowPool.map(function(x){return'<tr><td><button data-veh="'+esc(x.num)+'" style="color:var(--xa);font-weight:700">'+esc(x.num)+'</button></td><td>'+esc(x.dep)+'</td><td>'+fk(x.km)+'</td><td>'+(x.y||'')+'</td></tr>'}).join('')+'</table></div>';
 if(P.old&&P.old.length)h+='<h2>Свои старые (на замену или списание)</h2><div class="hm"><table class="pv"><tr><th>Номер</th><th>Цех</th><th>Год</th><th>Одометр</th><th>км окт.</th></tr>'+P.old.map(function(x){return'<tr><td><button data-veh="'+esc(x.num)+'" style="color:var(--xa);font-weight:700">'+esc(x.num)+'</button></td><td>'+esc(x.dep)+' <small class="m">'+x.p+'</small></td><td>'+(x.y||'')+'</td><td>'+(x.odo?fk(x.odo):'')+'</td><td>'+(x.km==null?'':fk(x.km))+'</td></tr>'}).join('')+'</table></div>';
 var edges=[0,1000,2000,3000,4000,5000,6000,1e9],b13=[],b131=[];for(var i=0;i<7;i++){b13.push(r13.filter(function(r){return r.km!=null&&r.km>=edges[i]&&r.km<edges[i+1]}).length);b131.push(r131.filter(function(r){return r.km!=null&&r.km>=edges[i]&&r.km<edges[i+1]}).length)}
 var lb=['0','1','2','3','4','5','6+'];h+='<h2>Как распределён пробег за октябрь</h2><div class="card"><b>С водителем</b> <small class="m">число машин по тысячам км</small>'+chart(b13,b13.map(function(){return null}),lb)+'</div><div class="card"><b>Самовождение</b>'+chart(b131,b131.map(function(){return null}),lb)+'</div>';
 h+='<div class="card w1"><b>Осторожно с выводами.</b> Пробег взят за октябрь 2026, а не за последние недели; нет данных о стоимости аренды, ремонте и реальной занятости по часам. Ежедневный выход почти всех пикапов в сводке (около 196 из 195+61 каждый день, включая выходные) не говорит о том, что они работают: поэтому решение здесь - по пробегу. Перед сокращением проверьте пробег за последние 2–3 месяца.</div>';
 return h+(S.veh?vcard(S.veh):'')}
/* ---------- оболочка ---------- */
function body(){if(S.tab=='ov')return S.dep?depV():ov();if(S.tab=='hm')return S.dep?depV():S.type?tyV():heat();if(S.tab=='ty')return S.type?tyV():tyL();if(S.tab=='pk')return pk();return more()}
function draw(ctx){if(ctx)CTX=ctx;if(!X.on||!CTX||!CTX.DATA)return;root=$('#xv');if(!root)return;var d=D(),y=window.scrollY,th=root.getAttribute('data-t')||'l';
 var nav=[['ov','◉','Обзор'],['hm','▦','По датам'],['ty','☰','Типы'],['pk','⛟','Пикапы'],['mo','⋯','Ещё']];
 root.innerHTML='<div class="w"><div class="top"><h1>Выход ТС</h1><small>'+esc(fmtD(d.date))+(d.upd?' · '+esc(String(d.upd).slice(11)||d.upd):'')+(CTX.cur?' · архив':'')+'</small><span class="sp"></span><button class="ib" data-act="theme">'+(th=='d'?'☀':'☾')+'</button><button class="ib" data-act="classic">Обычный вид</button></div>'+body()+'</div><div class="nv">'+nav.map(function(n){return'<button data-tab="'+n[0]+'" class="'+(S.tab==n[0]?'on':'')+'"><i>'+n[1]+'</i>'+n[2]+'</button>'}).join('')+'</div>';
 window.scrollTo(0,y);doSearch()}
function go(fn){fn();draw();window.scrollTo(0,0)}
function onClick(e){var t=e.target.closest('button');if(!t||!root||!root.contains(t))return;var a=t.dataset;
 if(a.tab){go(function(){S.tab=a.tab;S.dep=S.type=S.veh=null;S.disp=S.ak=null});return}
 if(a.dep){go(function(){S.dep=a.dep;S.type=null;S.veh=null});return}
 if(a.type){go(function(){S.type=a.type;S.dep=null;S.veh=null;if(S.tab=='ov')S.tab='ty'});return}
 if(a.veh!==undefined){S.veh=a.veh;S.q='';draw();var c=$('#xv .vc');if(c)c.scrollIntoView({block:'nearest'});return}
 if(a.seg){S.seg=a.seg;draw();return}if(a.win){S.win=+a.win;draw();return}if(a.hm){S.hm=a.hm;draw();return}if(a.tw){S.tw=+a.tw;draw();return}if(a.norm){S.norm=+a.norm;draw();return}
 if(a.more){go(function(){S.more=a.more;S.disp=S.ak=null});return}if(a.disp!==undefined){go(function(){S.disp=a.disp});return}if(a.ak!==undefined){go(function(){S.ak=a.ak});return}
 if(a.act){var k=a.act;if(k=='cv'){S.veh=null;draw()}else if(k=='ov0'){go(function(){S.dep=null;S.veh=null})}else if(k=='ty0'){go(function(){S.type=null;S.veh=null})}else if(k=='dp0'){go(function(){S.disp=null;S.veh=null})}else if(k=='ak0'){go(function(){S.ak=null})}
  else if(k=='theme'){var n=root.getAttribute('data-t')=='d'?'l':'d';root.setAttribute('data-t',n);try{localStorage.setItem('xvt',n)}catch(_){}draw()}else if(k=='classic')X.disable()}}
function onInput(e){if(e.target&&e.target.id=='xq'){S.q=e.target.value;doSearch()}}
function onKey(e){if(!X.on||e.key!=='Escape')return;if(S.veh){S.veh=null}else if(S.dep){S.dep=null}else if(S.type){S.type=null}else return;draw()}
function boot(){if(booted)return;booted=true;root=document.createElement('div');root.id='xv';var th='l';try{th=localStorage.getItem('xvt')||(matchMedia('(prefers-color-scheme:dark)').matches?'d':'l')}catch(_){}root.setAttribute('data-t',th);document.body.appendChild(root);
 root.addEventListener('click',onClick);root.addEventListener('input',onInput);document.addEventListener('keydown',onKey)}
X.enable=function(){boot();X.on=true;document.body.classList.add('xv-on');try{localStorage.setItem('xv','1')}catch(_){}
 get('history.json').then(function(h){HIST=h;draw()}).catch(function(){});get('repair.json').then(function(h){REP=h;draw()}).catch(function(){});get('prod.json').then(function(h){PRD=h;draw()}).catch(function(){});get('pickups.json').then(function(h){PKP=h;draw()}).catch(function(){});
 if(window.__xvCtx)draw(window.__xvCtx())};
X.disable=function(){X.on=false;document.body.classList.remove('xv-on');try{localStorage.setItem('xv','0')}catch(_){}window.scrollTo(0,0)};
X.draw=draw;
})();
