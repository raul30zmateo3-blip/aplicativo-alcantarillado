{
// La página no se puede abrir dentro de otra web (evita que alguien la disfrace para robar toques o contraseñas).
if(top!==self){document.body.textContent='Abre el aplicativo directamente en su propia página.';throw new Error('marco no permitido')}
const $=s=>document.getElementById(s);
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const norm=s=>String(s||'').toUpperCase().normalize('NFD').replace(/[̀-ͯ]/g,'').replace(/´|`|'/g,'Q').replace(/\d+/g,d=>String(+d)).replace(/[^A-Z0-9Q]/g,'');
// Lotes: punto, guion y espacio valen lo mismo, pero entre dos números se conserva la separación (CP4-62 no es CP46-2). Igual que Norm en aplicar_domiciliarias.ps1.
const normL=s=>String(s??'').toUpperCase().replace(/[´`'’′]/g,'Q').normalize('NFD').replace(/\p{Mn}/gu,'').replace(/[0-9]+/g,d=>d.replace(/^0+(?=.)/,'')).replace(/([0-9])[^A-Z0-9]+(?=[0-9])/g,'$1_').replace(/[^A-Z0-9_]/g,'');
// Un lote puede tener dos conexiones en tramos distintos: la clave lleva el tramo.
const claveDom=(l,i,f)=>normL(l)+'|'+normL(i)+'|'+normL(f);
const claveR=r=>r.objeto==='dom'?claveDom(r.nombre,r.ini,r.fin):norm(r.nombre);
const today=()=>{const d=new Date();return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0')};
const toast=m=>{const t=$('toast');t.textContent=m;t.classList.add('on');clearTimeout(toast.h);toast.h=setTimeout(()=>t.classList.remove('on'),2800)};
const tag=e=>`<span class="tag ${['PROYECTADA','REHABILITADA','ADICIONAL'].includes(e)?e:'otro'}">${esc(e||'—')}</span>`;
const hora=ms=>{const f=new Date(ms);return f.toLocaleDateString('es-PE',{day:'2-digit',month:'short'})+' '+f.toLocaleTimeString('es-PE',{hour:'2-digit',minute:'2-digit'})};
const CFG={url:'https://fpslvntrmgbllbpkulfz.supabase.co',key:'sb_publishable_KdsaVx_3kpfaYLtwSvOJKA_BG71fOLT'};
async function rpc(fn,args,ms=15000){
 const ac=new AbortController(),h=setTimeout(()=>ac.abort(),ms);let r,t;
 try{r=await fetch(CFG.url+'/rest/v1/rpc/'+fn,{method:'POST',signal:ac.signal,headers:{apikey:CFG.key,...(CFG.key.startsWith('sb_')?{}:{Authorization:'Bearer '+CFG.key}),'Content-Type':'application/json'},body:JSON.stringify(args)});t=await r.text()}
 catch(e){throw new Error('no hay señal')}finally{clearTimeout(h)}
 if(!r.ok){let m=t;try{m=JSON.parse(t).message||t}catch(e){}const er=new Error(m);er.rechazo=r.status>=400&&r.status<500&&r.status!==408&&r.status!==429;er.codigo=/sesion vencida/i.test(m);throw er}
 return t?JSON.parse(t):null}
// --- memoria del celular (IndexedDB): "kv" = catálogo y última cola vista; "salida" = registros por enviar ---
const MEM=(()=>{let p;
 const abrir=()=>p||(p=new Promise((ok,no)=>{const r=indexedDB.open('alcantarillado',1);r.onupgradeneeded=()=>{r.result.createObjectStore('kv');r.result.createObjectStore('salida',{keyPath:'uid'})};r.onsuccess=()=>ok(r.result);r.onerror=()=>no(r.error)}).catch(e=>{p=null;throw e}));
 const op=async(st,modo,f)=>{const d=await abrir();return new Promise((ok,no)=>{const t=d.transaction(st,modo),q=f(t.objectStore(st));t.oncomplete=()=>ok(q.result);t.onerror=t.onabort=()=>no(t.error||new Error('memoria del celular llena'))})};
 return{get:k=>op('kv','readonly',s=>s.get(k)).catch(()=>null),set:(k,v)=>op('kv','readwrite',s=>s.put(v,k)).catch(()=>null),limpiar:()=>op('kv','readwrite',s=>s.clear()).catch(()=>null),
  salida:()=>op('salida','readonly',s=>s.getAll()),poner:x=>op('salida','readwrite',s=>s.put(x)),sacar:u=>op('salida','readwrite',s=>s.delete(u))}})();
const LS={get:k=>{try{return localStorage.getItem(k)}catch(e){return null}},set:(k,v)=>{try{localStorage.setItem(k,v)}catch(e){}}};
// Sesión: la contraseña nunca se guarda en el celular, solo un pase que vence a los 30 días sin uso.
let ses=null;try{ses=JSON.parse(LS.get('alc_sesion'))}catch(e){}
let codigo=ses?.token||'',me=ses?.nombre||'';
const ponerSesion=x=>{ses=x;codigo=x?.token||'';me=x?.nombre||'';if(x)LS.set('alc_sesion',JSON.stringify(x));else try{localStorage.removeItem('alc_sesion')}catch(e){}};
const jefe=()=>ses?.rol==='responsable';
// En un celular compartido, los registros por enviar de otra persona ni se muestran ni se envían con tu nombre.
const mio=it=>!it.usuario||it.usuario===ses?.usuario;
let CAT=null,SCH={},FL={},tramos=[],buzones=[],doms=[],tipo='tramo',cur=null,edits={},hist=[],rows=[],db=null;
let servidor=[],salida=[],recientes=[],enLinea=null,catNuevo=false,catCargando=false;
const fkey=x=>x.h+'|'+x.c;
function flat(S){const o=[];S.forEach((s,si)=>s[1].forEach((b,bi)=>b[1].forEach(x=>o.push({...x,sec:s[0],blk:b[0]}))));return o}
const SIN='Guardado en el celular, se enviará al volver la señal: ';
const quien=a=>a&&a===me?'tú':(a||'Alguien');
// --- catálogo ---
async function cargarCatalogo(){
 if(catCargando)return;catCargando=true;
 if(!CAT)$('load').textContent='Cargando catálogo…';
 try{const c=await rpc('app_catalogo',{p_token:codigo},90000);if(!c){if(!CAT)$('load').textContent='El catálogo aún no se ha subido desde la PC.';return}
  catNuevo=true;usarCatalogo(c);await MEM.set('catalogo',c);revisarListo()}
 catch(e){if(CAT)textoCatalogo();else $('load').textContent='No se pudo cargar el catálogo: '+e.message+'. Conéctate a internet una vez para guardarlo en este celular.'}
 finally{catCargando=false}
}
function textoCatalogo(){$('load').textContent=(catNuevo?'Catálogo del Excel al ':'Catálogo guardado en el celular, del Excel al ')+CAT.fecha+' · '+CAT.t.length+' tramos · '+CAT.b.length+' buzones'+(CAT.dom?' · '+CAT.dom.l.length+' domiciliarias (al '+CAT.dom.fecha+')':'')}
const lista=t=>t==='tramo'?tramos:t==='buzon'?buzones:doms;
function usarCatalogo(c){CAT=c;
 CAT.cuad=(c.cuad||[]).filter(r=>String(r[0]).toUpperCase()!=='CUADRANTE');
 SCH=CAT.schema;FL={tramo:flat(SCH.tramo),buzon:flat(SCH.buzon)};
 tramos=CAT.t.map(r=>({n:r[0],c:r[1],e:r[2],v:r[3],k:norm(r[0]),parts:String(r[0]).split(/\s+al\s+/i).map(norm)}));
 buzones=CAT.b.map(r=>({n:r[0],c:r[1],e:r[2],v:r[3],k:norm(r[0])}));
 $('ncot').hidden=iT('CS 1')<0;usarDom();textoCatalogo();const bc=$('bc').value;
 $('bc').innerHTML='<option value="">—</option>'+[...new Set((CAT.cuad||[]).map(c=>String(c[0])))].map(c=>`<option>${esc(c)}</option>`).join('');$('bc').value=bc;
 nuevosLocales();if(cur){const k=cur.k;const n=lista(tipo).find(x=>x.k===k);if(n&&!Object.keys(edits).length)elegir(n)}
}
// lotes del Excel de domiciliarias; si la PC aún no los subió, la opción no aparece
function usarDom(){const D=CAT.dom;for(const g of ['tipo','ntipo'])$(g).querySelector('[data-v=dom]').hidden=!D;
 if(!D){doms=[];return}
 SCH.dom=D.schema.dom;FL.dom=flat(SCH.dom);
 doms=D.l.map(r=>({n:r[0],c:r[1],calle:r[2],ini:r[3],fin:r[4],fr:r[5],se:r[6],v:r[7],lk:normL(r[0]),k:claveDom(r[0],r[3],r[4])}));
 const dc=$('dc').value,cs=[...new Set([...doms.map(x=>String(x.c)),...(CAT.cuad||[]).map(c=>String(c[0]))])].filter(Boolean).sort((a,b)=>a.localeCompare(b,'es',{numeric:true}));
 $('dc').innerHTML='<option value="">—</option>'+cs.map(c=>`<option>${esc(c)}</option>`).join('');$('dc').value=dc;
 $('dlc').innerHTML=[...new Set(doms.map(x=>String(x.calle).trim()))].sort().map(c=>`<option value="${esc(c)}">`).join('')}
const repetido=x=>doms.some(y=>y!==x&&y.lk===x.lk);
function nuevosLocales(){if(!CAT)return;
 const sigue=x=>!x.nuevo||rows.some(r=>claveR(r)===x.k);tramos=tramos.filter(sigue);buzones=buzones.filter(sigue);doms=doms.filter(sigue);
 const vv=(t,m)=>FL[t].map(x=>x.c in m&&m[x.c]!==''&&m[x.c]!==undefined?m[x.c]:null);
 for(const r of rows){if(r.tipo==='nuevo_buzon'&&!r.aplicado&&!buzones.some(b=>b.k===norm(r.nombre)))buzones.push({n:r.nombre,c:r.cuadrante,e:r.estadoRed,v:vv('buzon',{'ESTADO DE BUZON':r.estadoRed,'CUADRANTE':r.cuadrante,'COTA TAPA':r.cotaTapa,'COTA FONDO':r.cotaFondo,'OBSERVACION':r.obs}),k:norm(r.nombre),nuevo:1});
  if(r.tipo==='dom_nuevo'&&!r.aplicado&&FL.dom&&!doms.some(d=>d.k===claveR(r)))doms.push({n:r.nombre,c:r.cuadrante,calle:r.calle,ini:r.ini,fin:r.fin,fr:r.frente,se:r.sector,v:vv('dom',{'C.RED':r.cred,'C.CONEXION':r.cconexion,'TIPO DE CONEXIÓN':r.tipoConexion}),lk:normL(r.nombre),k:claveR(r),nuevo:1});
  if(r.tipo==='nuevo_tramo'&&!r.aplicado&&!tramos.some(t=>t.k===norm(r.nombre)))tramos.push({n:r.nombre,c:'',e:r.estadoRed,v:vv('tramo',{'ESTADO TRAMO':r.estadoRed,'LH':r.lh}),k:norm(r.nombre),parts:[norm(r.ini),norm(r.fin)],nuevo:1});}
 $('dlb').innerHTML=buzones.map(b=>`<option value="${esc(b.n)}">`).join('');}
// --- búsqueda ---
function buscarDom(q){const k=normL(q),p=norm(q);if(!k)return[];
 return doms.map(x=>{let s=0;if(x.lk===k)s=100;else if(x.lk.startsWith(k))s=70;else if(x.lk.includes(k))s=60;else if(p.length>2&&norm(x.n).includes(p))s=50;else if(normL(x.ini)===k||normL(x.fin)===k)s=40;else if(p.length>2&&norm(x.calle).includes(p))s=30;return[s,x]})
  .filter(a=>a[0]).sort((a,b)=>b[0]-a[0]||a[1].n.localeCompare(b[1].n,'es',{numeric:true})).slice(0,30).map(a=>a[1])}
function buscar(q){if(tipo==='dom')return buscarDom(q);const list=tipo==='tramo'?tramos:buzones;const k=norm(q);if(!k)return[];
 const toks=(q.match(/[A-Za-z]*\s*-?\s*\d+[A-Za-z]?/g)||[]).map(norm).filter(Boolean);
 return list.map(x=>{let s=0;if(x.k===k)s=100;else if(x.k.includes(k))s=60-x.k.length/10;
  else if(tipo==='tramo'&&toks.length){const h=toks.filter(t=>x.parts.some(p=>p===t||p.endsWith(t)));s=h.length*25}
  else if(toks.some(t=>x.k===t||x.k.endsWith(t)))s=30;return[s,x]}).filter(a=>a[0]>0).sort((a,b)=>b[0]-a[0]).slice(0,8).map(a=>a[1])}
let resL=[];
$('q').oninput=()=>{resL=buscar($('q').value);$('res').innerHTML=resL.map((x,i)=>`<li><button data-i="${i}"><span><b>${esc(x.n)}</b> <span class="meta">${x.c?'C-'+esc(x.c):''}${tipo==='dom'?' · '+esc(x.ini)+' a '+esc(x.fin)+' · '+esc(x.calle):''}${x.nuevo?' · nuevo':''}</span></span>${tipo==='dom'?'':tag(x.e)}</button></li>`).join('')};
$('q').onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();if(resL[0])elegir(resL[0])}};
$('res').onclick=e=>{const b=e.target.closest('button');if(b)elegir(resL[+b.dataset.i])};
$('tipo').onclick=e=>{const b=e.target.closest('button');if(!b)return;if(Object.keys(edits).length&&$('tipo').dataset.c!=='1'){$('tipo').dataset.c='1';toast('Tienes cambios sin guardar. Toca otra vez para descartarlos.');return}$('tipo').dataset.c='';ponerTipo(b.dataset.v);cerrar();$('q').value='';$('res').innerHTML=''};
function ponerTipo(t){tipo=t;setSeg($('tipo'),t);$('ql').textContent=t==='dom'?'Buscar lote':'Buscar tramo o buzón';$('q').placeholder=t==='dom'?'Lote, buzón o calle (ej. C84-J-04)':'Nombre o número de buzón (ej. 2622)'}
function setSeg(el,v){for(const b of el.children)b.setAttribute('aria-pressed',b.dataset.v===v)}
function cerrar(){cur=null;cal=null;edits={};hist=[];$('sel').hidden=true;$('ficha').innerHTML='';$('bar').hidden=true;$('warn').textContent=''}
// --- longitud inclinada, igual que el Excel: LI² = LH² + (CS 1 − CLL 2)² ---
const numero=v=>{const t=String(v??'').trim().replace(',','.');return /^\d+(\.\d+)?$/.test(t)?+t:null};
const mismo=(a,b)=>Math.abs((numero(a)||0)-(numero(b)||0))<1e-6;
const iT=c=>FL.tramo?FL.tramo.findIndex(x=>x.h==='TOPOGRAFIA'&&x.c===c):-1;
const COTAS=['CS 1','CLL 2'],esCota=x=>x.h==='TOPOGRAFIA'&&COTAS.includes(x.c);
// Cota de fondo del buzón: la que está en la cola sin aplicar o, si no hay, la del Excel.
function cotaFondo(nombre,soloExcel,col='COTA FONDO'){const k=norm(nombre);if(!k||!FL.buzon)return'';
 if(!soloExcel)for(const r of rows)if(!r.aplicado&&r.tipo==='cambios'&&r.objeto==='buzon'&&norm(r.nombre)===k){const c=(r.cambios||[]).find(c=>c.c===col);if(c&&numero(c.v))return String(c.v)}
 const b=buzones.find(b=>b.k===k),v=b?b.v[FL.buzon.findIndex(x=>x.c===col)]:null;return numero(v)?String(v):''}
const buzonDeCota=c=>String(cur.n).split(/\s+al\s+/i)[COTAS.indexOf(c)]||'';
// La cota de salida o llegada es la del fondo, salvo que el Excel ya tenga otra escrita.
function cotaBase(c){const i=iT(c),ev=i>=0?valExcel(i):null,b=buzonDeCota(c);return numero(ev)&&!mismo(ev,cotaFondo(b,true))?String(ev):cotaFondo(b)||(numero(ev)?String(ev):'')}
// src dice qué escribió la persona: 'lh' calcula la inclinada y 'li' calcula la horizontal.
function calcular(src,lh,li,s,l){const a=numero(s),b=numero(l),x=numero(src==='li'?li:lh);
 if(!a||!b)return{txt:'Falta '+(!a&&!b?'la cota de salida y la de llegada':!a?'la cota de salida':'la cota de llegada')+' para calcular.'};
 if(!x)return{txt:'Escribe la LH o la inclinada para calcular la otra.'};
 const d=a-b;if(src==='li'&&x<=Math.abs(d))return{txt:'No se puede calcular: la inclinada tiene que ser mayor que el desnivel ('+Math.abs(d).toFixed(3)+' m).'};
 const h=src==='li'?Math.sqrt(x*x-d*d):x,raro=[a,b].some(c=>c<3800||c>4800)||Math.abs(d)>h*.5;
 return{lh:h.toFixed(3),li:Math.sqrt(h*h+d*d).toFixed(3),txt:'Desnivel '+d.toFixed(3)+' m · pendiente '+(d/h*1000).toFixed(2)+' por mil.'+(raro?' Revisa las cotas: se ven raras.':d<0?' La llegada está más alta que la salida.':'')}}
const campoLI=(id,v)=>`<label for="${id}I">Longitud inclinada, LI (m)</label><input id="${id}I" inputmode="decimal" maxlength="20" value="${esc(v)}"><div class="calc" id="${id}R" role="status"></div>`;
// en la ficha del tramo; "vivo" es lo que se está escribiendo en este momento
let cal=null;
function verCal(vivo={}){if(!cal||!$('calI'))return{};const q=enCola();let cola=false;
 const val=(c,base)=>{const i=iT(c);if(i in vivo)return vivo[i];if(i in edits)return edits[i];const e=i>=0&&q[fkey(FL.tramo[i])];if(e){cola=true;return e.v}return base()};
 const c=calcular(cal.src,val('LH',()=>valExcel(iT('LH'))),cal.i,val('CS 1',()=>cotaBase('CS 1')),val('CLL 2',()=>cotaBase('CLL 2')));
 if(cal.src==='lh'){cal.i=c.li||'';$('calI').value=cal.i}
 $('calR').textContent=c.txt+(cola?' Se usó lo que está en la cola.':'');verSuelo(c.li,vivo);return c}
// --- terreno: excavación = LI − 1.60 = rocoso + normal. Al escribir una de las dos, la otra sale por diferencia.
const iS=c=>FL.tramo?FL.tramo.findIndex(x=>x.h==='MECANICA DE SUELOS'&&x.c===c):-1;
const CAMA={ROCOSO:'0.15',NORMAL:'0.10',AMBOS:'0.125'};
// La PC llena en el Excel la excavación, la cama y las alturas; de aquí solo van el terreno y los metros en rocoso.
// Altura de excavación = altura de topografía (promedio de tapa menos cota del tramo, en los dos buzones) + cama. Redondea hacia arriba a 3 decimales, como el Excel.
function altura(s,l,ter,soloExcel){const[b1,b2]=COTAS.map(buzonDeCota),t1=numero(cotaFondo(b1,soloExcel,'COTA TAPA')),t2=numero(cotaFondo(b2,soloExcel,'COTA TAPA')),a=numero(s),b=numero(l);
 if(!t1||!t2)return{falta:'la cota tapa de '+[!t1&&b1,!t2&&b2].filter(Boolean).join(' y ')};
 if(!a||!b)return{falta:'la cota de salida o de llegada'};
 const h=(t1-a+t2-b)/2;return{h,he:Math.ceil(+((h+ +CAMA[ter])*1000).toFixed(3))/1000}}
function textoAltura(val,ter){const iA=iS('ALTURA');if(iA<0||!CAMA[ter])return'';
 const cot=c=>{const i=iT(c),v=val(i);return i in edits||i in cal.vivo||enCola()[fkey(FL.tramo[i])]?v:cotaBase(c)};
 const x=altura(cot('CS 1'),cot('CLL 2'),ter),ex=numero(valExcel(iA)),te=valExcel(iS('TERRENO')),b=ex&&CAMA[te]?altura(valExcel(iT('CS 1')),valExcel(iT('CLL 2')),te,true):{};
 const c=x.falta?'Falta '+x.falta+' para calcular la altura de excavación.':'Altura de excavación: '+x.he.toFixed(3)+' m (topografía '+x.h.toFixed(3)+' + cama '+CAMA[ter]+').'+(x.h<=0?' Revisa las cotas.':'');
 // una altura distinta a la fórmula fue escrita a mano: el programa de la PC la respeta
 return' '+c+(b.he&&Math.abs(b.he-ex)>.002?' En el Excel está '+ex+' m, escrita a mano, y se conserva.':'')}
function verSuelo(li,vivo={}){const iT1=iS('TERRENO'),iR=iS('LONG EXCA 1');if(iT1<0||iR<0||!$('sueN'))return;
 const q=enCola(),val=i=>i in vivo?vivo[i]:i in edits?edits[i]:q[fkey(FL.tramo[i])]?.v??valExcel(i)??'';
 const ter=val(iT1),amb=ter==='AMBOS',tot=numero(li)?numero(li)-1.6:null;
 const hayR=iR in vivo||iR in edits||q[fkey(FL.tramo[iR])]||valExcel(iT1)==='AMBOS',roc=amb&&hayR?String(val(iR)).trim():'',nr=numero(roc),mal=roc!==''&&!nr;
 $('w'+iR).hidden=$('wsueN').hidden=!amb;
 let t='',err='';
 if(!CAMA[ter])t=ter?'Terreno del Excel: '+ter+'. Revísalo.':'Elige el terreno para calcular la excavación y la cama.';
 else if(tot===null)t=err='Completa la LH y las cotas en Topografía para calcular la excavación.';
 else if(tot<=0)t=err='La longitud inclinada tiene que ser mayor que 1.60 m.';
 else{t='Excavación total: '+tot.toFixed(3)+' m (inclinada − 1.60). ';
  if(amb&&!vivo.n){if(mal)err='Escribe solo números en la excavación.';else if(!nr)err='Escribe los metros en rocoso o en normal; el otro sale solo.';else if(nr>=tot-5e-4)err='Cada terreno tiene que ser menor que la excavación total.'}
  t+=err||'Cama de arena: '+CAMA[ter]+' m.'}
 cal.vivo=vivo;if(!err)t+=textoAltura(val,ter);
 if(!('n'in vivo))$('sueN').value=nr&&tot&&nr<tot?(tot-nr).toFixed(3):'';
 $('sueR').textContent=t;cal.sue={err,tot,ter,iT1,iR}}
// metros en normal -> metros en rocoso
function rocosoDe(n){const x=numero(n);if(!x||!cal.sue.tot)return n.trim()&&!x?'?':'';const d=cal.sue.tot-x;return d>=5e-4?d.toFixed(3):String(cal.sue.tot.toFixed(3))}
// en el tramo nuevo
$('ncal').innerHTML=`<div class="two" id="ncot"><div><label for="nueS">Cota de salida</label><input id="nueS" inputmode="decimal" maxlength="20"></div><div><label for="nueL">Cota de llegada</label><input id="nueL" inputmode="decimal" maxlength="20"></div></div>`+campoLI('nue','');
let nsrc='lh';
function verNuevo(){const c=calcular(nsrc,$('tl').value,$('nueI').value,$('nueS').value,$('nueL').value);if(nsrc==='li')$('tl').value=c.lh||'';else $('nueI').value=c.li||'';$('nueR').textContent=c.txt}
$('tl').oninput=()=>{nsrc='lh';verNuevo()};
$('nueI').oninput=()=>{if($('nueI').value.trim()){nsrc='li';verNuevo()}else{nsrc='lh';$('nueR').textContent=''}};
// la cota de fondo del buzón se propone sola; si la persona la cambia, se respeta hasta que elija otro buzón
$('nueS').oninput=$('nueL').oninput=verNuevo;
$('ti').onchange=()=>{$('nueS').value=cotaFondo($('ti').value);verNuevo()};
$('tf').onchange=()=>{$('nueL').value=cotaFondo($('tf').value);verNuevo()};
// --- ficha ---
function elegir(x){cerrar();cur=x;if(tipo==='tramo')cal={i:'',src:'lh'};$('res').innerHTML='';$('q').value=x.n;$('sel').hidden=false;$('sn').textContent=x.n;
 $('sm').innerHTML=`${tipo==='dom'?esc(x.ini)+' a '+esc(x.fin)+'<br>'+esc(x.calle)+' ·':tag(x.e)}${x.c?' Cuadrante '+esc(x.c):''}${tipo==='dom'&&repetido(x)?'<br><b>Este lote tiene más de una conexión. Revisa que el tramo sea el correcto.</b>':''}${x.nuevo?' · aún no está en el Excel (va en la cola)':''}`;
 pintarFicha();$('bar').hidden=false;estadoBar()}
const esCambio=r=>r.tipo==='cambios'||r.tipo==='dom_cambios';
function enCola(){if(!cur)return{};const m={};for(const r of rows)if(!r.aplicado&&esCambio(r)&&r.objeto===tipo&&claveR(r)===cur.k)for(const c of r.cambios||[]){m[c.h+'|'+c.c]={v:c.v,autor:r.autor,creado:r.creado}}return m}
function valExcel(i){const x=FL[tipo][i],k=fkey(x);let v=cur.v[i];for(const r of rows){if(r.aplicado&&esCambio(r)&&r.objeto===tipo&&claveR(r)===cur.k&&(r.escritos||[]).includes(k)){const c=(r.cambios||[]).find(c=>fkey(c)===k);if(c){v=c.v;break}}}return v===undefined?null:v}
function pintarFicha(){
 const S=SCH[tipo],F=FL[tipo],q=enCola();let i=0;
 const pend=Object.keys(q).length;$('pq').textContent=pend?pend+' campo(s) de '+(tipo==='dom'?'esta domiciliaria':'este '+tipo)+' ya están en la cola sin pasar al Excel (se marcan abajo).':'';
 $('ficha').innerHTML=S.map((s,si)=>{let nc=0;const blks=s[1].map(b=>`<div class="blk"><h3>${esc(b[0])}</h3>${b[1].map(()=>{const x=F[i],idx=i++;const ev=valExcel(idx);if(ev!==null&&ev!=='')nc++;return campo(x,idx,ev,q[fkey(x)])}).join('')}</div>`).join('');
  return`<details class="sec" ${si===0?'open':''}><summary>${esc(s[0])}<span class="cnt" data-s="${si}">${nc} con dato</span></summary>${blks}</details>`}).join('');
 verCal();
}
function campo(x,i,ev,q){id='f'+i,co=tipo==='tramo'&&esCota(x),ba=co?cotaBase(x.c):'',fo=co?cotaFondo(buzonDeCota(x.c)):'',ex=co?(!fo?'el buzón no tiene cota de fondo':mismo(ba,fo)?'igual al fondo del buzón':'fondo del buzón: '+esc(fo)):ev!==null&&ev!==''?'Excel: '+esc(ev):'vacío en Excel',v=i in edits?edits[i]:co?ba:tipo==='tramo'&&i===iS('LONG EXCA 1')&&iS('TERRENO')>=0&&valExcel(iS('TERRENO'))!=='AMBOS'?'':ev;
 const qq=q?`<div class="q">En cola: ${esc(q.v)} (${esc(quien(q.autor))}, ${esc(hora(q.creado))})</div>`:'';
 let inp;
 if(tipo==='tramo'&&i===iS('ALTURA'))return''; // se muestra con el cálculo del terreno
 if(x.fijo&&ev!==null&&ev!=='')return`<div class="fl" id="w${i}"><label>${esc(x.l)}<span class="ex">viene del Excel</span></label><div>${esc(ev)}</div></div>`;
 if(x.t==='st')inp=`<div class="seg st" id="${id}" data-i="${i}">${x.o.map(o=>`<button type="button" data-v="${esc(o)}" aria-pressed="${v===o}">${esc(o==='SIN APROBAR'?'Sin aprobar':o==='NO APLICA'?'No aplica':o[0]+o.slice(1).toLowerCase())}</button>`).join('')}</div>`;
 else if(x.t==='sel'||x.c==='CUADRANTE'){const o=x.c==='CUADRANTE'?[...new Set((CAT.cuad||[]).map(c=>String(c[0])))]:[...x.o];if(v!==null&&v!==''&&!o.includes(String(v)))o.unshift(String(v));inp=`<select id="${id}" data-i="${i}"><option value=""></option>${o.map(z=>`<option ${String(v)===z?'selected':''}>${esc(z)}</option>`).join('')}</select>`}
 else inp=`<input id="${id}" data-i="${i}" ${x.t==='date'?'type="date"':x.t==='month'?'type="month"':x.t==='num'?'inputmode="decimal"':''} maxlength="500" value="${esc(v??'')}">`;
 return`<div class="fl${i in edits?' chg':''}" id="w${i}"><label for="${id}">${esc(x.l)}<span class="ex">${ex}</span></label>${inp}${qq}</div>${cal&&i===(iT('CLL 2')<0?iT('LH'):iT('CLL 2'))?'<div class="fl">'+campoLI('cal',cal.i)+'</div>':''}${cal&&iS('TERRENO')>=0&&i===iS('LONG EXCA 1')?'<div class="fl" id="wsueN"><label for="sueN">Excavación en normal (m)</label><input id="sueN" inputmode="decimal" maxlength="20"></div><div class="calc" id="sueR" role="status"></div>':''}`}
// Una fecha igual al día del catálogo suele ser TODAY() del Excel: se envía la fecha del registro, porque sin señal puede llegar otro día.
function diaCatalogo(){const m=/^(\d\d)\/(\d\d)\/(\d{4})/.exec((tipo==='dom'?CAT.dom.fecha:CAT.fecha)||'');return m?m[3]+'-'+m[2]+'-'+m[1]:'-'}
function setEdit(i,v){const F=FL[tipo],x=F[i];const ev=valExcel(i);hist.push([i,i in edits?edits[i]:undefined]);
 if(v===''||v===null){if(ev===null||ev==='')delete edits[i];else edits[i]=''}else if(String(v)===String(ev??''))delete edits[i];else edits[i]=v;
 $('w'+i).classList.toggle('chg',i in edits);
 if(x.t==='st'&&v==='APROBADO'&&x.d){const j=F.findIndex(y=>y.h===x.h&&y.c===x.d);if(j>=0&&!(j in edits)&&(valExcel(j)===null||valExcel(j)===''||valExcel(j)===diaCatalogo())){edits[j]=today();hist.push([j,undefined]);const el=$('f'+j);if(el)el.value=today();$('w'+j).classList.add('chg')}}
 estadoBar()}
$('ficha').addEventListener('click',e=>{const b=e.target.closest('.seg.st button');if(!b)return;const g=b.parentElement,i=+g.dataset.i;const v=b.getAttribute('aria-pressed')==='true'?'':b.dataset.v;if(tipo==='tramo'&&i===iS('TERRENO')){ponerTerreno(g,i,v);return}setSeg(g,v);setEdit(i,v)});
// Cambiar de terreno: los metros en rocoso solo valen cuando hay los dos. Tocar otra vez el elegido deshace el cambio.
function ponerTerreno(g,i,v){const iR=iS('LONG EXCA 1');if(!v)v=valExcel(i)??'';setSeg(g,v);setEdit(i,v);
 if(v!=='AMBOS'&&iR in edits){hist.push([iR,edits[iR]]);delete edits[iR];$('w'+iR).classList.remove('chg')}
 if(!(iR in edits))$('f'+iR).value=valExcel(i)==='AMBOS'?valExcel(iR)??'':'';
 verCal();estadoBar()}
$('ficha').addEventListener('change',e=>{const el=e.target;if(el.dataset.i===undefined)return;let v=el.value.trim();if(el.inputMode==='decimal')v=v.replace(',','.');setEdit(+el.dataset.i,v)});
// Va después del anterior para calcular con el dato ya registrado.
$('ficha').addEventListener('input',e=>{if(!cal)return;const el=e.target,i=el.dataset.i===undefined?-1:+el.dataset.i,lh=iT('LH');
 if(el.id==='calI'){cal.i=el.value;cal.src=cal.i.trim()?'li':'lh';if(cal.src==='lh'){$('calR').textContent='';return}}
 else if(i===lh)cal.src='lh';else if(i<0||!esCota(FL.tramo[i]))return;
 const c=verCal(i>=0?{[i]:el.value}:{});if(cal.src==='li')$('f'+lh).value=c.lh||(valExcel(lh)??'')});
$('ficha').addEventListener('change',e=>{if(!cal)return;const el=e.target,i=el.dataset.i===undefined?-1:+el.dataset.i,lh=iT('LH');
 if(el.id!=='calI'&&(i<0||(i!==lh&&!esCota(FL.tramo[i]))))return;
 const c=verCal();estadoBar();if(cal.src!=='li')return;
 if(c.lh)setEdit(lh,c.lh);else if(lh in edits){hist.push([lh,edits[lh]]);delete edits[lh];$('w'+lh).classList.remove('chg');estadoBar()}});
// metros en rocoso y en normal: lo que se escribe en uno calcula el otro
$('ficha').addEventListener('input',e=>{if(!cal?.sue)return;const{iR}=cal.sue;
 if(e.target.id==='sueN'){const v=rocosoDe(e.target.value);$('f'+iR).value=v==='?'?'':v;verSuelo($('calI').value,{n:1,[iR]:v})}
 else if(e.target.id==='f'+iR)verSuelo($('calI').value,{[iR]:e.target.value})});
$('ficha').addEventListener('change',e=>{if(!cal?.sue)return;const{iR}=cal.sue;
 if(e.target.id==='sueN'){const v=rocosoDe(e.target.value);if(v==='?'){toast('Escribe solo números en la excavación.');e.target.value=''}setEdit(iR,v==='?'?'':v);$('f'+iR).value=v==='?'?'':v}
 else if(e.target.id!=='f'+iR)return;
 verSuelo($('calI').value);estadoBar()});
$('undo').onclick=()=>{const h=hist.pop();if(!h)return;const[i,old]=h;if(old===undefined)delete edits[i];else edits[i]=old;if(cal&&tipo==='tramo')cal.src='lh';pintarFicha();estadoBar()};
function conflictos(){const q=enCola(),F=FL[tipo];return Object.keys(edits).map(Number).filter(i=>{const c=q[fkey(F[i])];return c&&String(c.v)!==String(edits[i])}).map(i=>F[i].blk+' · '+F[i].l)}
function estadoBar(){const n=Object.keys(edits).length;$('save').disabled=!(n&&db);$('save').textContent=n?'Guardar '+n+' cambio'+(n>1?'s':''):'Sin cambios';
 const w=[];if(!db)w.push('Sin conexión a la base de datos: no se puede guardar.');const c=conflictos();if(c.length)w.push('Otra persona ya puso en la cola un valor distinto para: '+c.join(', ')+'. Se aplicará el primero que llegó; el tuyo quedará como conflicto para revisar.');
 const ap=Object.keys(edits).map(Number).filter(i=>FL[tipo][i].t==='st'&&valExcel(i)==='APROBADO');if(ap.length)w.push('Algunos estados ya están APROBADO en el Excel y no se sobrescriben.');
 const F2=FL[tipo],cot=Object.keys(edits).map(Number).filter(i=>(/^COTA/.test(F2[i].c)||esCota(F2[i]))&&edits[i]!==''&&(+edits[i]<3800||+edits[i]>4800));if(cot.length)w.push('Revisa las cotas: en Cerro de Pasco suelen estar entre 4,300 y 4,450.');
 const num=Object.keys(edits).map(Number).filter(i=>F2[i].t==='num'&&edits[i]!==''),mal=num.filter(i=>!/^-?\d+(\.\d+)?$/.test(edits[i])),alto=num.filter(i=>F2[i].max&&+edits[i]>F2[i].max);
 if(mal.length){w.push('Escribe solo números en: '+mal.map(i=>F2[i].l).join(', ')+'.');$('save').disabled=true}
 if(alto.length)w.push('Valor muy alto, revisa que esté en metros: '+alto.map(i=>F2[i].l).join(', ')+'.');
 if(tipo==='tramo'&&cal?.sue){const{iT1,iR,err}=cal.sue,ex=valExcel(iT1);if(iT1 in edits||iR in edits){if(err){w.push('Terreno: '+err);$('save').disabled=true}else if(ex)w.push('Vas a corregir el terreno que ya está en el Excel ('+String(ex).toLowerCase()+').')}}
 $('warn').textContent=w.join(' ');$('save').dataset.c=''}
$('save').onclick=async()=>{if(!db||!cur)return;const F=FL[tipo];const ks=Object.keys(edits).map(Number);if(!ks.length)return;
 const r={tipo:tipo==='dom'?'dom_cambios':'cambios',objeto:tipo,nombre:cur.n,...(tipo==='dom'?{ini:cur.ini,fin:cur.fin,repetido:repetido(cur)}:{}),cambios:ks.map(i=>({h:F[i].h,c:F[i].c,t:F[i].t,d:F[i].d||'',l:F[i].blk+' · '+F[i].l,v:edits[i],antes:valExcel(i)})),creado:Date.now()};
 $('save').disabled=true;
 try{const n=cur.n,en=await guardar(r);toast(en?'Guardado en la cola: '+n+' ('+ks.length+')':SIN+n+' ('+ks.length+')');edits={};hist=[];if(cal)cal.src='lh';pintarFicha();estadoBar()}catch(err){toast('No se pudo guardar: '+(err.message||err));$('save').disabled=false}};
// --- nuevo ---
$('ntipo').onclick=e=>{const b=e.target.closest('button');if(!b)return;setSeg($('ntipo'),b.dataset.v);$('fb').hidden=b.dataset.v!=='buzon';$('ft').hidden=b.dataset.v!=='tramo';$('fd').hidden=b.dataset.v!=='dom'};
$('fb').onsubmit=async e=>{e.preventDefault();if(!db)return toast('Sin conexión a la base');const d=$('bd').value.trim().toUpperCase(),n=$('bn').value.trim().toUpperCase(),nombre=d+'-'+n;
 if(buzones.some(b=>b.k===norm(nombre))){$('bw').textContent=nombre+' ya existe en el Excel o en la cola.';return}
 const ct=+$('bt').value.replace(',','.'),cf=+$('bf').value.replace(',','.');if(((ct&&(ct<3800||ct>4800))||(cf&&(cf<3800||cf>4800))||(ct&&cf&&(ct-cf>8||ct<cf)))&&$('bw').dataset.ok!==nombre){$('bw').textContent='Las cotas se ven raras (altura '+(ct&&cf?(ct-cf).toFixed(2)+' m':'?')+'). Revísalas o pulsa Guardar otra vez para seguir.';$('bw').dataset.ok=nombre;return}
 try{const en=await guardar({tipo:'nuevo_buzon',objeto:'buzon',nombre,denominacion:d,numero:n,cuadrante:$('bc').value,estadoRed:$('be').value,cotaTapa:$('bt').value.replace(',','.'),cotaFondo:$('bf').value.replace(',','.'),obs:$('bo').value.trim(),creado:Date.now()});$('fb').reset();$('bw').textContent='';toast(en?'Buzón '+nombre+' en cola. Marca sus partidas aprobadas con su fecha.':SIN+nombre);abrirNuevo('buzon',nombre)}catch(err){toast('No se pudo guardar: '+(err.message||err))}};
$('ft').onsubmit=async e=>{e.preventDefault();if(!db)return toast('Sin conexión a la base');const fx=v=>{const b=buzones.find(b=>b.k===norm(v));return b?b.n:v.trim().toUpperCase()};const i=fx($('ti').value),f=fx($('tf').value),nombre=i+' al '+f;
 if(tramos.some(t=>t.k===norm(nombre))){$('tw').textContent=nombre+' ya existe.';return}
 const miss=[i,f].filter(v=>!buzones.some(b=>b.k===norm(v)));
 if(miss.length){$('tw').textContent='Primero agrega como buzón nuevo: '+miss.join(' y ')+'.';return}
 if(nsrc==='li'&&!$('tl').value){$('tw').textContent='Con esa inclinada no se pudo calcular la LH. Completa las cotas o borra la inclinada.';return}
 // cotas distintas a la de fondo: van como corrección del tramo recién creado, porque el Excel pone solo la de fondo
 const cot=iT('CS 1')<0?[]:[['CS 1','nueS',i],['CLL 2','nueL',f]].map(([c,id,b])=>({x:FL.tramo[iT(c)],v:$(id).value.trim().replace(',','.'),fo:cotaFondo(b)}));
 if(cot.some(c=>c.v&&!numero(c.v))){$('tw').textContent='Escribe solo números en las cotas.';return}
 const otras=cot.filter(c=>c.v&&!mismo(c.v,c.fo)),ahora=Date.now();
 try{let en=await guardar({tipo:'nuevo_tramo',objeto:'tramo',nombre,ini:i,fin:f,estadoRed:$('te').value,lh:$('tl').value.replace(',','.'),obs:$('to').value.trim(),creado:ahora});
  if(otras.length)en=await guardar({tipo:'cambios',objeto:'tramo',nombre,cambios:otras.map(({x,v,fo})=>({h:x.h,c:x.c,t:x.t,d:'',l:'Datos generales · '+x.l,v,antes:fo||null})),creado:ahora+1});
  $('ft').reset();nsrc='lh';$('nueR').textContent='';$('tw').textContent='';toast(en?'Tramo '+nombre+' en cola. Marca sus partidas aprobadas con su fecha.':SIN+nombre);abrirNuevo('tramo',nombre)}catch(err){toast('No se pudo guardar: '+(err.message||err))}};
// domiciliaria nueva: el cuadrante propone frente y sector; el tramo propone la condición de la red
const buzonDe=v=>{const b=buzones.find(b=>normL(b.n)===normL(v));return b?b.n:v.trim().toUpperCase()};
$('dc').onchange=()=>{const n={};let m=null;for(const x of doms)if(String(x.c)===$('dc').value){const k=x.fr+'|'+x.se;n[k]=(n[k]||0)+1;if(!m||n[k]>n[m])m=k}const q=(CAT.cuad||[]).find(r=>String(r[0])===$('dc').value);
 const[a,b]=m?m.split('|'):q?[String(q[2]??''),String(q[1]??'').replace(/^S0*/i,'')]:['',''];$('dfr').value=a;$('dse').value=b};
$('di').onchange=$('df').onchange=()=>{const i=normL($('di').value),f=normL($('df').value);if(!i||!f)return;
 const t=tramos.find(t=>{const p=String(t.n).split(/\s+al\s+/i).map(normL);return p.length===2&&((p[0]===i&&p[1]===f)||(p[0]===f&&p[1]===i))});
 const e=t&&{REHABILITADA:'REHABILITADO',PROYECTADA:'PROYECTADO',ADICIONAL:'ADICIONAL'}[t.e];if(e)$('dr').value=e};
$('fd').onsubmit=async e=>{e.preventDefault();if(!db)return toast('Sin conexión a la base');
 const nombre=$('dl').value.trim().toUpperCase().replace(/\s+/g,' '),ini=buzonDe($('di').value),fin=buzonDe($('df').value),k=claveDom(nombre,ini,fin),w=$('dw');
 if(!normL(nombre)){w.textContent='Escribe el lote.';return}
 if(normL(ini)===normL(fin)){w.textContent='El buzón inicial y el final son el mismo.';return}
 const otros=doms.filter(x=>x.lk===normL(nombre));
 if(otros.some(x=>x.k===k||x.k===claveDom(nombre,fin,ini))){w.textContent=nombre+' ya existe con ese tramo. Búscalo en Registrar para llenar su ficha.';return}
 const av=[];if(otros.length)av.push(nombre+' ya existe en el tramo '+otros.map(x=>x.ini+' a '+x.fin).join(' y ')+'. Sigue solo si es una segunda conexión del mismo lote.');
 const miss=[ini,fin].filter(v=>!buzones.some(b=>normL(b.n)===normL(v)));if(miss.length)av.push('No encuentro en el catálogo: '+miss.join(' y ')+'.');
 if(av.length&&w.dataset.ok!==k){w.textContent=av.join(' ')+' Si está bien, pulsa Guardar otra vez.';w.dataset.ok=k;return}
 try{const en=await guardar({tipo:'dom_nuevo',objeto:'dom',nombre,ini,fin,repetido:otros.length>0,cuadrante:$('dc').value,frente:$('dfr').value.trim(),sector:$('dse').value.trim(),calle:$('dca').value.trim().toUpperCase(),cred:$('dr').value,cconexion:$('dx').value,tipoConexion:$('dt').value,creado:Date.now()});
  $('fd').reset();w.textContent='';w.dataset.ok='';toast(en?'Domiciliaria '+nombre+' en cola. Llena ahora su ficha.':SIN+nombre);
  document.querySelector('nav button[data-tab=reg]').click();ponerTipo('dom');const x=doms.find(z=>z.k===k);if(x)elegir(x)}catch(err){toast('No se pudo guardar: '+(err.message||err))}};
function abrirNuevo(t,nombre){document.querySelector('nav button[data-tab=reg]').click();ponerTipo(t);const x=(t==='tramo'?tramos:buzones).find(z=>z.k===norm(nombre));if(x)elegir(x)}
// --- pestañas y cola ---
document.querySelector('nav').onclick=e=>{const b=e.target.closest('button');if(!b)return;for(const x of document.querySelectorAll('nav button'))x.setAttribute('aria-selected',x===b);for(const s of ['reg','nuevo','cola','usuarios'])$(s).hidden=s!==b.dataset.tab;$('uc').hidden=true;$('ucc').textContent='';if(b.dataset.tab==='usuarios')cargarUsuarios()};
function linea(r,del){let t;
 if(esCambio(r))t=(r.objeto==='dom'?`<div class="meta">Domiciliaria · ${esc(r.ini)} a ${esc(r.fin)}</div>`:'')+'<ul class="cl">'+(r.cambios||[]).map(c=>`<li>${esc(c.l)}: <b>${esc(c.v===''?'(borrar)':c.v)}</b></li>`).join('')+'</ul>';
 else if(r.tipo==='nuevo_buzon')t=`<div class="meta">Buzón nuevo · C-${esc(r.cuadrante)} · ${esc(r.estadoRed)}</div>`;
 else if(r.tipo==='dom_nuevo')t=`<div class="meta">Domiciliaria nueva · ${esc(r.ini)} a ${esc(r.fin)} · C-${esc(r.cuadrante)} · ${esc(r.calle)}</div>`;
 else if(r.tipo==='nuevo_tramo')t=`<div class="meta">Tramo nuevo · ${esc(r.estadoRed)}${r.lh?' · LH '+esc(r.lh):''}</div>`;
 else t=`<div class="meta">${esc(r.partidaNombre||'')} → ${esc(r.estado||'')}</div>`;
 const puede=del&&(r.autor===me||jefe());
 return`<div class="it"><div><b>${esc(r.nombre)}</b>${t}<div class="meta"><span class="who">${esc(quien(r.autor))}</span> · ${esc(hora(r.creado))}${r.local?' · <span class="loc">Por enviar (solo en este celular)</span>':''}${r.error?' · <span class="bad">No se aceptó: '+esc(r.error)+'</span>':''}${r.resultado?' · <span class="'+(r.conflicto||String(r.resultado).startsWith('Error')?'bad':'ok')+'">'+esc(r.resultado)+'</span>':''}</div></div>${puede?`<button class="ghost" ${r.local?'data-loc="1"':''} data-del="${esc(r.id)}">Quitar</button>`:''}</div>`}
function pintarCola(){const p=rows.filter(r=>!r.aplicado),h=rows.filter(r=>r.aplicado);
 $('pend').innerHTML=p.length?p.map(r=>linea(r,1)).join(''):'<div class="empty">No hay registros pendientes de pasar al Excel.</div>';
 $('hecho').innerHTML=h.length?h.slice(0,100).map(r=>linea(r,0)).join(''):'<div class="empty">Nada aplicado todavía.</div>';
 $('sh').textContent=($('dh').open?'▾':'▸')+' Ya aplicados al Excel ('+h.length+') · toca para ver';$('nq').hidden=!p.length;$('nq').textContent=p.length;$('sub').textContent=p.length?p.length+' registro(s) en cola para el Excel'+(salida.length?' · '+salida.length+' por enviar':''):'Llena la ficha y queda en cola para el Excel'}
$('dh').ontoggle=()=>pintarCola();
$('pend').onclick=async e=>{const b=e.target.closest('[data-del]');if(!b)return;if(b.dataset.c!=='1'){b.dataset.c='1';b.textContent='¿Seguro?';return}try{
 if(b.dataset.loc){if(enviando){toast('Se está enviando. Espera un momento.');return}await MEM.sacar(b.dataset.del);salida=salida.filter(x=>x.uid!==b.dataset.del);juntar();return}
 await rpc('app_quitar',{p_token:codigo,p_id:b.dataset.del});recientes=recientes.filter(x=>x.id!==b.dataset.del);refrescar()}catch(err){toast('No se pudo quitar: '+(err.message||err))}};
// --- historial: descarga en Excel todo lo que el permiso de la persona deja ver (lo decide la base de datos) ---
const TIPOS={tramo:'Tramo',buzon:'Buzón',dom:'Domiciliaria'};
const CAMPOS=[['ini','Buzón inicial'],['fin','Buzón final'],['cuadrante','Cuadrante'],['estadoRed','Estado'],['cotaTapa','Cota tapa','num'],['cotaFondo','Cota fondo','num'],['lh','LH','num'],['frente','Frente'],['sector','Sector'],['calle','Calle'],['cred','Condición de la red'],['cconexion','Condición de la conexión'],['tipoConexion','Tipo de conexión'],['obs','Observación']];
function datosDe(r){if(esCambio(r))return(r.cambios||[]).map(c=>[c.l||c.c,c.antes,c.v===''?'(borrar)':c.v,c.t]);
 if(r.partidaNombre||r.estado)return[[r.partidaNombre,null,r.estado]];
 return CAMPOS.filter(([k])=>r[k]!==undefined&&r[k]!==null&&r[k]!=='').map(([k,l,t])=>[l,null,r[k],t])}
const estadoDe=r=>r.local?'Por enviar (en este celular)':!r.aplicado?'En cola':r.conflicto||String(r.resultado||'').startsWith('Error')?'Por revisar':'En el Excel';
// Archivo .xlsx: un zip con hojas XML. El texto va siempre como texto, así nada escrito en un registro se ejecuta como fórmula.
const xml=s=>String(s??'').replace(/[^\t\n\r\u0020-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/gu,' ').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const fechaX=ms=>({f:(ms-new Date(ms).getTimezoneOffset()*60000)/864e5+25569});
function hojaX(anchos,filas){const col=i=>String.fromCharCode(65+i);
 const celda=(v,i,n)=>v===null||v===undefined||v===''?'':v.f?`<c r="${col(i)}${n}" s="2"><v>${v.f}</v></c>`:typeof v==='number'?`<c r="${col(i)}${n}" s="3"><v>${v}</v></c>`:`<c r="${col(i)}${n}" s="${n===1?1:3}" t="inlineStr"><is><t xml:space="preserve">${xml(v)}</t></is></c>`;
 return`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>${anchos.map((w,i)=>`<col min="${i+1}" max="${i+1}" width="${w}" customWidth="1"/>`).join('')}</cols><sheetData>${filas.map((f,j)=>`<row r="${j+1}">${f.map((v,i)=>celda(v,i,j+1)).join('')}</row>`).join('')}</sheetData><autoFilter ref="A1:${col(anchos.length-1)}${filas.length}"/></worksheet>`}
const CRC=Array.from({length:256},(_,n)=>{for(let k=0;k<8;k++)n=n&1?0xEDB88320^(n>>>1):n>>>1;return n>>>0});
async function zip(archivos){const partes=[],indice=[];let pos=0,largo=0;
 for(const[nombre,texto]of archivos){const n=new TextEncoder().encode(nombre),d=new TextEncoder().encode(texto);let crc=~0,c=d,modo=0;
  for(const b of d)crc=CRC[(crc^b)&255]^(crc>>>8);
  try{c=new Uint8Array(await new Response(new Blob([d]).stream().pipeThrough(new CompressionStream('deflate-raw'))).arrayBuffer());modo=8}catch(e){c=d}
  const cab=central=>{const h=new DataView(new ArrayBuffer(central?46:30)),o=central?2:0;h.setUint32(0,central?0x02014b50:0x04034b50,true);if(central)h.setUint16(4,20,true);
   h.setUint16(4+o,20,true);h.setUint16(6+o,0x800,true);h.setUint16(8+o,modo,true);h.setUint16(12+o,33,true);h.setUint32(14+o,~crc>>>0,true);h.setUint32(18+o,c.length,true);h.setUint32(22+o,d.length,true);h.setUint16(26+o,n.length,true);if(central)h.setUint32(42,pos,true);return h};
  partes.push(cab(false),n,c);indice.push(cab(true),n);pos+=30+n.length+c.length;largo+=46+n.length}
 const fin=new DataView(new ArrayBuffer(22));fin.setUint32(0,0x06054b50,true);fin.setUint16(8,archivos.length,true);fin.setUint16(10,archivos.length,true);fin.setUint32(12,largo,true);fin.setUint32(16,pos,true);
 return new Blob([...partes,...indice,fin],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})}
function libroX(hojas){const c='http://schemas.openxmlformats.org/',h='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',of=c+'officeDocument/2006/relationships',ct='application/vnd.openxmlformats-officedocument.spreadsheetml.';
 return zip([['[Content_Types].xml',`${h}<Types xmlns="${c}package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="${ct}sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="${ct}styles+xml"/>${hojas.map((_,i)=>`<Override PartName="/xl/hoja${i+1}.xml" ContentType="${ct}worksheet+xml"/>`).join('')}</Types>`],
  ['_rels/.rels',`${h}<Relationships xmlns="${c}package/2006/relationships"><Relationship Id="r1" Type="${of}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
  ['xl/workbook.xml',`${h}<workbook xmlns="${c}spreadsheetml/2006/main" xmlns:r="${of}"><sheets>${hojas.map((x,i)=>`<sheet name="${xml(x[0])}" sheetId="${i+1}" r:id="r${i+1}"/>`).join('')}</sheets></workbook>`],
  ['xl/_rels/workbook.xml.rels',`${h}<Relationships xmlns="${c}package/2006/relationships">${hojas.map((_,i)=>`<Relationship Id="r${i+1}" Type="${of}/worksheet" Target="hoja${i+1}.xml"/>`).join('')}<Relationship Id="r99" Type="${of}/styles" Target="styles.xml"/></Relationships>`],
  ['xl/styles.xml',`${h}<styleSheet xmlns="${c}spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="dd/mm/yyyy\\ hh:mm"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF00463C"/></patternFill></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="4"><xf/><xf fontId="1" fillId="2" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf><xf numFmtId="164" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="left" vertical="top"/></xf><xf applyAlignment="1"><alignment horizontal="left" vertical="top" wrapText="1"/></xf></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`],
  ...hojas.map((x,i)=>[`xl/hoja${i+1}.xml`,hojaX(x[1],x[2])])])}
function libroHistorial(rs){const P=new Map(),det=[];
 const num=(v,t)=>t==='num'&&/^-?\d+(\.\d+)?$/.test(String(v))?+v:v;
 for(const r of rs){const a=r.autor||'(sin nombre)',e=estadoDe(r),ds=datosDe(r);
  const k=norm(a),p=P.get(k)||{n:0,d:0,x:0,c:0,v:0,a:r.creado,z:r.creado};P.set(k,p);p.a0=a;p.n++;if(esCambio(r))p.d+=ds.length;p[e==='En el Excel'?'x':e==='Por revisar'?'v':'c']++;p.a=Math.min(p.a,r.creado);p.z=Math.max(p.z,r.creado);
  for(const d of ds.length?ds:[[]])det.push([fechaX(r.creado),a,TIPOS[r.objeto]||'',/nuevo/.test(r.tipo)?'Creó':'Llenó o corrigió',r.nombre,r.objeto==='dom'?r.ini+' al '+r.fin:'',d[0],num(d[1],d[3]),num(d[2],d[3]),e,r.resultado,r.aplicado&&r.aplicado_en?fechaX(Date.parse(r.aplicado_en)):null])}
 return libroX([['Resumen',[30,12,14,12,12,12,18,18],[['Persona','Registros','Datos llenados','En el Excel','En cola','Por revisar','Primer registro','Último registro'],...[...P].sort((a,b)=>b[1].n-a[1].n).map(([,p])=>[p.a0,p.n,p.d,p.x,p.c,p.v,fechaX(p.a),fechaX(p.z)])]],
  ['Detalle',[17,26,13,16,26,24,38,16,18,16,44,17],[['Fecha del registro','Persona','Tipo','Qué hizo','Nombre','Tramo de la domiciliaria','Dato','Antes','Registrado','Estado','Resultado','Pasó al Excel'],...det]]])}
async function traerHistorial(aviso){const todo=[];let u=null;
 for(;;){const a=await rpc('app_historial',{p_token:codigo,p_desde:u?u.creado:null,p_id:u?u.id:''},60000);todo.push(...a);if(a.length<1000)break;u=a[a.length-1];aviso(todo.length)}
 const rs=todo.map(x=>({...x.data,id:x.id,autor:x.autor,creado:typeof x.data.creado==='number'?x.data.creado:Date.parse(x.creado),aplicado:x.aplicado,conflicto:x.conflicto,resultado:x.resultado,aplicado_en:x.aplicado_en})),v=new Set(rs.map(r=>r.uid));
 return[...rs,...salida.filter(it=>!v.has(it.uid)).map(it=>({...it.data,autor:it.autor,local:true,resultado:it.error?'No se aceptó: '+it.error:''}))].sort((a,b)=>a.creado-b.creado)}
// En iPhone el archivo se entrega con el menú Compartir, que exige un toque propio: por eso el botón cambia a "Guardar archivo".
const iPhone=/iPhone|iPad|iPod/.test(navigator.userAgent)||(/Mac/.test(navigator.userAgent)&&navigator.maxTouchPoints>1);
let archivo=null;
const botonHist=()=>{$('bajar').textContent=archivo?'Guardar archivo':'Descargar en Excel'};
$('bajar').onclick=async()=>{const b=$('bajar'),w=$('hst');
 if(archivo){try{await navigator.share({files:[archivo]});archivo=null;botonHist()}catch(e){if(e.name!=='AbortError'){w.textContent='No se pudo guardar. Intenta otra vez.';archivo=null;botonHist()}}return}
 b.disabled=true;w.textContent='Preparando tu historial…';
 try{const rs=await traerHistorial(n=>{w.textContent='Preparando tu historial… '+n+' registros'});
  if(!rs.length){w.textContent='Todavía no hay registros para descargar.';return}
  const nombre='historial-'+(jefe()?'todos':ses.usuario)+'-'+today()+'.xlsx',bl=await libroHistorial(rs),f=new File([bl],nombre,{type:bl.type});
  const txt=rs.length+' registro(s) desde el '+new Date(rs[0].creado).toLocaleDateString('es-PE')+'.';
  if(iPhone&&navigator.canShare&&navigator.canShare({files:[f]})){archivo=f;botonHist();w.textContent='Listo: '+txt+' Toca Guardar archivo.';return}
  const a=document.createElement('a');a.href=URL.createObjectURL(bl);a.download=nombre;document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),60000);
  w.textContent='Descargado: '+nombre+' · '+txt}
 catch(e){if(e.codigo){w.textContent='';pedirIngreso()}else w.textContent=/app_historial/.test(e.message)?'La descarga todavía no está activada en la base de datos. Avisa al responsable.':e.message==='no hay señal'?'Para descargar el historial necesitas internet.':'No se pudo descargar: '+e.message}
 finally{b.disabled=false}};
// --- guardar y enviar ---
// Todo registro se guarda primero en el celular y sale de ahí solo cuando el servidor lo recibió.
// Devuelve true si ya se envió y false si quedó por enviar.
async function guardar(d){
 const uid=Date.now().toString(36)+'-'+[...crypto.getRandomValues(new Uint8Array(12))].map(b=>b.toString(16).padStart(2,'0')).join('');
 const it={uid,data:{...d,uid},autor:me,usuario:ses.usuario,intentado:false};
 try{await MEM.poner(it)}catch(e){await rpc('app_guardar',{p_token:codigo,p_data:it.data});refrescar();return true}
 salida.push(it);juntar();
 await Promise.race([enviar(),new Promise(ok=>setTimeout(ok,5000))]);
 return !salida.some(x=>x.uid===uid)}
let enviando=null,otraVez=false;
function enviar(){if(enviando){otraVez=true;return enviando}
 enviando=(async()=>{try{do{otraVez=false;await(navigator.locks?navigator.locks.request('alc-enviar',enviarTodo):enviarTodo())}while(otraVez&&enLinea)}catch(e){}finally{enviando=null;juntar()}})();return enviando}
async function enviarTodo(){
 salida=(await MEM.salida()).filter(mio);if(!salida.length||!codigo)return;
 salida.sort((a,b)=>a.data.creado-b.data.creado);let revisado=false;
 const listo=async it=>{await MEM.sacar(it.uid);salida=salida.filter(x=>x.uid!==it.uid);juntar()};
 for(const it of [...salida]){
  try{
   // si un envío anterior se cortó, mirar primero si llegó, para no duplicarlo
   if(it.intentado){if(!revisado){await traer();revisado=true}if(servidor.some(r=>r.uid===it.uid)){await listo(it);continue}}
   it.intentado=true;await MEM.poner(it);
   const id=await rpc('app_guardar',{p_token:codigo,p_data:it.usuario?it.data:{...it.data,autorCelular:String(it.autor||'').slice(0,60)}});enLinea=true;
   const r={...it.data,id,autor:me,aplicado:false,escritos:[]};recientes.push({...r,t:Date.now()});servidor=[r,...servidor.filter(x=>x.id!==id)];
   await listo(it)
  }catch(e){
   if(e.codigo){it.intentado=false;await MEM.poner(it);pedirIngreso();return}
   if(!e.rechazo){enLinea=false;return}
   it.intentado=false;it.error=e.message;await MEM.poner(it)}
 }
}
async function traer(){const a=await rpc('app_registros',{p_token:codigo});
 servidor=(a||[]).map(x=>({...x.data,id:x.id,autor:x.autor,creado:x.data.creado||Date.parse(x.creado),aplicado:x.aplicado,conflicto:x.conflicto,resultado:x.resultado,escritos:x.escritos||[]}));
 recientes=recientes.filter(r=>Date.now()-r.t<60000&&!servidor.some(x=>x.id===r.id));servidor=[...recientes,...servidor];
 enLinea=true;MEM.set('registros',servidor)}
let firma='';
function juntar(){
 const loc=salida.map(it=>({...it.data,id:it.uid,autor:it.autor,aplicado:false,escritos:[],local:true,error:it.error})).sort((a,b)=>b.creado-a.creado),u=new Set(salida.map(x=>x.uid));
 const nr=[...loc,...servidor.filter(r=>!u.has(r.uid))];
 $('dbst').textContent=(enLinea?'Conectado como '+me+' · '+nr.length+' registros · se actualiza cada 20 s':enLinea===false?'Sin señal. Se muestra lo último que se descargó. Reintento cada 20 s.':'Conectando…');
 $('red').hidden=!(codigo&&(enLinea===false||(salida.length&&!enviando)));
 $('red').textContent=(enLinea===false?'Sin señal. Puedes seguir registrando.':'')+(salida.length?' '+salida.length+' registro(s) por enviar'+(enLinea===false?'; abre el aplicativo cuando haya señal.':'.'):'');
 const f=JSON.stringify(nr.map(r=>[r.id,r.aplicado,r.resultado,r.error]));if(f===firma)return;firma=f;rows=nr;nuevosLocales();pintarCola();
 if(cur&&CAT){const ae=document.activeElement;if(!ae||!$('ficha').contains(ae)||ae.tagName==='BUTTON'){const y=scrollY;const open=[...document.querySelectorAll('details.sec')].map(d=>d.open);pintarFicha();document.querySelectorAll('details.sec').forEach((d,i)=>{if(open[i]!==undefined)d.open=open[i]});scrollTo(0,y)}estadoBar()}
}
let refrescando=false;
async function refrescar(){
 if(!codigo||refrescando)return;refrescando=true;
 try{await traer();if(!catNuevo)cargarCatalogo();juntar();if(salida.length)enviar()}
 catch(e){if(e.codigo)pedirIngreso();else{enLinea=false;juntar()}}
 finally{refrescando=false}
}
// La sesión venció o la cerró el responsable: se borra lo descargado, pero los registros por enviar se conservan.
function pedirIngreso(){const n=salida.length,u=ses?.usuario||'';ponerSesion(null);MEM.limpiar();catNuevo=false;$('lu').value=u;$('lp').value='';mostrar('login');
 $('lw').textContent='Tu sesión venció. Ingresa otra vez.'+(n?' Tus '+n+' registro(s) por enviar siguen guardados.':'')}
// pantallas sin pestañas: ingresar y cambiar contraseña
function mostrar(q){document.querySelector('nav').hidden=true;$('red').hidden=true;for(const x of document.querySelectorAll('main>section'))x.hidden=x.id!==q}
async function revisarListo(){try{if('serviceWorker'in navigator){await navigator.serviceWorker.ready;if(await MEM.get('catalogo'))$('listo').hidden=false}}catch(e){}}
$('flogin').onsubmit=async e=>{e.preventDefault();
 const u=$('lu').value.trim().toLowerCase(),p=$('lp').value,w=$('lw'),b=$('lgo');if(!u||!p){w.textContent='Escribe tu usuario y tu contraseña.';return}
 w.textContent='Verificando…';b.disabled=true;
 try{const r=await rpc('app_entrar',{p_usuario:u,p_clave:p});if(!r.ok){w.textContent=r.error;$('lp').value='';return}
  await MEM.limpiar();ponerSesion({token:r.token,usuario:r.usuario,nombre:r.nombre,rol:r.rol,cambiar:r.cambiar});location.reload()}
 catch(e){w.textContent=e.rechazo?'No se pudo ingresar: '+e.message:'Sin conexión. Para ingresar la primera vez se necesita internet.'}
 finally{b.disabled=false}};
$('fclave').onsubmit=async e=>{e.preventDefault();const w=$('cw'),b=$('cgo');
 if($('cn').value!==$('cr').value){w.textContent='Las dos contraseñas nuevas no son iguales.';return}
 w.textContent='Guardando…';b.disabled=true;
 try{const r=await rpc('app_cambiar_clave',{p_token:codigo,p_actual:$('ca').value,p_nueva:$('cn').value});if(!r.ok){w.textContent=r.error;return}
  ponerSesion({...ses,cambiar:false});location.reload()}
 catch(e){if(e.codigo)pedirIngreso();else w.textContent=e.message}
 finally{b.disabled=false}};
for(const c of document.querySelectorAll('[data-ver]'))c.onchange=()=>{for(const id of c.dataset.ver.split(' '))$(id).type=c.checked?'text':'password'};
$('ccanc').onclick=()=>location.reload();
$('cambiar').onclick=()=>{if(Object.keys(edits).length){toast('Primero guarda o deshaz tus cambios.');return}mostrar('clave')};
// --- usuarios (solo el responsable; el servidor lo vuelve a comprobar en cada pedido) ---
let users=[];
async function cargarUsuarios(){if(!jefe())return;try{users=await rpc('usuarios_lista',{p_token:codigo});$('ul').innerHTML=users.map(u=>`<div class="it"><div><b>${esc(u.nombre)}</b><div class="meta">${esc(u.usuario)}${u.rol==='responsable'?' · responsable':''} · ${!u.activo?'<span class="bad">desactivado</span>':u.pendiente?'falta que cree su contraseña':u.ultimo?'último ingreso '+esc(hora(u.ultimo)):''}</div>${u.usuario===ses.usuario?'':`<div class="acc"><button class="ghost" data-u="${esc(u.id)}" data-a="clave">Nueva clave</button><button class="ghost" data-u="${esc(u.id)}" data-a="activo">${u.activo?'Desactivar':'Activar'}</button></div>`}</div></div>`).join('')}
 catch(e){if(e.codigo)pedirIngreso();else $('ul').innerHTML='<div class="empty">No se pudo cargar: '+esc(e.message)+'</div>'}}
function verClave(r){$('uc').hidden=false;$('ucu').textContent=r.usuario;$('ucc').textContent=r.clave;$('uc').scrollIntoView({block:'center'})}
$('fu').onsubmit=async e=>{e.preventDefault();$('uw').textContent='';try{verClave(await rpc('usuarios_crear',{p_token:codigo,p_usuario:$('uu').value,p_nombre:$('un').value,p_rol:$('ur').value}));$('fu').reset();cargarUsuarios()}catch(err){if(err.codigo)pedirIngreso();else $('uw').textContent=err.message}};
$('ul').onclick=async e=>{const b=e.target.closest('[data-u]');if(!b)return;if(b.dataset.c!=='1'){b.dataset.c='1';b.textContent='¿Seguro?';return}
 try{const u=users.find(x=>x.id===b.dataset.u);if(b.dataset.a==='clave')verClave(await rpc('usuarios_restablecer',{p_token:codigo,p_id:u.id}));else await rpc('usuarios_activar',{p_token:codigo,p_id:u.id,p_activo:!u.activo});cargarUsuarios()}catch(err){toast(err.message)}};
let iniciado=false;
async function iniciar(){for(const q of ['login','clave'])$(q).hidden=true;document.querySelector('nav').hidden=false;$('tu').hidden=!jefe();$('solo').hidden=jefe();$('hq').textContent=jefe()?'Todo lo que registró el personal desde que se empezó a usar el aplicativo.':'Todo lo que registraste desde que empezaste a usar el aplicativo.';$('yo').textContent=me+' ('+ses.usuario+')';db=true;document.querySelector('nav button[data-tab=reg]').click();
 if(!iniciado){iniciado=true;
  // primero lo guardado en el celular, luego lo nuevo del servidor
  const[c,r,s]=await Promise.all([MEM.get('catalogo'),MEM.get('registros'),MEM.salida().catch(()=>[])]);
  servidor=r||[];salida=s.filter(mio);if(c)usarCatalogo(c);juntar();
  setInterval(refrescar,20000);addEventListener('online',refrescar);addEventListener('offline',()=>{enLinea=false;juntar()});document.addEventListener('visibilitychange',()=>{if(!document.hidden)refrescar()});
  if(navigator.storage&&navigator.storage.persist)navigator.storage.persist().catch(()=>{})}
 revisarListo();cargarCatalogo();refrescar()}
$('salir').onclick=async()=>{const b=$('salir');if(b.dataset.c!=='1'&&(!enLinea||salida.length)){b.dataset.c='1';toast(!enLinea?'Sin señal no podrás volver a entrar. Toca otra vez para salir.':'Tienes registros por enviar: se enviarán cuando vuelvas a entrar. Toca otra vez para salir.');return}
 await rpc('app_salir',{p_token:codigo},5000).catch(()=>{});ponerSesion(null);await MEM.limpiar();location.reload()};
// Versión anterior con código de campo: se borra ese código y lo descargado con él. Los registros por enviar se conservan.
if(LS.get('cc_codigo')!==null){try{localStorage.removeItem('cc_codigo');localStorage.removeItem('cc_nombre')}catch(e){}if(!codigo)MEM.limpiar()}
if(!codigo){mostrar('login');MEM.salida().then(a=>{if(a.length)$('lw').textContent='Hay '+a.length+' registro(s) por enviar guardados en este celular. Se envían al ingresar.'}).catch(()=>{})}
else if(ses.cambiar){$('ccanc').hidden=true;$('cm').textContent='Es tu primer ingreso. Cambia la clave temporal por una contraseña tuya.';mostrar('clave')}
else iniciar();
if('serviceWorker'in navigator)navigator.serviceWorker.register('sw.js').catch(()=>{});

}
