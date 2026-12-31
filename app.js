import cfg from './config.js';
const F='https://www.gstatic.com/firebasejs/10.12.2/firebase-';
const {initializeApp}=await import(F+'app.js');
const A=await import(F+'auth.js'), D=await import(F+'firestore.js');
const app=initializeApp(cfg), auth=A.getAuth(app);
const db=D.initializeFirestore(app,{localCache:D.persistentLocalCache({tabManager:D.persistentMultipleTabManager()})});
const $=id=>document.getElementById(id), say=t=>$('msg').textContent=t;
let products={}, orders={}, stops=[], audio, cam, last='', lastAt=0;
if('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js');
pdfjsLib.GlobalWorkerOptions.workerSrc='https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';

$('in').onclick=()=>A.signInWithEmailAndPassword(auth,$('email').value.trim(),$('pw').value).catch(e=>say('Login failed: '+e.code));
$('out').onclick=()=>A.signOut(auth).then(()=>location.reload());

A.onAuthStateChanged(auth,u=>{
  $('login').hidden=!!u; $('start').hidden=!u; $('out').hidden=!u;
  if(!u) return;
  const admin=u.email==='admin@bindu.com', fail=e=>say('Sync error: '+e.code);
  $('admin').hidden=!admin;
  D.setDoc(D.doc(db,'users',u.uid),{email:u.email},{merge:true}).catch(fail);
  stops.forEach(s=>s());
  stops=[
    D.onSnapshot(D.collection(db,'products'),s=>{products={};s.forEach(d=>products[d.id]=d.data())},fail),
    D.onSnapshot(D.query(D.collection(db,'orders'),D.where('t','>',Date.now()-10*864e5)),s=>{orders={};s.forEach(d=>orders[d.id]=d.data())},fail),
    D.onSnapshot(D.collection(db,'users'),s=>{
      $('names').replaceChildren();
      s.forEach(d=>{
        const x=d.data();
        if(d.id===u.uid) $('who').textContent=x.name||x.email;
        const i=document.createElement('input');
        i.value=x.name||''; i.placeholder=x.email||d.id;
        i.onchange=()=>D.setDoc(d.ref,{name:i.value.trim()},{merge:true}).then(()=>say('Name saved'),fail);
        $('names').append(i);
      });
    },fail)
  ];
});

$('go').onclick=()=>{
  audio=new AudioContext();
  const s=new SpeechSynthesisUtterance('बिंदु स्टोर में आपका स्वागत है, कोई भी प्रोडक्ट स्कैन करने पर प्रोडक्ट इमेज देखें');
  s.lang='hi-IN'; speechSynthesis.speak(s);
  $('start').hidden=true; $('main').hidden=false; $('code').focus();
};

function beep(ok){
  (ok?[880,1320]:[220,160]).forEach((f,n)=>{
    const o=audio.createOscillator(), t=audio.currentTime+n*.15;
    o.type=ok?'sine':'square'; o.frequency.value=f; o.connect(audio.destination); o.start(t); o.stop(t+.14);
  });
}
function show(code){
  code=code.trim(); if(!code) return;
  if(code===last && Date.now()-lastAt<3000) return;
  last=code; lastAt=Date.now();
  const order=orders[code]||Object.values(orders).find(o=>o.orderId===code);
  const items=order?order.items:(products[code.toUpperCase()]?[{asin:code.toUpperCase()}]:[]);
  const ok=items.length>0 && items.every(i=>products[i.asin]);
  beep(ok); $('result').replaceChildren();
  const add=(tag,text)=>{const e=document.createElement(tag);e.textContent=text;$('result').append(e);return e};
  if(!items.length) add('b','❌ Not found: '+code);
  for(const i of items){
    const p=products[i.asin];
    if(!p){add('b','❌ Product missing: '+i.asin);continue}
    add('img','').src=p.img;
    if(i.qty) add('b','Qty '+i.qty);
    add('p',p.name);
  }
}
$('code').onkeydown=e=>{if(e.key==='Enter'){show(e.target.value);e.target.value=''}};
$('camBtn').onclick=async()=>{
  if(cam){await cam.stop();cam=null;return}
  cam=new Html5Qrcode('cam',{experimentalFeatures:{useBarCodeDetectorIfSupported:true},verbose:false});
  cam.start({facingMode:'environment'},{fps:15,qrbox:{width:300,height:140}},show).catch(e=>{cam=null;say('Camera: '+e)});
};

// Excel: pictures may be "Place in cell" or "Place over cells"
async function readExcel(file){
  const z=await JSZip.loadAsync(file);
  const xml=async p=>z.file(p)?new DOMParser().parseFromString(await z.file(p).async('string'),'text/xml'):null;
  const all=(d,n)=>d?[...d.getElementsByTagNameNS('*',n)]:[];
  const rels=async p=>Object.fromEntries(all(await xml(p),'Relationship').map(r=>[r.getAttribute('Id'),r.getAttribute('Target').split('/').pop()]));
  const rid=e=>e.getAttribute('r:id')||e.getAttribute('r:embed');
  const shared=all(await xml('xl/sharedStrings.xml'),'si').map(s=>all(s,'t').map(t=>t.textContent).join(''));
  const rich=await rels('xl/richData/_rels/richValueRel.xml.rels');
  const list=all(await xml('xl/richData/richValueRel.xml'),'rel').map(e=>rich[rid(e)]);
  const rv=all(await xml('xl/richData/rdrichvalue.xml'),'rv').map(e=>+all(e,'v')[0].textContent);
  const md=await xml('xl/metadata.xml');
  const fut=all(md,'rvb').map(e=>+e.getAttribute('i'));
  const vm=all(all(md,'valueMetadata')[0],'rc').map(e=>+e.getAttribute('v'));
  const floating={}, dr=await rels('xl/drawings/_rels/drawing1.xml.rels'), dx=await xml('xl/drawings/drawing1.xml');
  for(const a of [...all(dx,'twoCellAnchor'),...all(dx,'oneCellAnchor')]){
    const b=all(a,'blip')[0];
    if(b) floating[+all(all(a,'from')[0],'row')[0].textContent+1]=dr[rid(b)];
  }
  const out={};
  for(const row of all(await xml('xl/worksheets/sheet1.xml'),'row')){
    const n=+row.getAttribute('r'), c={}; let pic=floating[n];
    for(const e of all(row,'c')){
      const col=e.getAttribute('r').replace(/\d/g,''), v=all(e,'v')[0]?.textContent, t=e.getAttribute('t');
      c[col]=t==='s'?shared[v]:t==='inlineStr'?all(e,'t')[0]?.textContent:v;
      if(col==='D'&&e.getAttribute('vm')) pic=list[rv[fut[vm[e.getAttribute('vm')-1]]]];
    }
    const asin=(c.A||'').trim().toUpperCase();
    if(/^B0[A-Z0-9]{8}$/.test(asin)) out[asin]={name:c.B||asin,pic:pic&&'xl/media/'+pic};
  }
  return {z,out};
}
async function shrink(blob){
  const b=await createImageBitmap(blob), k=Math.min(1,800/Math.max(b.width,b.height)), c=document.createElement('canvas');
  c.width=b.width*k; c.height=b.height*k;
  const g=c.getContext('2d'); g.fillStyle='#fff'; g.fillRect(0,0,c.width,c.height); g.drawImage(b,0,0,c.width,c.height);
  return c.toDataURL('image/jpeg',.82);
}
$('xl').onchange=async e=>{
  try{
    const {z,out}=await readExcel(e.target.files[0]), list=Object.entries(out), missing=[];
    let n=0;
    for(const [asin,p] of list){
      say(`Uploading ${++n} of ${list.length}`);
      const data={name:p.name};
      if(p.pic) data.img=await shrink(await z.file(p.pic).async('blob'));
      else if(!products[asin]){missing.push(asin);continue}
      await D.setDoc(D.doc(db,'products',asin),data,{merge:true});
    }
    say(`Done: ${list.length-missing.length} products.`+(missing.length?' No photo: '+missing.join(', '):''));
  }catch(x){say('Excel failed: '+x.message)}
  e.target.value='';
};

async function barcode(page){
  const vp=page.getViewport({scale:3}), c=document.createElement('canvas');
  c.width=vp.width; c.height=vp.height;
  await page.render({canvasContext:c.getContext('2d'),viewport:vp}).promise;
  const top=document.createElement('canvas'); top.width=c.width/2; top.height=c.height*.18;
  top.getContext('2d').drawImage(c,0,0);
  try{
    const bmp=new ZXing.BinaryBitmap(new ZXing.HybridBinarizer(new ZXing.HTMLCanvasElementLuminanceSource(top)));
    return new ZXing.MultiFormatReader().decode(bmp,new Map([[ZXing.DecodeHintType.TRY_HARDER,true]])).getText();
  }catch{return null}
}
$('pdf').onchange=async e=>{
  let done=0; const bad=[];
  for(const f of e.target.files){
    try{
      say('Reading '+f.name);
      const doc=await pdfjsLib.getDocument({data:await f.arrayBuffer()}).promise;
      let awb=null, saved=0;
      for(let n=1;n<=doc.numPages;n++){
        const page=await doc.getPage(n);
        const text=(await page.getTextContent()).items.map(i=>i.str).join(' ');
        const items=[...text.matchAll(/(B0[A-Z0-9]{8})[^]{0,80}?[\d,]+\.\d\d\s+(\d+)\s+\D{0,3}[\d,]+\.\d\d/g)].map(m=>({asin:m[1],qty:+m[2]}));
        if(!items.length){awb=await barcode(page)||awb;continue}
        const orderId=text.match(/\d{3}-\d{7}-\d{7}/)?.[0]||'';
        if(!awb) continue;
        await D.setDoc(D.doc(db,'orders',awb),{orderId,items,t:Date.now()});
        awb=null; saved++; done++;
      }
      if(!saved) bad.push(f.name);
    }catch(x){bad.push(f.name+' ('+x.message+')')}
  }
  say(`Saved ${done} orders.`+(bad.length?' Failed: '+bad.join(', '):''));
  e.target.value='';
};
