import cfg from './config.js';
const F='https://www.gstatic.com/firebasejs/10.12.2/firebase-';
const {initializeApp}=await import(F+'app.js');
const A=await import(F+'auth.js'), D=await import(F+'firestore.js');
const app=initializeApp(cfg), auth=A.getAuth(app);
const db=D.initializeFirestore(app,{localCache:D.persistentLocalCache({tabManager:D.persistentMultipleTabManager()})});
const $=id=>document.getElementById(id), say=t=>$('msg').textContent=t;
let products={}, stops=[], audio, stream, worker, last='', lastAt=0;
if('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js');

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
  $('start').hidden=true; $('main').hidden=false; startCam();
};

function beep(ok){
  (ok?[880,1320]:[220,160]).forEach((f,n)=>{
    const o=audio.createOscillator(), t=audio.currentTime+n*.15;
    o.type=ok?'sine':'square'; o.frequency.value=f; o.connect(audio.destination); o.start(t); o.stop(t+.14);
  });
}
function show(asins){
  const key=asins.join();
  if(key===last && Date.now()-lastAt<4000){lastAt=Date.now();return}
  last=key; lastAt=Date.now();
  const ok=asins.every(a=>products[a]);
  beep(ok); $('result').replaceChildren(); say('');
  const add=(tag,text)=>{const e=document.createElement(tag);e.textContent=text;$('result').append(e);return e};
  for(const a of asins){
    const p=products[a];
    if(!p){add('b','❌ Not found: '+a);continue}
    add('img','').src=p.img; add('p',p.name);
  }
  $('result').scrollIntoView();
}
$('code').onkeydown=e=>{if(e.key==='Enter'&&e.target.value.trim()){last='';show([e.target.value.trim().toUpperCase()]);e.target.value=''}};

// treat look-alike characters as the same, then match only against known ASINs
const norm=s=>s.toUpperCase().replace(/[OQD]/g,'0').replace(/[IL]/g,'1').replace(/Z/g,'2').replace(/S/g,'5').replace(/B/g,'8').replace(/[^A-Z0-9]/g,'');
function find(text){
  const t=norm(text), hits={};
  for(const a of Object.keys(products)) if(t.includes(norm(a))) (hits[norm(a)]??=[]).push(a);
  return Object.values(hits).filter(x=>x.length===1).map(x=>x[0]);
}
async function startCam(){
  $('cam').hidden=false;
  try{
    stream=await navigator.mediaDevices.getUserMedia({video:{facingMode:'environment',width:{ideal:1920}}});
    $('video').srcObject=stream; await $('video').play();
    say('Loading reader...');
    worker??=await Tesseract.createWorker('eng');
    await worker.setParameters({tessedit_pageseg_mode:'6'});
    say('Put the ASIN line inside the green box');
    loop(stream);
  }catch(x){say('Camera: '+x.message)}
}
async function loop(mine){
  const v=$('video'), c=document.createElement('canvas');
  let missAt=Date.now();
  while(stream===mine){
    const w=v.videoWidth*.9, h=v.videoHeight*.3;
    c.width=Math.min(w,1100); c.height=h*c.width/w;
    const g=c.getContext('2d'); g.filter='grayscale(1) contrast(1.4)';
    g.drawImage(v,v.videoWidth*.05,v.videoHeight*.35,w,h,0,0,c.width,c.height);
    const text=(await worker.recognize(c)).data.text, found=find(text);
    if(found.length){show(found);missAt=Date.now()}
    else if(/B0[A-Z0-9]{8}/.test(text) && Date.now()-missAt>3000){
      beep(false); say('Not matched. Check the product is in Excel, or hold steady.'); missAt=Date.now();
    }
    await new Promise(r=>setTimeout(r,50));
  }
}
$('camBtn').onclick=()=>{
  if(!stream) return startCam();
  stream.getTracks().forEach(t=>t.stop()); stream=null; $('cam').hidden=true;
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

