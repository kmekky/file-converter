/* ===== V8: PDF tools (edit, pages, sign, protect, extract, convert) — all local, no upload ===== */
(function(){
'use strict';
var C=window.__cv;if(!C)return;
var S=C.S,esc=C.esc,fmt=C.fmt,base=C.base;
var FONT='"Noto Naskh Arabic","Segoe UI",Tahoma,system-ui,Arial,sans-serif';

/* ---------- strings ---------- */
var L={
ar:{openT:'أدوات PDF',openS:'تعديل وتعليق · توقيع · صفحات · حماية · استخراج · تحويل',
 title:'أدوات PDF',back:'رجوع',close:'إغلاق',pick:'اختر ملف PDF',change:'تغيير الملف',pg:'صفحة',of:'من',
 lockNote:'الملف مقفول بكلمة سر: تُفتح الكلمة داخل الجهاز فقط، وتُبنى النسخة الجديدة من صور الصفحات، فلن يبقى النص قابلاً للتحديد.',
 need:'اختر ملف PDF أولاً',loading:'جارٍ فتح الملف…',working:'جارٍ التنفيذ…',fail:'تعذّر إتمام العملية: ',
 dl:'تنزيل الملف',dl2:'تنزيل مرة أخرى',saved:'تم إنشاء الملف',local:'كل العملية تجري داخل جهازك، ولا يُرفع الملف لأي خادم.',
 prev:'السابق',next:'التالي',apply:'نفّذ',pagesField:'الصفحات (مثال: 1-3,5)',all:'كل الصفحات',range:'نطاق',
 t1:'تعديل وتعليق',t1d:'ارسم أو اكتب ملاحظة فوق الصفحة',t2:'حذف صفحات',t2d:'امسح صفحات لا تريدها',
 t3:'ترتيب الصفحات',t3d:'أعد ترتيب الصفحات كما تريد',t4:'تدوير',t4d:'أدر الصفحات ٩٠ أو ١٨٠ أو ٢٧٠',
 t5:'أرقام صفحات',t5d:'أضف ترقيماً أسفل أو أعلى الصفحة',t6:'علامة مائية',t6d:'نص شفاف مائل على الصفحات',
 t7:'توقيع',t7d:'ارسم توقيعك بالإصبع أو ارفع صورته',t8:'حماية بكلمة سر',t8d:'تشفير AES-256 يمنع الفتح بدون الكلمة',
 t9:'استخراج الصور',t9d:'كل الصور المضمنة في ملف واحد ZIP',t10:'استخراج النص',t10d:'النص كاملاً في ملف نصي',
 t11:'ضغط',t11d:'تصغير حجم الملف',t12:'PDF إلى Excel',t12d:'جداول الصفحات إلى ملف Excel',
 t13:'PDF إلى PowerPoint',t13d:'كل صفحة شريحة في عرض تقديمي',
 pen:'قلم',hl:'تظليل',txt:'نص',color:'اللون',thick:'السماكة',undo:'تراجع',clear:'مسح',addTxt:'أضف النص',txtPh:'اكتب الملاحظة',
 drawHere:'ارسم أو اكتب فوق الصفحة',tapPlace:'المس الصفحة لتحديد موضع التوقيع',
 selN:'المحدد: ',delBtn:'احذف المحدد',selAll:'حدّد الكل',selNone:'ألغِ التحديد',delNeed:'لا يمكن حذف كل الصفحات',
 up:'أعلى',down:'أسفل',rev:'اعكس الترتيب',orderField:'الترتيب (مثال: 3,1,2)',orderBad:'الترتيب غير صالح',
 angle:'الزاوية',pos:'الموضع',fmtLbl:'الصيغة',start:'يبدأ من',skip1:'تجاوز الصفحة الأولى',sz:'الحجم',
 wmText:'نص العلامة',op:'الشفافية',wmAng:'الميل',signDraw:'ارسم بالإصبع',signUp:'ارفع صورة',signClear:'امسح',
 signSize:'حجم التوقيع',noImg:'لم يتم اختيار صورة',pw:'كلمة السر',pw2:'تأكيد الكلمة',pwShort:'الكلمة قصيرة جداً (٨ أحرف على الأقل)',
 pwBad:'الكلمتان غير متطابقتين',allowPrint:'السماح بالطباعة',allowCopy:'السماح بالنسخ',pwNote:'التشفير AES-256 داخل المتصفح. احفظ الكلمة: لا يمكن استرجاعها من الملف.',
 lossless:'إعادة بناء بدون فقدان',raster:'ضغط الصور (جودة أقل)',quality:'الجودة',scaleLbl:'الدقة',before:'قبل',after:'بعد',savedPct:'وفّرت ',
 imgHint:'تُستخرج الصور الأصلية المضمنة في الملف',imgNone:'لم يُعثر على صور داخل هذا الملف',imgsN:'صورة',
 xlsHint:'يفضّل الجداول النصية المرتبة؛ الجداول المعقدة أو الممسوحة ضوئياً قد تخرج غير مرتبة.',xlsSheet:'ورقة',
 pptHint:'كل صفحة تُوضع كصورة عالية الجودة في شريحة، بلا تعديل نصي.',nopg:'لا توجد صفحة',bigger:'أكبر من الأصل',biggerNote:'الضغط لم يفد هذا الملف: النسخة الناتجة أكبر من الأصل، فلا حاجة لاستخدامها. الملفات الممسوحة ضوئياً هي التي تستفيد عادة من ضغط الصور بدقة 1x.'},
en:{openT:'PDF tools',openS:'Edit · sign · pages · protect · extract · convert',
 title:'PDF tools',back:'Back',close:'Close',pick:'Choose a PDF file',change:'Change file',pg:'Page',of:'of',
 lockNote:'This PDF is password-protected: the password is used on this device only, and the new file is rebuilt from page images, so the text will no longer be selectable.',
 need:'Choose a PDF file first',loading:'Opening the file…',working:'Working…',fail:'Could not finish: ',
 dl:'Download file',dl2:'Download again',saved:'File created',local:'Everything runs on your device; nothing is uploaded.',
 prev:'Previous',next:'Next',apply:'Run',pagesField:'Pages (e.g. 1-3,5)',all:'All pages',range:'Range',
 t1:'Edit & annotate',t1d:'Draw or type a note on the page',t2:'Delete pages',t2d:'Remove pages you do not want',
 t3:'Reorder pages',t3d:'Put the pages in your own order',t4:'Rotate',t4d:'Turn pages 90, 180 or 270',
 t5:'Page numbers',t5d:'Number the pages at top or bottom',t6:'Watermark',t6d:'Diagonal text across the pages',
 t7:'Sign',t7d:'Draw a signature or upload an image',t8:'Protect with password',t8d:'AES-256 encryption to block opening',
 t9:'Extract images',t9d:'All embedded images in one ZIP',t10:'Extract text',t10d:'The whole text in a text file',
 t11:'Compress',t11d:'Make the file smaller',t12:'PDF to Excel',t12d:'Page tables into an Excel file',
 t13:'PDF to PowerPoint',t13d:'Each page becomes a slide',
 pen:'Pen',hl:'Highlight',txt:'Text',color:'Colour',thick:'Thickness',undo:'Undo',clear:'Clear',addTxt:'Add text',txtPh:'Type the note',
 drawHere:'Draw or type over the page',tapPlace:'Tap the page to place the signature',
 selN:'Selected: ',delBtn:'Delete selected',selAll:'Select all',selNone:'Clear selection',delNeed:'You cannot delete every page',
 up:'Up',down:'Down',rev:'Reverse order',orderField:'Order (e.g. 3,1,2)',orderBad:'Invalid order',
 angle:'Angle',pos:'Position',fmtLbl:'Format',start:'Start at',skip1:'Skip the first page',sz:'Size',
 wmText:'Watermark text',op:'Opacity',wmAng:'Angle',signDraw:'Draw with a finger',signUp:'Upload image',signClear:'Clear',
 signSize:'Signature size',noImg:'No image chosen',pw:'Password',pw2:'Confirm password',pwShort:'Too short (8 characters at least)',
 pwBad:'The passwords do not match',allowPrint:'Allow printing',allowCopy:'Allow copying',pwNote:'AES-256 encryption in the browser. Keep the password: it cannot be recovered from the file.',
 lossless:'Rebuild without loss',raster:'Compress images (lower quality)',quality:'Quality',scaleLbl:'Resolution',before:'Before',after:'After',savedPct:'Saved ',
 imgHint:'The original embedded images are extracted',imgNone:'No images found in this file',imgsN:'images',
 xlsHint:'Works best on ordered text tables; complex or scanned tables may come out untidy.',xlsSheet:'Sheet',
 pptHint:'Each page is placed as a high-quality image on a slide, with no editable text.',nopg:'No page',bigger:'larger than the original',biggerNote:'Compression did not help this file: the result is larger than the original, so there is no need to use it. Scanned files usually benefit, using image compression at 1x.'},
fr:{openT:'Outils PDF',openS:'Modifier · signer · pages · protéger · extraire · convertir',
 title:'Outils PDF',back:'Retour',close:'Fermer',pick:'Choisir un fichier PDF',change:'Changer de fichier',pg:'Page',of:'sur',
 lockNote:'Ce PDF est protégé par mot de passe : le mot de passe reste sur cet appareil et le nouveau fichier est reconstruit à partir d’images de pages, le texte ne sera donc plus sélectionnable.',
 need:'Choisissez d’abord un fichier PDF',loading:'Ouverture du fichier…',working:'Traitement…',fail:'Échec : ',
 dl:'Télécharger le fichier',dl2:'Télécharger à nouveau',saved:'Fichier créé',local:'Tout se fait sur votre appareil ; rien n’est envoyé.',
 prev:'Précédent',next:'Suivant',apply:'Exécuter',pagesField:'Pages (ex. 1-3,5)',all:'Toutes les pages',range:'Plage',
 t1:'Modifier et annoter',t1d:'Dessinez ou saisissez une note',t2:'Supprimer des pages',t2d:'Retirer les pages inutiles',
 t3:'Réordonner les pages',t3d:'Placer les pages dans votre ordre',t4:'Pivoter',t4d:'Tourner les pages de 90, 180 ou 270',
 t5:'Numéros de page',t5d:'Numéroter en haut ou en bas',t6:'Filigrane',t6d:'Texte en diagonale sur les pages',
 t7:'Signer',t7d:'Dessinez une signature ou importez une image',t8:'Protéger par mot de passe',t8d:'Chiffrement AES-256',
 t9:'Extraire les images',t9d:'Toutes les images dans un ZIP',t10:'Extraire le texte',t10d:'Tout le texte dans un fichier',
 t11:'Compresser',t11d:'Réduire la taille du fichier',t12:'PDF vers Excel',t12d:'Les tableaux en fichier Excel',
 t13:'PDF vers PowerPoint',t13d:'Chaque page devient une diapositive',
 pen:'Stylo',hl:'Surligner',txt:'Texte',color:'Couleur',thick:'Épaisseur',undo:'Annuler',clear:'Effacer',addTxt:'Ajouter',txtPh:'Saisissez la note',
 drawHere:'Dessinez ou écrivez sur la page',tapPlace:'Touchez la page pour placer la signature',
 selN:'Sélection : ',delBtn:'Supprimer la sélection',selAll:'Tout sélectionner',selNone:'Tout désélectionner',delNeed:'Impossible de supprimer toutes les pages',
 up:'Haut',down:'Bas',rev:'Inverser',orderField:'Ordre (ex. 3,1,2)',orderBad:'Ordre invalide',
 angle:'Angle',pos:'Position',fmtLbl:'Format',start:'Début',skip1:'Sauter la première page',sz:'Taille',
 wmText:'Texte du filigrane',op:'Opacité',wmAng:'Inclinaison',signDraw:'Dessiner au doigt',signUp:'Importer une image',signClear:'Effacer',
 signSize:'Taille de la signature',noImg:'Aucune image choisie',pw:'Mot de passe',pw2:'Confirmer',pwShort:'Trop court (8 caractères minimum)',
 pwBad:'Les mots de passe diffèrent',allowPrint:'Autoriser l’impression',allowCopy:'Autoriser la copie',pwNote:'Chiffrement AES-256 dans le navigateur. Gardez le mot de passe : il n’est pas récupérable.',
 lossless:'Reconstruction sans perte',raster:'Compresser les images (qualité moindre)',quality:'Qualité',scaleLbl:'Résolution',before:'Avant',after:'Après',savedPct:'Gain ',
 imgHint:'Les images d’origine intégrées sont extraites',imgNone:'Aucune image trouvée dans ce fichier',imgsN:'images',
 xlsHint:'Idéal pour des tableaux de texte réguliers ; les tableaux complexes ou scannés peuvent sortir en désordre.',xlsSheet:'Feuille',
 pptHint:'Chaque page est placée comme image de haute qualité sur une diapositive, sans texte modifiable.',nopg:'Aucune page',bigger:'plus gros que l’original',biggerNote:'La compression n’a pas aidé ce fichier : le résultat est plus gros que l’original, inutile de l’utiliser. Ce sont les fichiers scannés qui en profitent, avec la compression d’images en 1x.'}};
function t(k){var d=L[S.lang]||L.ar;return d[k]!=null?d[k]:(L.ar[k]!=null?L.ar[k]:k)}

/* ---------- tiny DOM helpers ---------- */
function h(tag,cls,html){var e=document.createElement(tag);if(cls)e.className=cls;if(html!=null)e.innerHTML=html;return e}
function btn(label,cls){var b=h('button',cls||'');b.type='button';b.textContent=label;return b}
function field(label,node){var w=h('label','pt-f'),s=h('span');s.textContent=label;w.appendChild(s);w.appendChild(node);return w}
function inp(type,val,attrs){var i=h('input');i.type=type||'text';if(val!=null)i.value=val;if(attrs)for(var k in attrs)i.setAttribute(k,attrs[k]);return i}
function selBox(pairs,cur){var s=h('select');pairs.forEach(function(p){var o=h('option');o.value=p[0];o.textContent=p[1];if(String(cur)==String(p[0]))o.selected=true;s.appendChild(o)});return s}
function pNote(txt,cls){var p=h('p','pt-note'+(cls?' '+cls:''));p.textContent=txt;return p}
function rowOf(){var d=h('div','pt-row');for(var i=0;i<arguments.length;i++)if(arguments[i])d.appendChild(arguments[i]);return d}
function hex2rgb(x){var m=/^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(x)||[0,'00','00','00'];return PDFLib.rgb(parseInt(m[1],16)/255,parseInt(m[2],16)/255,parseInt(m[3],16)/255)}

/* ---------- pdf context ---------- */
async function openFile(file,setSt){
 if(setSt)setSt(t('loading'));
 await C.lib('pdf');
 var raw=await C.readBuf(file),enc=C.isEncBuf(raw),pj=await C.pdfOpen(file),lib=null;
 if(!enc){await C.lib('pdflib');lib=await PDFLib.PDFDocument.load(raw)}
 return{file:file,raw:raw,enc:enc,pj:pj,lib:lib,N:pj.numPages};
}
function closeCtx(c){try{c.pj.destroy()}catch(e){}}
/* build a writable document with the pages in the given order (1-based) */
async function buildDoc(c,order,prog){
 await C.lib('pdflib');
 var out=await PDFLib.PDFDocument.create(),i;
 if(c.lib){var src=await PDFLib.PDFDocument.load(c.raw),cp=await out.copyPages(src,order.map(function(p){return p-1}));cp.forEach(function(p){out.addPage(p)});return out}
 for(i=0;i<order.length;i++){await C.pdfRasterPage(c.pj,order[i],out);if(prog)prog((i+1)/order.length)}
 return out;
}
function allPages(c){var a=[];for(var i=1;i<=c.N;i++)a.push(i);return a}
async function pdfBlob(doc){return new Blob([await doc.save()],{type:'application/pdf'})}
function dlName(c,suffix,ext){return base(c.file.name)+suffix+'.'+ext}

/* ---------- stage: page render + ink overlay ---------- */
async function makeStage(host,c,pno){
 var pg=await c.pj.getPage(pno),vp=pg.getViewport({scale:1});
 var avail=(host.clientWidth||360)-4;
 var cssW=Math.min(avail,520),cssH=Math.round(cssW*vp.height/vp.width);
 var dpr=Math.min(2,window.devicePixelRatio||1),scale=cssW*dpr/vp.width;
 var bc=await C.pdfRender(c.pj,pno,scale);
 var wrap=h('div','pt-stage');wrap.style.width=cssW+'px';wrap.style.height=cssH+'px';
 bc.className='pt-page';wrap.appendChild(bc);
 var ink=h('canvas');ink.className='pt-ink';ink.width=bc.width;ink.height=bc.height;wrap.appendChild(ink);
 host.appendChild(wrap);
 return{wrap:wrap,base:bc,ink:ink,scale:scale,pw:vp.width,ph:vp.height,cx:ink.getContext('2d')};
}
function ptOf(stg,ev){
 var r=stg.ink.getBoundingClientRect();
 var x=(ev.clientX-r.left)*stg.ink.width/r.width,y=(ev.clientY-r.top)*stg.ink.height/r.height;
 return{x:x/stg.scale,y:stg.ph-y/stg.scale,cx:x,cy:y};
}
function drawAnns(stg,anns,pno){
 var c=stg.cx,W=stg.ink.width,H=stg.ink.height,k=stg.scale,ph=stg.ph;
 c.clearRect(0,0,W,H);
 anns.forEach(function(a){
  if(a.page!=pno)return;
  if(a.kind=='ink'){if(a.pts.length<2)return;c.strokeStyle=a.color;c.lineWidth=Math.max(1,a.w*k);c.lineCap='round';c.lineJoin='round';c.beginPath();a.pts.forEach(function(p,i){var X=p[0]*k,Y=(ph-p[1])*k;i?c.lineTo(X,Y):c.moveTo(X,Y)});c.stroke()}
  else if(a.kind=='rect'){c.globalAlpha=.3;c.fillStyle=a.color;c.fillRect(a.x*k,(ph-a.y-a.h)*k,a.w*k,a.h*k);c.globalAlpha=1}
  else if(a.kind=='text'){c.fillStyle=a.color;c.textBaseline='top';c.font='400 '+(a.size*k)+'px '+FONT;String(a.text).split('\n').forEach(function(l,i){c.fillText(l,a.x*k,(ph-a.y)*k+i*a.size*k*1.35)})}
 });
}
async function textPng(a){
 var k=4,cv=document.createElement('canvas'),x=cv.getContext('2d'),font='400 '+(a.size*k)+'px '+FONT;
 x.font=font;var lines=String(a.text).split('\n'),w=0;
 lines.forEach(function(l){w=Math.max(w,x.measureText(l).width)});
 var lh=a.size*k*1.35,pad=4*k;
 cv.width=Math.ceil(w+pad*2);cv.height=Math.ceil(lh*lines.length+pad*2);
 x=cv.getContext('2d');x.font=font;x.fillStyle=a.color;x.textBaseline='top';
 lines.forEach(function(l,i){x.fillText(l,pad,pad+i*lh)});
 var b=await C.toBlob(cv,'image/png');
 return{bytes:new Uint8Array(await b.arrayBuffer()),w:cv.width/k,h:cv.height/k};
}
function clearWhite(cv){
 var x=cv.getContext('2d'),d=x.getImageData(0,0,cv.width,cv.height),a=d.data;
 for(var i=0;i<a.length;i+=4){var l=(a[i]+a[i+1]+a[i+2])/3;if(l>232)a[i+3]=0;else if(l>170)a[i+3]=Math.min(a[i+3],Math.round((232-l)*255/62))}
 x.putImageData(d,0,0);return cv;
}

/* ---------- shell ---------- */
var ICON={
 annotate:'<path d="M4 20l4-1L18 9l-3-3L5 16z"/><path d="M14 5l3 3"/>',
 del:'<path d="M5 7h14M9 7V5h6v2M7 7l1 13h8l1-13"/>',
 order:'<path d="M8 4v16M8 4L5 7M8 4l3 3M16 20V4M16 20l-3-3M16 20l3-3"/>',
 rot:'<path d="M20 12a8 8 0 1 1-3.2-6.4"/><path d="M20 4v5h-5"/>',
 num:'<circle cx="12" cy="12" r="8.5"/><path d="M10.5 9.5L12 8.5v7"/>',
 wm:'<path d="M12 3.5s6 6.2 6 10a6 6 0 0 1-12 0c0-3.8 6-10 6-10z"/>',
 sign:'<path d="M3 17c4.5 0 5-9 8-9s2.2 6.5 4 6.5S18 11 21 11"/>',
 prot:'<rect x="5" y="10" width="14" height="10" rx="2"/><path d="M8 10V8a4 4 0 0 1 8 0v2"/>',
 imgs:'<rect x="3" y="4" width="18" height="16" rx="2"/><circle cx="8.5" cy="9.5" r="1.4"/><path d="M4.5 17.5l5-5 3.5 3.5 2.5-2 4 3.5"/>',
 text:'<path d="M6.5 3h7l4 4v14h-11z"/><path d="M13.5 3v4h4"/><path d="M9 12h6M9 16h4"/>',
 cmp:'<path d="M12 3v18"/><path d="M8 7.5L4.5 12 8 16.5"/><path d="M16 7.5l3.5 4.5-3.5 4.5"/>',
 xls:'<rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 10h18M9 10v10M15 10v10"/>',
 ppt:'<rect x="3" y="4" width="18" height="12" rx="2"/><path d="M12 16v4M8.5 20h7"/>'};
function icon(k){return '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">'+(ICON[k]||'')+'</svg>'}
var TOOLS=[['annotate','t1','t1d'],['del','t2','t2d'],['order','t3','t3d'],['rot','t4','t4d'],['num','t5','t5d'],['wm','t6','t6d'],['sign','t7','t7d'],['prot','t8','t8d'],['imgs','t9','t9d'],['text','t10','t10d'],['cmp','t11','t11d'],['xls','t12','t12d'],['ppt','t13','t13d']];
var sheet,bodyEl,titleEl,lastCtx=null,lastFile=null;
function buildSheet(){
 sheet=h('div','pt-sheet hide');sheet.id='ptSheet';sheet.setAttribute('role','dialog');sheet.setAttribute('aria-modal','true');
 var bar=h('div','pt-bar');
 var back=btn('‹','pt-ic');back.id='ptBack';back.setAttribute('aria-label',t('back'));
 titleEl=h('h2','pt-h');titleEl.id='ptTitle';titleEl.textContent=t('title');
 var close=btn('✕','pt-ic');close.id='ptClose';close.setAttribute('aria-label',t('close'));
 bar.appendChild(back);bar.appendChild(titleEl);bar.appendChild(close);
 bodyEl=h('div','pt-body');
 sheet.appendChild(bar);sheet.appendChild(bodyEl);document.body.appendChild(sheet);
 close.addEventListener('click',closeSheet);
 back.addEventListener('click',grid);
}
function openSheet(){buildSheetIfNeeded();sheet.classList.remove('hide');document.documentElement.classList.add('pt-lock');grid()}
function buildSheetIfNeeded(){if(!sheet)buildSheet()}
function closeSheet(){if(!sheet)return;sheet.classList.add('hide');document.documentElement.classList.remove('pt-lock');bodyEl.innerHTML='';titleEl.textContent=t('title')}
function refreshStrings(){if(!sheet)return;titleEl.textContent=t('title');var b=sheet.querySelector('#ptBack'),c=sheet.querySelector('#ptClose');if(b)b.setAttribute('aria-label',t('back'));if(c)c.setAttribute('aria-label',t('close'))}
function pickFile(cb){
 var f=h('input');f.type='file';f.accept='application/pdf,.pdf';f.style.display='none';
 f.addEventListener('change',function(){var x=f.files&&f.files[0];try{f.remove()}catch(e){};if(x)cb(x)});
 document.body.appendChild(f);f.click();
}
function progBar(v){
 var box=h('div','pt-prog'),i=h('i'),p=h('p','pt-note');box.appendChild(i);v.appendChild(p);
 return{set:function(f){i.style.width=Math.round(Math.max(0,Math.min(1,f))*100)+'%'},msg:function(m){p.textContent=m}};
}
function resultBox(v,name,blob,noAuto){
 [].forEach.call(v.querySelectorAll('.pt-res'),function(n){n.remove()});
 var box=h('div','pt-res');
 box.appendChild(pNote(t('saved')+': '+name+' · '+fmt(blob.size),'ok'));
 var b=btn('⬇ '+t('dl2'),'pri');b.addEventListener('click',function(){C.dl({name:name,blob:blob})});
 box.appendChild(b);v.appendChild(box);if(!noAuto)C.dl({name:name,blob:blob});
}
async function runTask(v,fn){
 if(v.getAttribute('data-busy'))return;
 v.setAttribute('data-busy','1');
 [].forEach.call(v.querySelectorAll('.pt-prog,.pt-err'),function(n){n.remove()});
 var pr=progBar(v);
 try{await fn(pr)}catch(e){console.error(e);var p=pNote(t('fail')+(e&&e.message?e.message:e),'bad');p.className='pt-note pt-err bad';v.appendChild(p)}
 v.removeAttribute('data-busy');
}
function fileRow(v,c,onChange){
 var w=h('div','pt-file');
 var ic=h('div','pt-fico','PDF');
 var nm=h('div','pt-fnm');nm.innerHTML='<b>'+esc(c.file.name)+'</b><small>'+fmt(c.file.size)+' · '+c.N+' '+t('pg')+(c.enc?' · 🔒 '+t('pg'):'')+'</small>';
 var ch=btn(t('change'),'pt-sm');ch.addEventListener('click',onChange||chooseFile);
 w.appendChild(ic);w.appendChild(nm);w.appendChild(ch);v.appendChild(w);
 if(c.enc)v.appendChild(pNote(t('lockNote'),'warn'));
}
function chooseFile(){pickFile(function(f){lastFile=f;lastCtx=null;tool(currentTool)})}
var currentTool=null;
function grid(){
 currentTool=null;if(!bodyEl)return;
 titleEl.textContent=t('title');bodyEl.innerHTML='';
 var wrap=h('div','pt-grid');
 TOOLS.forEach(function(x){
  var b=h('button','pt-tool-b');
  b.innerHTML='<span class="pt-ti">'+icon(x[0])+'</span><b>'+esc(t(x[1]))+'</b><small>'+esc(t(x[2]))+'</small>';
  b.addEventListener('click',function(){tool(x[0])});
  wrap.appendChild(b);
 });
 bodyEl.appendChild(wrap);
 bodyEl.appendChild(pNote(t('local')));
}
async function tool(id){
 currentTool=id;if(!bodyEl)return;
 var meta=TOOLS.filter(function(x){return x[0]==id})[0]||TOOLS[0];
 titleEl.textContent=t(meta[1]);
 bodyEl.innerHTML='';
 var v=h('div','pt-tool');bodyEl.appendChild(v);
 if(!lastFile){
  var b=btn(t('pick'),'pri pt-big');b.addEventListener('click',chooseFile);
  v.appendChild(pNote(t('need')));v.appendChild(b);return;
 }
 var st=pNote(t('loading'));
 if(!lastCtx||lastCtx.file!==lastFile){
  v.appendChild(st);
  try{lastCtx=await openFile(lastFile,function(m){st.textContent=m})}
  catch(e){st.textContent=t('fail')+(e&&e.message?e.message:e);st.className='pt-note bad';var b2=btn(t('pick'),'pri');b2.addEventListener('click',chooseFile);v.appendChild(b2);return}
  st.remove();
 }
 var c=lastCtx;
 fileRow(v,c);
 var host=h('div','pt-host');v.appendChild(host);
 TOOLRUN[id](host,v,c);
}

/* ---------- page thumbnails ---------- */
async function thumbs(hostEl,c,cap,onCell,prog){
 var gridEl=h('div','pt-thumbs');hostEl.appendChild(gridEl);
 var n=Math.min(c.N,cap||60),dpr=Math.min(2,window.devicePixelRatio||1);
 for(var p=1;p<=n;p++){
  var cell=h('div','pt-th');cell.dataset.p=p;
  var pg=await c.pj.getPage(p),vp=pg.getViewport({scale:1});
  var cv=await C.pdfRender(c.pj,p,Math.min(1.6,120/vp.width*dpr));
  cv.className='pt-thimg';cell.appendChild(cv);
  cell.appendChild(h('span','pt-thn',String(p)));
  gridEl.appendChild(cell);
  if(onCell)onCell(cell,p);
  if(prog)prog(p/n);
 }
 if(c.N>n)hostEl.appendChild(pNote(t('range')+': '+n+' '+t('of')+' '+c.N));
 return gridEl;
}
var TOOLRUN={};

/* ---------- 1. edit & annotate ---------- */
TOOLRUN.annotate=function(host,v,c){
 var anns=[],pno=1,mode='pen',color='#b8453a',w=2,stg=null,tok=0,tapPt=null;
 var nav=h('div','pt-nav'),prev=btn('‹','pt-sm'),lbl=h('span','pt-navl'),next=btn('›','pt-sm');
 nav.appendChild(prev);nav.appendChild(lbl);nav.appendChild(next);
 var stageHost=h('div','pt-stagehost');
 var toolsRow=h('div','pt-tools');
 var mPen=btn(t('pen'),'pt-tg on'),mHl=btn(t('hl'),'pt-tg'),mTxt=btn(t('txt'),'pt-tg');
 function setMode(m){mode=m;[mPen,mHl,mTxt].forEach(function(b){b.classList.remove('on')});(m=='pen'?mPen:m=='rect'?mHl:mTxt).classList.add('on')}
 mPen.addEventListener('click',function(){setMode('pen')});mHl.addEventListener('click',function(){setMode('rect')});mTxt.addEventListener('click',function(){setMode('text')});
 var colorBox=h('div','pt-colors');
 ['#b8453a','#1f6f6b','#1b3a8f','#111111','#d18a00'].forEach(function(cc){
  var b=btn('','pt-c');b.style.background=cc;if(cc==color)b.classList.add('on');
  b.addEventListener('click',function(){color=cc;[].forEach.call(colorBox.children,function(n){n.classList.remove('on')});b.classList.add('on')});
  colorBox.appendChild(b)});
 var thk=selBox([['1','1'],[2,'2'],[4,'4'],[7,'7']],2);thk.className='pt-mini';
 thk.addEventListener('change',function(){w=+thk.value});
 var undo=btn(t('undo'),'pt-sm'),clr=btn(t('clear'),'pt-sm');
 undo.addEventListener('click',function(){for(var i=anns.length-1;i>=0;i--){if(anns[i].page==pno){anns.splice(i,1);break}}drawAnns(stg,anns,pno)});
 clr.addEventListener('click',function(){anns=anns.filter(function(a){return a.page!=pno});drawAnns(stg,anns,pno)});
 toolsRow.appendChild(mPen);toolsRow.appendChild(mHl);toolsRow.appendChild(mTxt);toolsRow.appendChild(colorBox);toolsRow.appendChild(thk);toolsRow.appendChild(undo);toolsRow.appendChild(clr);
 var tPanel=h('div','pt-tpanel hide');
 var ta=h('textarea');ta.className='pt-ta';ta.rows=2;ta.placeholder=t('txtPh');
 var tAdd=btn(t('addTxt'),'pri pt-sm');
 tPanel.appendChild(ta);tPanel.appendChild(tAdd);
 var run=btn(t('apply'),'pri pt-big');
 v.appendChild(nav);v.appendChild(stageHost);v.appendChild(toolsRow);v.appendChild(tPanel);v.appendChild(pNote(t('drawHere')));v.appendChild(run);
 prev.addEventListener('click',function(){if(pno>1){pno--;redraw()}});
 next.addEventListener('click',function(){if(pno<c.N){pno++;redraw()}});
 async function redraw(){
  var my=++tok;lbl.textContent=t('pg')+' '+pno+' '+t('of')+' '+c.N;stageHost.innerHTML='';
  var s=await makeStage(stageHost,c,pno);if(my!=tok)return;
  stg=s;drawAnns(stg,anns,pno);bind();
 }
 function bind(){
  var live=null;
  stg.ink.addEventListener('pointerdown',function(ev){
   ev.preventDefault();if(!stg)return;
   var pt=ptOf(stg,ev);
   if(mode=='text'){tapPt=pt;tPanel.classList.remove('hide');try{ta.focus()}catch(e){}return}
   try{stg.ink.setPointerCapture(ev.pointerId)}catch(e){}
   if(mode=='pen')live={kind:'ink',page:pno,color:color,w:w,pts:[[pt.x,pt.y]]};
   else live={kind:'rect',page:pno,color:color,x:pt.x,y:pt.y,w:0,h:0,_x0:pt.x,_y0:pt.y};
   stg.ink.addEventListener('pointermove',move);stg.ink.addEventListener('pointerup',up);stg.ink.addEventListener('pointercancel',up);
  });
  function move(ev){
   if(!live)return;var pt=ptOf(stg,ev);
   if(live.kind=='ink')live.pts.push([pt.x,pt.y]);
   else{live.x=Math.min(live._x0,pt.x);live.y=Math.min(live._y0,pt.y);live.w=Math.abs(pt.x-live._x0);live.h=Math.abs(pt.y-live._y0)}
   drawAnns(stg,anns.concat([live]),pno);
  }
  function up(){
   stg.ink.removeEventListener('pointermove',move);stg.ink.removeEventListener('pointerup',up);stg.ink.removeEventListener('pointercancel',up);
   if(live){
    if(live.kind=='ink'){if(live.pts.length==1)live.pts.push([live.pts[0][0],live.pts[0][1]]);anns.push(live)}
    else if(live.w>2&&live.h>2){delete live._x0;delete live._y0;anns.push(live)}
    live=null;drawAnns(stg,anns,pno);
   }
  }
 }
 tAdd.addEventListener('click',function(){
  var txt=ta.value;if(!txt||!tapPt)return;
  anns.push({kind:'text',page:pno,x:tapPt.x,y:tapPt.y,size:12,text:txt,color:color});
  ta.value='';tPanel.classList.add('hide');drawAnns(stg,anns,pno);
 });
 run.addEventListener('click',function(){
  if(!anns.length){v.appendChild(pNote(t('need'),'bad'));return}
  runTask(v,async function(pr){
   pr.msg(t('working'));pr.set(.05);
   var doc=await buildDoc(c,allPages(c),function(f){pr.set(.05+f*.4)});
   var pages=doc.getPages();
   for(var i=0;i<anns.length;i++){
    var a=anns[i],pg=pages[a.page-1];if(!pg)continue;
    if(a.kind=='ink'&&a.pts.length>1){
     for(var k=1;k<a.pts.length;k++)pg.drawLine({start:{x:a.pts[k-1][0],y:a.pts[k-1][1]},end:{x:a.pts[k][0],y:a.pts[k][1]},thickness:a.w,color:hex2rgb(a.color),lineCap:1});
    }else if(a.kind=='rect'){
     pg.drawRectangle({x:a.x,y:a.y,width:a.w,height:a.h,color:hex2rgb(a.color),opacity:.3,borderWidth:0});
    }else if(a.kind=='text'){
     var im=await textPng(a),emb=await doc.embedPng(im.bytes);
     pg.drawImage(emb,{x:a.x,y:a.y-im.h,width:im.w,height:im.h});
    }
    pr.set(.45+.5*(i+1)/anns.length);
   }
   resultBox(v,dlName(c,'-annotated','pdf'),await pdfBlob(doc));
  });
 });
 redraw();
};

/* ---------- 2. delete pages ---------- */
TOOLRUN.del=function(host,v,c){
 var chosen={},gridHost=h('div','pt-thost');
 var fieldIn=inp('text','',{inputmode:'numeric',placeholder:'1-3,5'});
 var selCount=h('p','pt-note');selCount.textContent=t('selN')+'0';
 var all=btn(t('selAll'),'pt-sm'),none=btn(t('selNone'),'pt-sm'),run=btn(t('delBtn'),'pri pt-big');
 function count(){selCount.textContent=t('selN')+Object.keys(chosen).length}
 v.appendChild(gridHost);v.appendChild(rowOf(all,none));v.appendChild(field(t('pagesField'),fieldIn));v.appendChild(selCount);v.appendChild(run);
 thumbs(gridHost,c,60,function(cell,p){
  cell.addEventListener('click',function(){
   if(chosen[p]){delete chosen[p];cell.classList.remove('sel')}else{chosen[p]=1;cell.classList.add('sel')}
   count();
  });
 });
 all.addEventListener('click',function(){[].forEach.call(gridHost.querySelectorAll('.pt-th'),function(cell){chosen[cell.dataset.p]=1;cell.classList.add('sel')});count()});
 none.addEventListener('click',function(){chosen={};[].forEach.call(gridHost.querySelectorAll('.pt-th'),function(cell){cell.classList.remove('sel')});count()});
 run.addEventListener('click',function(){
  var set={};
  Object.keys(chosen).forEach(function(p){set[p]=1});
  (C.parsePages(fieldIn.value,c.N)||[]).forEach(function(p){set[p]=1});
  var kill=Object.keys(set).map(Number).sort(function(a,b){return a-b});
  if(!kill.length){v.appendChild(pNote(t('selN')+'0','bad'));return}
  if(kill.length>=c.N){v.appendChild(pNote(t('delNeed'),'bad'));return}
  var keep=allPages(c).filter(function(p){return !set[p]});
  runTask(v,async function(pr){
   pr.msg(t('working'));
   var doc=await buildDoc(c,keep,function(f){pr.set(f)});
   resultBox(v,dlName(c,'-pages','pdf'),await pdfBlob(doc));
  });
 });
};

/* ---------- 3. reorder pages ---------- */
TOOLRUN.order=function(host,v,c){
 var order=allPages(c),list=h('div','pt-order');
 var fieldIn=inp('text',order.join(','),{inputmode:'numeric'});
 var rev=btn(t('rev'),'pt-sm'),run=btn(t('apply'),'pri pt-big');
 function paint(){
  list.innerHTML='';
  order.forEach(function(p,i){
   var r=h('div','pt-orow'),up=btn('▲','pt-sm'),dn=btn('▼','pt-sm');
   r.appendChild(h('span','pt-onum',String(p)));
   up.disabled=i==0;dn.disabled=i==order.length-1;
   up.addEventListener('click',function(){var x=order[i-1];order[i-1]=order[i];order[i]=x;paint()});
   dn.addEventListener('click',function(){var x=order[i+1];order[i+1]=order[i];order[i]=x;paint()});
   r.appendChild(up);r.appendChild(dn);list.appendChild(r);
  });
  fieldIn.value=order.join(',');
 }
 rev.addEventListener('click',function(){order.reverse();paint()});
 fieldIn.addEventListener('change',function(){
  var p=C.parsePages(fieldIn.value,c.N);
  if(!p||p.length!=c.N){v.appendChild(pNote(t('orderBad'),'bad'));fieldIn.value=order.join(',');return}
  order=p;paint();
 });
 run.addEventListener('click',function(){
  runTask(v,async function(pr){
   pr.msg(t('working'));
   var doc=await buildDoc(c,order,function(f){pr.set(f)});
   resultBox(v,dlName(c,'-ordered','pdf'),await pdfBlob(doc));
  });
 });
 v.appendChild(list);v.appendChild(field(t('orderField'),fieldIn));v.appendChild(rev);v.appendChild(run);paint();
};

/* ---------- 4. rotate ---------- */
TOOLRUN.rot=function(host,v,c){
 var ang=selBox([['90','90°'],['180','180°'],['270','270°']],'90');
 var scope=selBox([['all',t('all')],['range',t('range')]],'all');
 var fieldIn=inp('text','',{inputmode:'numeric',placeholder:'1-3,5'});
 var fw=field(t('pagesField'),fieldIn);fw.classList.add('hide');
 var run=btn(t('apply'),'pri pt-big');
 scope.addEventListener('change',function(){fw.classList.toggle('hide',scope.value!='all')});
 run.addEventListener('click',function(){
  var sel=scope.value=='all'?allPages(c):C.parsePages(fieldIn.value,c.N);
  if(!sel){v.appendChild(pNote(t('nopg'),'bad'));return}
  runTask(v,async function(pr){
   pr.msg(t('working'));
   var doc=await buildDoc(c,allPages(c),function(f){pr.set(f*.9)});
   var pages=doc.getPages(),d=+ang.value;
   sel.forEach(function(p){var pg=pages[p-1];if(pg)pg.setRotation(PDFLib.degrees(((pg.getRotation().angle||0)+d)%360))});
   pr.set(1);
   resultBox(v,dlName(c,'-rotated','pdf'),await pdfBlob(doc));
  });
 });
 v.appendChild(field(t('angle'),ang));v.appendChild(field(t('pagesField'),scope));v.appendChild(fw);v.appendChild(run);
};

/* ---------- 5. page numbers ---------- */
TOOLRUN.num=function(host,v,c){
 var pos=selBox([['bc','↓'],['br','↘'],['bl','↙'],['tc','↑'],['tr','↗'],['tl','↖']],'bc');
 var fmtSel=selBox([['n','1'],['nN','1 / 12'],['dash','- 1 -'],['pg','Page 1 of 12']],'n');
 var startIn=inp('text','1',{inputmode:'numeric'}),sizeIn=inp('text','11',{inputmode:'numeric'});
 var skip=h('input');skip.type='checkbox';
 var skipW=h('label','pt-f'),s1=h('span');s1.textContent=t('skip1');skipW.appendChild(s1);skipW.appendChild(skip);
 var fieldIn=inp('text','',{inputmode:'numeric',placeholder:'1-3,5'});
 var run=btn(t('apply'),'pri pt-big');
 run.addEventListener('click',function(){
  var sel=C.parsePages(fieldIn.value,c.N)||allPages(c);
  runTask(v,async function(pr){
   pr.msg(t('working'));
   var doc=await buildDoc(c,allPages(c),function(f){pr.set(f*.85)});
   var font=await doc.embedFont(PDFLib.StandardFonts.Helvetica),pages=doc.getPages();
   var n0=Math.max(1,+startIn.value||1),size=Math.max(6,Math.min(30,+sizeIn.value||11)),total=sel.length,idx=0;
   sel.forEach(function(p){
    var pg=pages[p-1];if(!pg)return;
    if(skip.checked&&idx==0){idx++;return}
    var n=n0+idx;idx++;
    var last=n0+total-1;
    var s=fmtSel.value=='nN'?n+' / '+last:fmtSel.value=='dash'?'- '+n+' -':fmtSel.value=='pg'?'Page '+n+' of '+last:String(n);
    var tw=font.widthOfTextAtSize(s,size),W=pg.getWidth(),H=pg.getHeight(),m=26,x,y,vc=pos.value;
    x=vc=='br'||vc=='tr'?W-m-tw:vc=='bl'||vc=='tl'?m:(W-tw)/2;
    y=vc.charAt(0)=='t'?H-m-size:m;
    pg.drawText(s,{x:x,y:y,size:size,font:font,color:PDFLib.rgb(.12,.12,.12)});
   });
   pr.set(1);
   resultBox(v,dlName(c,'-numbered','pdf'),await pdfBlob(doc));
  });
 });
 v.appendChild(field(t('pos'),pos));v.appendChild(field(t('fmtLbl'),fmtSel));
 v.appendChild(rowOf(field(t('start'),startIn),field(t('sz'),sizeIn)));
 v.appendChild(skipW);v.appendChild(field(t('pagesField'),fieldIn));v.appendChild(run);
};

/* ---------- 6. watermark ---------- */
TOOLRUN.wm=function(host,v,c){
 var txt=inp('text','',{placeholder:t('wmText')});
 var sizeIn=inp('text','55',{inputmode:'numeric'});
 var opIn=selBox([['0.1','10%'],['0.18','18%'],['0.28','28%'],['0.4','40%']],'0.18');
 var angIn=selBox([['45','45°'],['-45','-45°'],['0','0°'],['90','90°']],'45');
 var col=selBox([['#888888','#888888'],['#b8453a','#b8453a'],['#1f6f6b','#1f6f6b'],['#111111','#111111']],'#888888');
 var fieldIn=inp('text','',{inputmode:'numeric',placeholder:'1-3,5'});
 var run=btn(t('apply'),'pri pt-big');
 async function stampPng(text,color){
  var px=140,cv=document.createElement('canvas'),x=cv.getContext('2d'),font='600 '+px+'px '+FONT;
  x.font=font;var lines=String(text).split('\n'),w=0;
  lines.forEach(function(l){w=Math.max(w,x.measureText(l).width)});
  cv.width=Math.ceil(w+px*.4);cv.height=Math.ceil(px*1.4*lines.length+px*.2);
  x=cv.getContext('2d');x.font=font;x.fillStyle=color;x.textBaseline='top';
  lines.forEach(function(l,i){x.fillText(l,px*.2,px*.1+i*px*1.4)});
  var b=await C.toBlob(cv,'image/png');return new Uint8Array(await b.arrayBuffer());
 }
 run.addEventListener('click',function(){
  var text=txt.value||t('wmText'),sel=C.parsePages(fieldIn.value,c.N)||allPages(c);
  runTask(v,async function(pr){
   pr.msg(t('working'));
   var doc=await buildDoc(c,allPages(c),function(f){pr.set(f*.7)});
   var emb=await doc.embedPng(await stampPng(text,col.value)),pages=doc.getPages();
   var rad=+angIn.value*Math.PI/180,ca=Math.cos(rad),sa=Math.sin(rad),op=+opIn.value;
   sel.forEach(function(p){
    var pg=pages[p-1];if(!pg)return;
    var W=pg.getWidth(),H=pg.getHeight(),w=W*(+sizeIn.value||55)/100,h=w*emb.height/emb.width;
    var x=W/2-(w/2)*ca+(h/2)*sa,y=H/2-(w/2)*sa-(h/2)*ca;
    pg.drawImage(emb,{x:x,y:y,width:w,height:h,rotate:PDFLib.degrees(+angIn.value),opacity:op});
   });
   pr.set(1);
   resultBox(v,dlName(c,'-watermark','pdf'),await pdfBlob(doc));
  });
 });
 v.appendChild(field(t('wmText'),txt));
 v.appendChild(rowOf(field(t('sz')+' %',sizeIn),field(t('op'),opIn)));
 v.appendChild(rowOf(field(t('wmAng'),angIn),field(t('color'),col)));
 v.appendChild(field(t('pagesField'),fieldIn));v.appendChild(run);
};

/* ---------- 7. sign ---------- */
function pickAny(accept,cb){
 var f=h('input');f.type='file';f.accept=accept;f.style.display='none';
 f.addEventListener('change',function(){var x=f.files&&f.files[0];try{f.remove()}catch(e){};if(x)cb(x)});
 document.body.appendChild(f);f.click();
}
TOOLRUN.sign=function(host,v,c){
 var sig=null,pno=1,place=null,sizePct=28,stg=null,tok=0;
 var padWrap=h('div','pt-padwrap');
 var pad=h('canvas');pad.className='pt-pad';pad.width=600;pad.height=220;
 padWrap.appendChild(pad);
 var padCtl=rowOf();
 var clearB=btn(t('signClear'),'pt-sm'),upB=btn(t('signUp'),'pt-sm');
 padCtl.appendChild(clearB);padCtl.appendChild(upB);
 var nav=h('div','pt-nav'),prev=btn('‹','pt-sm'),lbl=h('span','pt-navl'),next=btn('›','pt-sm');
 nav.appendChild(prev);nav.appendChild(lbl);nav.appendChild(next);
 var stageHost=h('div','pt-stagehost');
 var sizeIn=inp('text','28',{inputmode:'numeric'});
 var run=btn(t('apply'),'pri pt-big');
 v.appendChild(h('p','pt-note',t('signDraw')+':'));
 v.appendChild(padWrap);v.appendChild(padCtl);
 v.appendChild(nav);v.appendChild(stageHost);
 v.appendChild(rowOf(field(t('signSize')+' %',sizeIn)));
 v.appendChild(pNote(t('tapPlace')));v.appendChild(run);
 var px=pad.getContext('2d'),drawing=false,last=null;
 px.fillStyle='#fff';px.fillRect(0,0,pad.width,pad.height);
 px.lineWidth=5;px.lineCap='round';px.lineJoin='round';px.strokeStyle='#111';
 function padPt(ev){var r=pad.getBoundingClientRect();return{x:(ev.clientX-r.left)*pad.width/r.width,y:(ev.clientY-r.top)*pad.height/r.height}}
 pad.addEventListener('pointerdown',function(ev){ev.preventDefault();drawing=true;last=padPt(ev);try{pad.setPointerCapture(ev.pointerId)}catch(e){}});
 pad.addEventListener('pointermove',function(ev){if(!drawing)return;var p=padPt(ev);px.beginPath();px.moveTo(last.x,last.y);px.lineTo(p.x,p.y);px.stroke();last=p});
 ['pointerup','pointercancel','pointerleave'].forEach(function(n){pad.addEventListener(n,function(){if(!drawing)return;drawing=false;snap()})});
 async function snap(){
  var d=px.getImageData(0,0,pad.width,pad.height).data,ink=false;
  for(var i=0;i<d.length;i+=4){if(d[i]<200||d[i+1]<200||d[i+2]<200){ink=true;break}}
  if(!ink)return;
  var c2=document.createElement('canvas');c2.width=pad.width;c2.height=pad.height;
  c2.getContext('2d').drawImage(pad,0,0);
  clearWhite(c2);
  var b=await C.toBlob(c2,'image/png');
  sig=new Uint8Array(await b.arrayBuffer());
  paint();
  try{if(stg)stg.wrap.scrollIntoView({block:'center'})}catch(e){}
 }
 clearB.addEventListener('click',function(){px.fillStyle='#fff';px.fillRect(0,0,pad.width,pad.height);sig=null;place=null;paint()});
 upB.addEventListener('click',function(){
  pickAny('image/*',async function(f){
   var b=await C.canvasFromBlob(f);
   var k=Math.min(1,600/Math.max(b.width,b.height));
   var c2=document.createElement('canvas');c2.width=Math.round(b.width*k);c2.height=Math.round(b.height*k);
   c2.getContext('2d').drawImage(b,0,0,c2.width,c2.height);
   clearWhite(c2);
   var bb=await C.toBlob(c2,'image/png');
   sig=new Uint8Array(await bb.arrayBuffer());place=null;paint();
  });
 });
 prev.addEventListener('click',function(){if(pno>1){pno--;redraw()}});
 next.addEventListener('click',function(){if(pno<c.N){pno++;redraw()}});
 sizeIn.addEventListener('change',function(){sizePct=Math.max(8,Math.min(80,+sizeIn.value||28));paint()});
 function paint(){
  if(!stg)return;
  drawAnns(stg,[],pno);
  if(!sig||!place)return;
  var im=new Image(),u=URL.createObjectURL(new Blob([sig],{type:'image/png'}));
  im.onload=function(){
   var k=stg.scale,W=stg.pw*sizePct/100,H=W*im.height/im.width;
   stg.cx.globalAlpha=.95;
   stg.cx.drawImage(im,(place.x-W/2)*k,(stg.ph-place.y-H/2)*k,W*k,H*k);
   stg.cx.globalAlpha=1;URL.revokeObjectURL(u);
  };
  im.src=u;
 }
 async function redraw(){
  var my=++tok;lbl.textContent=t('pg')+' '+pno+' '+t('of')+' '+c.N;stageHost.innerHTML='';
  var s=await makeStage(stageHost,c,pno);if(my!=tok)return;
  stg=s;
  stg.ink.addEventListener('pointerdown',function(ev){
   ev.preventDefault();var pt=ptOf(stg,ev);place={x:pt.x,y:pt.y};paint();
  });
  paint();
 }
 run.addEventListener('click',function(){
  if(!sig){v.appendChild(pNote(t('noImg'),'bad'));return}
  if(!place){v.appendChild(pNote(t('tapPlace'),'bad'));return}
  runTask(v,async function(pr){
   pr.msg(t('working'));
   var doc=await buildDoc(c,allPages(c),function(f){pr.set(f*.9)});
   var pg=doc.getPages()[pno-1];if(!pg)throw new Error(t('nopg'));
   var emb=await doc.embedPng(sig),W=pg.getWidth()*sizePct/100,H=W*emb.height/emb.width;
   pg.drawImage(emb,{x:place.x-W/2,y:place.y-H/2,width:W,height:H});
   pr.set(1);
   resultBox(v,dlName(c,'-signed','pdf'),await pdfBlob(doc));
  });
 });
 redraw();
};

/* ---------- 8. protect with password ---------- */
TOOLRUN.prot=function(host,v,c){
 var p1=inp('password',null,{autocomplete:'new-password',placeholder:'••••••••'}),
     p2=inp('password',null,{autocomplete:'new-password',placeholder:'••••••••'});
 var ap=h('input');ap.type='checkbox';ap.checked=true;
 var ac=h('input');ac.type='checkbox';ac.checked=true;
 var apW=h('label','pt-f'),acW=h('label','pt-f');
 var s1=h('span');s1.textContent=t('allowPrint');apW.appendChild(s1);apW.appendChild(ap);
 var s2=h('span');s2.textContent=t('allowCopy');acW.appendChild(s2);acW.appendChild(ac);
 var run=btn(t('apply'),'pri pt-big');
 run.addEventListener('click',function(){
  var err=null;
  if((p1.value||'').length<8)err=t('pwShort');
  else if(p1.value!==p2.value)err=t('pwBad');
  if(err){v.appendChild(pNote(err,'bad'));return}
  runTask(v,async function(pr){
   pr.msg(t('working'));
   var doc=await buildDoc(c,allPages(c),function(f){pr.set(f*.6)});
   var bytes=await doc.save();
   await C.lib('pdfenc');
   pr.set(.8);
   var out=await window.PDFEncrypt.encryptPDF(new Uint8Array(bytes),p1.value,{allowPrinting:ap.checked,allowCopying:ac.checked});
   pr.set(1);
   p1.value='';p2.value='';
   resultBox(v,dlName(c,'-protected','pdf'),new Blob([out],{type:'application/pdf'}));
  });
 });
 v.appendChild(field(t('pw'),p1));v.appendChild(field(t('pw2'),p2));
 v.appendChild(apW);v.appendChild(acW);v.appendChild(pNote(t('pwNote')));v.appendChild(run);
};

/* ---------- 9. extract images ---------- */
function imgDataToCanvas(o){
 var w=o.width,h=o.height,d=o.data,kind=o.kind,IK=pdfjsLib.ImageKind||{},cv=document.createElement('canvas');
 cv.width=w;cv.height=h;
 var x=cv.getContext('2d'),id=x.createImageData(w,h),a=id.data,i,n;
 if(o.bitmap){x.drawImage(o.bitmap,0,0);return cv}
 if(!d||!w||!h)return null;
 if(kind===IK.GRAYSCALE_1BPP){
  for(i=0;i<h;i++)for(var j=0;j<w;j++){n=i*w+j;var bit=(d[(i*((w+7)>>3))+(j>>3)]>>(7-(j&7)))&1;a[n*4]=a[n*4+1]=a[n*4+2]=bit?255:0;a[n*4+3]=255}
 }else if(kind===IK.RGBA_32BPP||d.length==w*h*4){
  id.data.set(d);return cv;
 }else if(d.length>=w*h*3){
  for(i=0,n=0;i<w*h;i++){a[i*4]=d[n++];a[i*4+1]=d[n++];a[i*4+2]=d[n++];a[i*4+3]=255}
 }else return null;
 x.putImageData(id,0,0);return cv;
}
TOOLRUN.imgs=function(host,v,c){
 var run=btn(t('apply'),'pri pt-big');
 v.appendChild(pNote(t('imgHint')));v.appendChild(run);
 run.addEventListener('click',function(){
  runTask(v,async function(pr){
   await C.lib('pdf');
   var OPS=pdfjsLib.OPS,out=[],seen={},n=0;
   for(var p=1;p<=c.N;p++){
    pr.msg(t('working')+' · '+t('pg')+' '+p+'/'+c.N);
    var pg=await c.pj.getPage(p),ops=await pg.getOperatorList();
    for(var i=0;i<ops.fnArray.length;i++){
     var fn=ops.fnArray[i],args=ops.argsArray[i],obj=null,key=null;
     if(fn===OPS.paintImageXObject){key=args[0];try{obj=pg.objs.get(key)}catch(e){}}
     else if(fn===OPS.paintInlineImageXObject){obj=args[0];key='inline'+p+'_'+i}
     if(!obj)continue;
     if(seen[key])continue;seen[key]=1;
     var cv=imgDataToCanvas(obj);if(!cv||cv.width<8||cv.height<8)continue;
     var b=await C.toBlob(cv,'image/png');n++;
     out.push({name:'image-'+String(n).padStart(3,'0')+'-p'+p+'.png',blob:b});
    }
    pr.set(p/c.N*.9);
   }
   if(!out.length){v.appendChild(pNote(t('imgNone'),'bad'));pr.set(1);return}
   pr.msg(out.length+' '+t('imgsN'));
   var blob=out.length==1?out[0].blob:await C.zipOf(out,true);
   resultBox(v,out.length==1?out[0].name:dlName(c,'-images','zip'),blob);
  });
 });
};

/* ---------- 10. extract text ---------- */
TOOLRUN.text=function(host,v,c){
 var fieldIn=inp('text','',{inputmode:'numeric',placeholder:'1-3,5'});
 var run=btn(t('apply'),'pri pt-big');
 v.appendChild(field(t('pagesField'),fieldIn));v.appendChild(run);
 run.addEventListener('click',function(){
  var sel=C.parsePages(fieldIn.value,c.N)||allPages(c);
  runTask(v,async function(pr){
   var txt=[];
   for(var i=0;i<sel.length;i++){
    var ls=await C.pdfLines(c.pj,sel[i]);
    txt.push('--- '+t('pg')+' '+sel[i]+' ---\n'+ls.map(function(L){return L.t}).join('\n'));
    pr.set((i+1)/sel.length);pr.msg(t('working')+' '+t('pg')+' '+(i+1)+'/'+sel.length);
   }
   var body='\ufeff'+txt.join('\n\n');
   resultBox(v,dlName(c,'','txt'),new Blob([body],{type:'text/plain;charset=utf-8'}));
  });
 });
};

/* ---------- 11. compress ---------- */
TOOLRUN.cmp=function(host,v,c){
 var mode=selBox([['loss',t('lossless')],['raster',t('raster')]],'loss');
 var q=selBox([['0.4','40%'],['0.55','55%'],['0.7','70%'],['0.85','85%']],'0.55');
 var sc=selBox([['1','1x'],['1.4','1.4x'],['2','2x']],'1.4');
 var qw=field(t('quality'),q),sw=field(t('scaleLbl'),sc);
 var run=btn(t('apply'),'pri pt-big');
 mode.addEventListener('change',function(){var off=mode.value=='loss';qw.classList.toggle('hide',off);sw.classList.toggle('hide',off)});
 run.addEventListener('click',function(){
  runTask(v,async function(pr){
   pr.msg(t('working'));
   var blob;
   if(mode.value=='loss'){
    await C.lib('pdflib');
    var d=await PDFLib.PDFDocument.load(c.raw);
    blob=new Blob([await d.save({useObjectStreams:true})],{type:'application/pdf'});
   }else{
    await C.lib('pdflib');
    var out=await PDFLib.PDFDocument.create();
    for(var p=1;p<=c.N;p++){
     await C.pdfRasterPage(c.pj,p,out,+sc.value,+q.value);
     pr.set(p/c.N*.9);
    }
    blob=await pdfBlob(out);
   }
   pr.set(1);
   var before=c.file.size,after=blob.size,pct=before?Math.round((1-after/before)*100):0,big=after>=before;
   v.appendChild(pNote(t('before')+': '+fmt(before)+' · '+t('after')+': '+fmt(after)+' · '+(big?t('bigger'):t('savedPct')+pct+'%'),big?'warn':'ok'));
   if(big)v.appendChild(pNote(t('biggerNote'),'warn'));
   resultBox(v,dlName(c,'-small','pdf'),blob,big);
  });
 });
 v.appendChild(field(t('sz'),mode));v.appendChild(qw);v.appendChild(sw);v.appendChild(run);
};

/* ---------- 12. PDF to Excel ---------- */
function isAr(s){var a=(String(s).match(/[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufefc]/g)||[]).length,l=(String(s).match(/[A-Za-z0-9\u00c0-\u024f]/g)||[]).length;return a>l}
async function pageRows(pj,p){
 var pg=await pj.getPage(p),tc=await pg.getTextContent();
 var items=tc.items.filter(function(s){return s.str&&s.str.trim()&&s.transform});
 if(!items.length)return [];
 var rows=[];
 items.forEach(function(it){
  var y=it.transform[5],x=it.transform[4],sz=Math.abs(it.transform[3])||Math.abs(it.transform[0])||10;
  var r=null;
  for(var i=0;i<rows.length;i++){if(Math.abs(rows[i].y-y)<Math.max(2.5,sz*.5)){r=rows[i];break}}
  if(!r){r={y:y,items:[]};rows.push(r)}
  r.items.push({x:x,s:it.str,sz:sz,w:it.width||0});
 });
 rows.sort(function(a,b){return b.y-a.y});
 var cells=[];
 rows.forEach(function(r){
  r.items.sort(function(a,b){return a.x-b.x});
  r.cells=[];
  r.items.forEach(function(i){
   var c=r.cells[r.cells.length-1],gap=c?i.x-(c.x1):0,tol=Math.max(4,(c?Math.min(c.sz,i.sz):i.sz)*0.9);
   if(c&&gap<tol){c.items.push(i);c.x1=Math.max(c.x1,i.x+i.w);c.sz=Math.min(c.sz,i.sz)}
   else r.cells.push({x0:i.x,x1:i.x+(i.w||i.sz*.5),sz:i.sz,items:[i]});
  });
  r.cells.forEach(function(c){cells.push(c)});
 });
 var xs=cells.map(function(c){return c.x0}).sort(function(a,b){return a-b});
 var cols=[];
 xs.forEach(function(x){if(!cols.length||x-cols[cols.length-1]>45)cols.push(x)});
 function cellText(c){
  var its=c.items.slice().sort(function(a,b){return a.x-b.x}),ar=0,la=0;
  its.forEach(function(i){if(isAr(i.s))ar++;else la++});
  var parts=its.map(function(i,k){var gap=k?(i.x-(its[k-1].x+its[k-1].w)):0;return{s:i.s,sp:k>0&&gap>Math.min(i.sz,its[k-1].sz)*0.12}});
  var out='',k,p;
  if(ar>la){for(k=0;k<parts.length;k++){p=parts[k];out=p.s+(p.sp?' ':'')+out}}
  else{for(k=0;k<parts.length;k++){p=parts[k];out+=(p.sp?' ':'')+p.s}}
  return out.replace(/[ ]+/g,' ').trim();
 }
 return rows.map(function(r){
  var out=new Array(cols.length).fill('');
  r.cells.forEach(function(c){
   var bi=0,bd=1e9;
   for(var k=0;k<cols.length;k++){var d=Math.abs(cols[k]-c.x0);if(d<bd){bd=d;bi=k}}
   var txt=cellText(c);
   out[bi]=out[bi]?out[bi]+' '+txt:txt;
  });
  return out;
 });
}
TOOLRUN.xls=function(host,v,c){
 var run=btn(t('apply'),'pri pt-big');
 v.appendChild(pNote(t('xlsHint')));v.appendChild(run);
 run.addEventListener('click',function(){
  runTask(v,async function(pr){
   await C.lib('xlsx');
   var wb=XLSX.utils.book_new(),got=0;
   for(var p=1;p<=c.N;p++){
    pr.msg(t('working')+' · '+t('pg')+' '+p+'/'+c.N);
    var rows=await pageRows(c.pj,p);
    if(rows.length){XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(rows),t('xlsSheet')+' '+(p<10?'0':'')+p);got++}
    pr.set(p/c.N*.9);
   }
   if(!got)throw new Error(t('imgNone'));
   var arr=XLSX.write(wb,{bookType:'xlsx',type:'array'});
   pr.set(1);
   resultBox(v,dlName(c,'','xlsx'),new Blob([arr],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
  });
 });
};

/* ---------- 13. PDF to PowerPoint ---------- */
TOOLRUN.ppt=function(host,v,c){
 var fieldIn=inp('text','',{inputmode:'numeric',placeholder:'1-3,5'});
 var run=btn(t('apply'),'pri pt-big');
 v.appendChild(pNote(t('pptHint')));v.appendChild(field(t('pagesField'),fieldIn));v.appendChild(run);
 run.addEventListener('click',function(){
  var sel=C.parsePages(fieldIn.value,c.N)||allPages(c);
  runTask(v,async function(pr){
   var pics=[];
   for(var i=0;i<sel.length;i++){
    pr.msg(t('working')+' · '+t('pg')+' '+(i+1)+'/'+sel.length);
    var cv=await C.pdfRender(c.pj,sel[i],2);
    pics.push({w:cv.width,h:cv.height,b:await(await C.toBlob(cv,'image/jpeg',.88)).arrayBuffer()});
    cv.width=cv.height=0;
    pr.set((i+1)/sel.length*.9);
   }
   pr.msg(t('working'));
   var blob=await C.picsToPptx(pics);
   pr.set(1);
   resultBox(v,dlName(c,'','pptx'),blob);
  });
 });
};

/* ---------- entry + language hook ---------- */
var entry=null;
function relabel(){
 if(entry){entry.querySelector('b').textContent=t('openT');entry.querySelector('small').textContent=t('openS')}
 if(sheet&&!sheet.classList.contains('hide')){refreshStrings();if(currentTool)tool(currentTool);else grid()}
}
function addEntry(){
 var drop=document.getElementById('drop');
 if(!drop||!drop.parentNode)return;
 entry=h('button','pt-open');entry.id='ptOpen';entry.type='button';
 entry.innerHTML='<span class="pt-oi">'+icon('text')+'</span><span class="pt-ot"><b></b><small></small></span>';
 entry.querySelector('b').textContent=t('openT');
 entry.querySelector('small').textContent=t('openS');
 entry.addEventListener('click',openSheet);
 drop.parentNode.insertBefore(entry,drop.nextSibling);
}
C.ptLang=relabel;
C.ptOpen=openSheet;
C.ptSetFile=function(f){lastFile=f;lastCtx=null;openSheet()};
if(document.readyState=='loading')document.addEventListener('DOMContentLoaded',addEntry);else addEntry();
})();
