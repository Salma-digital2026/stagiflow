/* =====================================================================
   StagiFlow — logique de l'application
   Les données de base (GROUPES, GROUP_ST, LOGOS) sont dans data.js.
   Sommaire : 1 Réglages et stockage · 2 Import Excel · 3 Formats papier
              4 Pages · 5 Événements et impression · 6 Thème et mot de passe
              7 Connexion · 8 Démarrage
   ===================================================================== */

/* ---------- 1. Réglages, stockage, état ---------- */
var ST = [];                       // stagiaires du groupe affiché
var SEANCES = [['S1','08h30 – 11h00',150],['S2','11h00 – 13h30',150],['S3','13h30 – 16h00',150],['S4','16h00 – 18h30',150]];
var SEUIL = 20, MODS = [];
var CFG = {base:20, hpp:5, rpp:4, dedj:0, cd:10, ret:15};   // conduite : note de départ, heures d’absence par point, heures de retard par point, déduire les justifiées, seuil conseil de discipline, durée par défaut d’un retard (min)         // seuil en heures, modules proposés (voir Paramètres)
var DB = {rec:[], calls:[], users:[], set:{etab:'CMFP Agadir', annee:'2026/2027', seuil:20, base:20, hpp:5, rpp:4, dedj:0, cd:10, ret:15, mods:['M05 Programmation JavaScript','M07 Bases de données','M03 Algorithmique','M09 Anglais technique','M02 Communication']}};
var JUS_TYPES = ['Certificat médical','Convocation / examen','Décès d’un proche','Raison familiale','Autre'];
/* Rôles : 'admin' = Surveillant Général (accès complet) · 'form' = formateur (ses groupes : appel + consultation) · 'stu' = stagiaire (sa fiche, lecture seule + demande de justificatif) */
var ROLE='admin', ME=null;
function isAdmin(){return ROLE==='admin'}
function gAllowed(code){
  if(ROLE==='form')return !!ME&&(ME.g||[]).indexOf(code)>-1;
  if(ROLE==='stu')return !!ME&&ME.gs.indexOf(code)>-1;
  return true;
}
function myGroups(){return GROUPES.filter(function(g){return gAllowed(g.code)})}
var state = {jrec:-1,cat:'', opts:{}, dur:{}, convStu:'all', page:'dash', group:'', tpl:'', student:null, q:'', date:'', seance:'S1', pres:{}, dg:'ALL', form:null, appelMod:'', called:false};

function $(id){return document.getElementById(id)}
function iso(d){return d.getFullYear()+'-'+('0'+(d.getMonth()+1)).slice(-2)+'-'+('0'+d.getDate()).slice(-2)}
function longDate(){var t=new Date().toLocaleDateString('fr-FR',{weekday:'long',day:'numeric',month:'long',year:'numeric'});return t.charAt(0).toUpperCase()+t.slice(1)}
function esc(t){return String(t==null?'':t).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&#39;')}
function fmt(m){m=Math.round(m||0);var h=Math.floor(m/60),r=m%60;return r?h+'h'+(r<10?'0':'')+r:h+' h'}
function fpct(v){return v==null?'—':v.toFixed(1).replace('.',',')+' %'}
function toast(m,ms){var t=$('toast');t.textContent=m;t.hidden=false;clearTimeout(toast.h);toast.h=setTimeout(function(){t.hidden=true},ms||2800)}
state.date=iso(new Date());

/* Données de session : les groupes, stagiaires, appels et absences restent en mémoire uniquement.
   Aucun import Excel ni aucune donnée d'application n'est enregistré dans localStorage. */
function saveGroups(){ /* volontairement non persistant : tout repart à zéro au prochain chargement */ }
var ORIG=JSON.stringify({g:GROUPES,s:GROUP_ST});   // état initial vide, utilisé par les fonctions de comparaison
var IDX=null;
function saveDB(){IDX=null; /* volontairement non persistant */ }
function numSet(k,def,min){var v=parseFloat(DB.set[k]);return isNaN(v)||v<min?def:v}
function applySet(){
  SEUIL=+DB.set.seuil>0?+DB.set.seuil:20;MODS=DB.set.mods||[];
  CFG.base=numSet('base',20,1);CFG.hpp=numSet('hpp',5,0.5);CFG.rpp=Math.round(numSet('rpp',4,1));
  CFG.cd=numSet('cd',10,0);CFG.ret=numSet('ret',15,1);CFG.dedj=DB.set.dedj?1:0;
}
function loadDB(){
  /* Ne jamais restaurer une ancienne base : chaque ouverture démarre avec les valeurs initiales. */
  DB.rec=[];DB.calls=[];DB.users=[];
  DB.set={etab:'CMFP Agadir',annee:'2026/2027',seuil:20,base:20,hpp:5,rpp:4,dedj:0,cd:10,ret:15,
    mods:['M05 Programmation JavaScript','M07 Bases de données','M03 Algorithmique','M09 Anglais technique','M02 Communication']};
  applySet();IDX=null;
}

/* Calcul des heures : une absence = durée de la séance, en minutes. Les heures importées d'Excel comptent comme report. */
function idx(){
  if(IDX)return IDX;IDX={};
  DB.rec.forEach(function(r){var k=r.g+'|'+r.k,o=IDX[k]||(IDX[k]={a:0,j:0,r:0,rm:0});
    if(r.t==='A'){o.a+=r.h;if(r.j)o.j+=r.h}else{o.r++;o.rm+=r.h||0}});
  return IDX;
}
function tot(g,s){
  var o=idx()[g+'|'+s.mat]||{a:0,j:0,r:0,rm:0},b=Math.round((s.abs||0)*60),bj=Math.round((s.just||0)*60),a=o.a+b;
  return {a:a,j:Math.min(o.j+bj,a),r:o.r,rm:o.rm};
}
/* Conduite : points retirés = heures d'absence ÷ heures par point (1 pt / 5 h par défaut), idem pour les retards.
   Les absences justifiées ne retirent rien, sauf si le réglage « Déduire aussi les justifiées » est coché. */
function r2(v){return Math.round(v*100)/100}
function ptsOf(absMin){return r2(absMin/60/CFG.hpp)}
function retPts(n){return Math.floor(n/CFG.rpp)}   /* 1 point retiré par tranche de 4 retards (réglable) */
function cond(g,s){
  var t=tot(g,s),pa=r2((CFG.dedj?t.a:t.a-t.j)/60/CFG.hpp),pr=retPts(t.r),d=r2(pa+pr),note=Math.max(0,r2(CFG.base-d));
  return {t:t,pa:pa,pr:pr,d:d,note:note,cd:note<=CFG.cd,warn:note<=CFG.cd+(CFG.base-CFG.cd)/2};
}
function fp(v){v=r2(v);return String(v).replace('.',',')}
function fpt(v){v=r2(v);return fp(v)+(v>1?' pts':' pt')}
function minus(v){return v>0?'−'+fpt(v):'0 pt'}
function cLevel(c){return c.cd?'bad':(c.warn?'warn':'ok')}
function cPill(c){return '<span class="pill '+cLevel(c)+'">'+(c.cd?'Conseil de discipline':(c.warn?'À surveiller':'Bonne conduite'))+'</span>'}
function cNote(c){return '<b>'+fp(c.note)+' / '+fp(CFG.base)+'</b>'}
function level(m){return m>=SEUIL*60?'bad':(m>=SEUIL*30?'warn':'ok')}
function statusTxt(m){var l=level(m);return l==='bad'?'Seuil dépassé':l==='warn'?'À surveiller':'Normal'}
function pill(m){var l=level(m);return '<span class="pill '+l+'">'+statusTxt(m)+'</span>'}
function bar(m){return '<div class="bar '+level(m)+'"><i style="width:'+Math.min(100,m/(SEUIL*60)*100)+'%"></i></div>'}
function stuById(id){return ST.filter(function(s){return s.id===id})[0]}
function cur(){return stuById(state.student)||ST[0]}
function etabTxt(){return DB.set.etab?esc(DB.set.etab):'[Nom de l’établissement]'}
function findCall(g,d,s){return DB.calls.filter(function(c){return c.g===g&&c.d===d&&c.s===s})[0]}
function groupTaux(code){var n=0,a=0;DB.calls.forEach(function(c){if(c.g===code){n+=c.n;a+=c.a}});return n?a/n*100:null}

/* Présences affichées dans « Appel du jour » : tout le monde présent, sauf ce qui est déjà enregistré pour cette séance */
function loadPres(){
  state.pres={};state.dur={};var byk={};
  ST.forEach(function(s){state.pres[s.id]='P';byk[s.mat]=s.id});
  DB.rec.forEach(function(r){if(r.g===state.group&&r.d===state.date&&r.s===state.seance&&byk[r.k]!=null){
    state.pres[byk[r.k]]=r.t;state.dur[byk[r.k]]=r.h>0?r.h:(r.t==='R'?CFG.ret:sessMin())}});
  var c=findCall(state.group,state.date,state.seance);
  state.called=!!c; if(c)state.appelMod=c.mod||'';
}
function sessMin(){var x=SEANCES.filter(function(s){return s[0]===state.seance})[0];return x?x[2]:150}
function switchGroup(code){
  if(!gAllowed(code)){var ok=myGroups();code=ok.length?ok[0].code:''}
  state.group=code;
  if(code&&!GROUP_ST[code])GROUP_ST[code]=[];
  ST=GROUP_ST[code]||[];                // même tableau : ajouter ou supprimer un stagiaire modifie directement le groupe
  state.q='';state.convStu='all';
  state.student=ST.length?ST[0].id:null;
  loadPres();
}
function groupSelect(id,all){
  return '<label class="f">Groupe<select id="'+(id||'gsel')+'">'+(all?'<option value="ALL"'+(state.dg==='ALL'?' selected':'')+'>'+(isAdmin()?'Tous les groupes':'Tous mes groupes')+'</option>':'')
   +myGroups().map(function(g){var sel=all?g.code===state.dg:g.code===state.group;return '<option'+(sel?' selected':'')+'>'+esc(g.code)+'</option>'}).join('')+'</select></label>';
}
var IC={
 dash:'<path d="M3 13h8V3H3zM13 21h8V11h-8zM3 21h8v-6H3zM13 9h8V3h-8z"/>',
 groupes:'<circle cx="9" cy="8" r="3"/><path d="M3 20c0-3.3 2.7-6 6-6s6 2.7 6 6"/><circle cx="17" cy="9" r="2.5"/><path d="M17 14c2.5 0 4.5 2 4.5 4.5"/>',
 liste:'<path d="M6 9V3h12v6M6 18H4v-8h16v8h-2"/><path d="M6 14h12v7H6z"/>',
 appel:'<path d="M4 12l5 5L20 6"/>',
 fiche:'<circle cx="12" cy="8" r="4"/><path d="M4 21c0-4.4 3.6-8 8-8s8 3.6 8 8"/>',
 param:'<path d="M4 6h9M17 6h3M4 12h3M11 12h9M4 18h11M19 18h1"/><circle cx="15" cy="6" r="2"/><circle cx="9" cy="12" r="2"/><circle cx="17" cy="18" r="2"/>',
 moi:'<circle cx="12" cy="8" r="4"/><path d="M4 21c0-4.4 3.6-8 8-8s8 3.6 8 8"/>',
 secu:'<circle cx="8" cy="15" r="4"/><path d="M11 12l9-9M16 7l3 3"/>'
};
function ico(k){return '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">'+IC[k]+'</svg>'}
var PAGES=[['dash','Tableau de bord'],['groupes','Groupes'],['liste','Listes et impression'],['appel','Appel du jour'],['fiche','Fiche stagiaire'],['param','Paramètres'],['secu','Mot de passe']];
var PAGES_FORM=[['dash','Tableau de bord'],['appel','Appel du jour'],['fiche','Fiche stagiaire']];
var PAGES_STU=[['moi','Mon espace']];
function pagesFor(){return ROLE==='stu'?PAGES_STU:(ROLE==='form'?PAGES_FORM:PAGES)}
function pageOk(p){return pagesFor().some(function(x){return x[0]===p})}

/* ---------- 2. Import Excel ---------- */
function nh(v){return String(v==null?'':v).normalize('NFD').replace(/[̀-ͯ]/g,'').toLowerCase().replace(/[^a-z0-9 ]/g,' ').replace(/\s+/g,' ').trim()}
function parseRows(rows,sheetName,fileBase,multi){
  var hi=-1,c={};
  for(var r=0;r<Math.min(rows.length,20)&&hi<0;r++){
    var m={nom:-1,prenom:-1,full:-1,mat:-1,grp:-1,fil:-1,an:-1,abs:-1,just:-1};
    rows[r].forEach(function(cell,j){
      var h=nh(cell); if(!h)return;
      if(h.indexOf('prenom')===0||h==='first name')m.prenom=j;
      else if(h.indexOf('nom')>-1&&(h.indexOf('prenom')>-1||h.indexOf('complet')>-1))m.full=j;
      else if(h==='nom'||h.indexOf('nom ')===0||h==='last name')m.nom=j;
      else if(h.indexOf('matricule')>-1||h.indexOf('massar')>-1||h==='cef'||h==='cne'||h==='code stagiaire')m.mat=j;
      else if(h.indexOf('groupe')>-1)m.grp=j;
      else if(h.indexOf('filiere')>-1)m.fil=j;
      else if(h.indexOf('annee')>-1||h.indexOf('niveau')>-1)m.an=j;
      else if(h.indexOf('justif')>-1)m.just=j;
      else if(h.indexOf('absence')>-1||h.indexOf('heures')>-1)m.abs=j;
    });
    if((m.nom>-1&&m.prenom>-1)||m.full>-1){hi=r;c=m}
  }
  if(hi<0)return null;
  var out=[];
  for(var i=hi+1;i<rows.length;i++){
    var row=rows[i],nom='',pre='';
    if(c.full>-1&&c.nom<0){var parts=String(row[c.full]).trim().split(/\s+/);nom=parts[0]||'';pre=parts.slice(1).join(' ')}
    else{nom=String(row[c.nom]||'').trim();pre=c.prenom>-1?String(row[c.prenom]||'').trim():''}
    if(!nom&&!pre)continue;
    function num(j){if(j<0)return 0;var v=parseFloat(String(row[j]).replace(',','.'));return isNaN(v)?0:v}
    var g=c.grp>-1?String(row[c.grp]||'').trim():'';
    if(!g)g=multi?sheetName:fileBase;
    out.push({g:g,nom:nom,prenom:pre,mat:c.mat>-1?String(row[c.mat]||'').trim():'',abs:num(c.abs),just:num(c.just),fil:c.fil>-1?String(row[c.fil]||'').trim():'',an:c.an>-1?String(row[c.an]||'').trim():''});
  }
  return out;
}

function importFile(f){
  if(!f)return;
  if(!window.XLSX)return toast('Bibliothèque Excel non chargée. Vérifie la connexion internet puis réessaie.',4500);
  var rd=new FileReader();
  rd.onerror=function(){toast('Lecture du fichier impossible.')};
  rd.onload=function(ev){
    try{
      var wb=XLSX.read(new Uint8Array(ev.target.result),{type:'array'});
      var base=f.name.replace(/\.[^.]+$/,'').trim()||'IMPORT', all=[];
      wb.SheetNames.forEach(function(n){
        var rows=XLSX.utils.sheet_to_json(wb.Sheets[n],{header:1,defval:''});
        var p=parseRows(rows,n,base,wb.SheetNames.length>1); if(p)all=all.concat(p);
      });
      if(!all.length)return toast('Colonnes introuvables : le fichier doit contenir au moins « Nom » et « Prénom » (et idéalement Matricule, Groupe).',5000);
      var by={},order=[];
      all.forEach(function(x){if(!by[x.g]){by[x.g]=[];order.push(x.g)}by[x.g].push(x)});
      order.forEach(function(code){
        var list=by[code],old={};
        (GROUP_ST[code]||[]).forEach(function(s){old[s.mat]=s});
        GROUP_ST[code]=list.map(function(x,i){var o=old[x.mat]||{};return {id:i,nom:x.nom,prenom:x.prenom,mat:x.mat||('S'+('000'+(i+1)).slice(-3)),abs:x.abs,just:x.just,dn:o.dn||'',lieu:o.lieu||'',cin:o.cin||''}});
        var meta=GROUPES.filter(function(g){return g.code===code})[0];
        var fil=list[0].fil||(meta&&meta.filiere)||'Filière à compléter', an=list[0].an||(meta&&meta.annee)||'';
        if(meta){meta.eff=list.length;meta.filiere=fil;meta.annee=an}
        else GROUPES.push({code:code,filiere:fil,annee:an,eff:list.length,taux:0});
      });
      switchGroup(order[0]); saveGroups(); render();
      toast(all.length+' stagiaires importés dans '+order.length+' groupe(s) : '+order.join(', '),4500);
    }catch(err){toast('Fichier illisible. Utilise un .xlsx, .xls ou .csv valide.')}
  };
  rd.readAsArrayBuffer(f);
}

/* ---------- 3. Formats papier du CMFP Agadir ---------- */
var FIELDS = {
 annee:{l:'Année de formation'},
 semaine:{l:'Semaine du',t:'date'},
 niveau:{l:'Niveau'},
 date:{l:'Date',t:'date'},
 horaire:{l:'Horaire'},
 horaireFin:{l:'Jusqu’à (horaire)'},
 salle:{l:'Salle'},
 module:{l:'Intitulé du module',w:1},
 epreuve:{l:'Épreuve'},
 session:{l:'Session'},
 sessionAr:{l:'Session (en arabe)'},
 etab:{l:'Établissement'},
 ref:{l:'Référence (N°)'},
 niveauF:{l:'Niveau de formation'},
 typeF:{l:'Type de formation'},
 modeF:{l:'Mode'},
 ninsc:{l:'N° d’inscription'},
 depuis:{l:'Poursuit sa formation depuis',t:'date'},
 lieuFait:{l:'Fait à'},
 dateFait:{l:'Le',t:'date'},
 mode:{l:'Case cochée',sel:['','Contrôle continu','Examen de fin de module']}
};
var EX_F = ['annee','niveau','date','module','horaire','salle'];
var EX_D = {annee:'2026-2027',niveau:'TECHNICIEN SPECIALISE',horaire:'08h30'};
var CATS = [['abs','Absences et discipline'],['exam','Examens'],['scol','Scolarité']];
var TPLS = [
 {c:'abs',k:'ABS',t:'Feuille d’absence',s:'Hebdomadaire',f:['annee','semaine'],d:{annee:'2026-2027'}},
 {c:'exam',k:'CONV',t:'Convocation',s:'Examen de fin de formation',f:['niveau','annee','sessionAr','date','horaire','salle','etab','epreuve'],d:{niveau:'TECHNICIEN',annee:'2026-2027',sessionAr:'يناير 2026',horaire:'8H30',etab:'CMFP AGADIR',epreuve:'SYNTHESE'}},
 {c:'exam',k:'ERFM',t:'Examen régional',s:'Fin de module · émargement',f:EX_F,d:EX_D},
 {c:'exam',k:'ERFMA',t:'Examen régional',s:'Fin de module · affichage',f:EX_F,d:EX_D},
 {c:'exam',k:'CC',t:'Contrôle continu / EFM',s:'Liste de présence',f:['mode','annee','niveau','date','module','horaire','horaireFin'],d:{annee:'2026-2027',niveau:'TECHNICIEN SPECIALISE'}},
 {c:'exam',k:'EFFA',t:'EFF · Affichage',s:'Examen de fin de formation',f:['annee','niveau','date','horaire','epreuve','salle'],d:{annee:'2026-2027',niveau:'Technicien Spécialisé',horaire:'8H30',epreuve:'Synthèse'}},
 {c:'exam',k:'EFFP',t:'EFF · Présence',s:'Feuille de présence',f:['niveau','session','date','horaire','epreuve','etab'],d:{niveau:'TS',session:'Janvier 2026',horaire:'08H30',epreuve:'Synthèse',etab:'CMFP AGADIR'}},
 {c:'scol',k:'CERT',t:'Certificat scolaire',s:'Attestation de poursuite de formation',f:['ref','niveauF','typeF','modeF','ninsc','annee','depuis','lieuFait','dateFait'],d:{niveauF:'Technicien spécialisé',typeF:'Résidentielle',modeF:'Diplômante',annee:'2026/2027',lieuFait:'Agadir'}},
 {c:'abs',k:'REL',t:'Relevé d’absences',s:'Heures par stagiaire',f:[],d:{}},
 {c:'abs',k:'AVERT',t:'Avertissement',s:'Lettre au stagiaire',f:[],d:{}},
 {c:'abs',k:'CONVA',t:'Convocation',s:'Lettre (absences)',f:[],d:{}},
 {c:'abs',k:'CDISC',t:'Conseil de discipline',s:'Convocation (lettre)',f:[],d:{}}
];

function tp(k){return TPLS.filter(function(x){return x.k===k})[0]}
function gv(k,f){var o=state.opts[k];if(o&&o[f]!==undefined)return o[f];var d=tp(k).d;return d[f]!==undefined?d[f]:''}
function fd(v){if(!v)return '';var p=String(v).split('-');return p.length===3?p[2]+'/'+p[1]+'/'+p[0]:String(v)}
function dots(v,n){var s=String(v==null?'':v).trim();return s?esc(s):'<span class="dt">'+new Array((n||12)+1).join('.')+'</span>'}
function curG(){return GROUPES.filter(function(x){return x.code===state.group})[0]||{code:state.group,filiere:'',annee:'',eff:ST.length}}
function yrc(a){var m=/^(\d)/.exec(a||'');return m?m[1]+'A':''}
function lgL(){return LOGOS.l?'<img class="lgi" src="'+LOGOS.l+'" alt="">':'<div class="lgt">OFPPT</div>'}
function lgR(){return LOGOS.r?'<img class="lgi" src="'+LOGOS.r+'" alt="">':''}
function blanks(n){return new Array(n+1).join('<td></td>')}
function rhFor(n){return n<=20?'7.4mm':(n<=25?'6.6mm':'5.6mm')}
function dlRows(cols,n){var r='',i,j;for(i=0;i<n;i++){r+='<tr>';for(j=0;j<cols;j++)r+='<td><div class="dl"></div></td>';r+='</tr>'}return r}
function listRow(i,s,extra){return '<tr><td class="c">'+(i+1)+'</td><td>'+esc(s?s.mat:'')+'</td><td>'+esc(s?s.nom:'')+'</td><td>'+esc(s?s.prenom:'')+'</td>'+extra+'</tr>'}

/* 1. Feuille d’absence hebdomadaire */
function sABS(g){
  var k='ABS', ann=gv(k,'annee'), n=ST.length, rh=n>26?'5.4mm':'7.4mm', days=['LUN','MAR','MERC','JEU','VEN','SAM'], cells='', j;
  for(j=0;j<24;j++)cells+='<td'+(j%4===3?' class="d4"':'')+'></td>';
  var h='<div class="ttl">FEUILLE D’ABSENCE HEBDOMADAIRE</div>'
   +'<div class="hrow"><div class="hl">'+lgL()+'</div><div class="hc">CENTRE MIXTE DE FORMATION PROFESSIONNELLE AGADIR</div><div class="hr">Année de Formation : '+dots(ann,8)+'</div></div>'
   +'<div class="mrow"><div>Filière : <b>'+esc(g.filiere)+(g.annee?' ('+yrc(g.annee)+')':'')+'</b></div><div>Semaine du '+dots(fd(gv(k,'semaine')),22)+'</div></div>'
   +'<div class="mrow"><div>Groupe : <b>'+esc(g.code)+' '+esc(ann)+'</b></div></div>';
  function fr(lbl){return '<tr class="fr"><td colspan="2" class="lbl">'+lbl+'</td>'+days.map(function(){return '<td colspan="4" class="d4"></td>'}).join('')+'</tr>'}
  h+='<table class="ft abs" style="--rh:'+rh+'"><colgroup><col style="width:4.5%"><col style="width:23.5%">'+new Array(25).join('<col>')+'</colgroup>'
   +'<thead><tr><th>N°</th><th class="l">Nom &amp; Prénom</th>'+days.map(function(d){return '<th colspan="4" class="d4">'+d+'</th>'}).join('')+'</tr></thead><tbody>'
   +ST.map(function(s,i){return '<tr><td class="c">'+(i+1)+'</td><td class="nm">'+esc(s.nom+' '+s.prenom)+'</td>'+cells+'</tr>'}).join('')
   +fr('Émargements des<br>Formateurs')+fr('NOM DES FORMATEURS')+fr('SALLES')+'</tbody></table>'
   +'<div class="sg">Surveillant Général :</div>';
  return h;
}

/* 2. Convocation d’examen (une page par stagiaire) */
function convPage(s,g){
  var k='CONV', v=function(f){return gv(k,f)};
  return '<div class="page cv">'
   +'<div class="cvhd"><div class="hl">'+lgL()+'</div><div class="cvt1"><div class="ar">مكتب التكوين المهني وإنعاش الشغل</div><div class="sm">Office de la Formation Professionnelle<br>et de la Promotion du Travail</div></div></div>'
   +'<table class="ft cvi"><tr><td colspan="3" class="ar ti">استدعاء اجتياز امتحانات نهاية التكوين</td></tr>'
   +'<tr><td>CEF : <b>'+esc(s.mat)+'</b></td><td>FILIERE : <b>'+esc(g.filiere)+'</b></td><td>ANNEE : <b>'+esc(v('annee'))+'</b></td></tr>'
   +'<tr><td colspan="2">NOM : <b>'+esc(s.nom)+'</b></td><td>GROUPE : <b>'+esc(g.code)+'</b></td></tr>'
   +'<tr><td colspan="2">PRENOM : <b>'+esc(s.prenom)+'</b></td><td>NIVEAU : <b>'+esc(v('niveau'))+'</b></td></tr>'
   +'<tr><td colspan="3">CNI : <b>'+esc(s.cin||'')+'</b></td></tr></table>'
   +'<p class="ar par">أنتم مدعوون لاجتياز امتحانات نهاية السنة برسم دورة <b>'+esc(v('sessionAr'))+'</b> حسب البرنامج المحدد أسفله، لذا عليكم الحضور إلى مقر الامتحان <b>30 دقيقة</b> قبل بداية الاختبارات، مزودين <b>بهذه الدعوة و بطاقة التعريف الوطنية</b>.</p>'
   +'<table class="ft cvp"><tr><th colspan="5" class="ar pt">برنامج الامتحان</th></tr>'
   +'<tr><th>Date</th><th>Horaires</th><th>Salle / Atelier</th><th>Etablissement</th><th>Épreuve</th></tr>'
   +'<tr><td>'+dots(fd(v('date')),10)+'</td><td>'+dots(v('horaire'),6)+'</td><td>'+dots(v('salle'),8)+'</td><td>'+dots(v('etab'),8)+'</td><td>'+dots(v('epreuve'),8)+'</td></tr></table>'
   +'<div class="ar ctd">التدابير والإجراءات المتعلقة بالامتحانات منصوص عليها في القانون الداخلي وخاصة الفصل السادس (F) منه:</div>'
   +'<ul class="ar cul"><li>يمنع منعا كليا إحضار إلى فضاء إجراء الامتحانات أي وسيلة للتواصل (هاتف أو أية واسطة إلكترونية وغيرها....)</li>'
   +'<li>إجبارية اللباس الموحد / البطاقة تعريفية للمتدرب / الهندام اللائق.</li>'
   +'<li>وجوب إحضار جميع أدوات العمل حيث يمنع تبادلها أثناء الامتحان.</li>'
   +'<li>كل محاولة للغش تعرض صاحبها للإقصاء والحرمان من الامتحان لمدة ثلاث سنوات.</li></ul>'
   +'<div class="adm">الإدارة</div></div>';
}
function sCONV(g){
  var list=state.convStu==='all'?ST:[stuById(+state.convStu)||ST[0]];
  return list.map(function(s){return convPage(s,g)}).join('');
}

/* 3 et 4. Examen régional de fin de module (émargement / affichage) */
function sERFM(g,aff){
  var k=aff?'ERFMA':'ERFM', v=function(f){return gv(k,f)}, n=ST.length;
  var h='<div class="eh"><div class="eh-l">'+lgL()+'<div class="sm">DRSM<br>CMFP Agadir</div></div><div class="eh-c"><div class="t1">EXAMEN REGIONAL DE FIN DE MODULE</div><div class="t2">RENTREE '+dots(v('annee'),9)+'</div></div><div class="eh-r">'+lgR()+'</div></div>'
   +'<div class="t3">LISTE DE PRESENCE DES PARTICIPANTS</div>'
   +'<div class="em"><div><p>Niveau: '+dots(v('niveau'),14)+'</p><p>Filière: '+esc(g.filiere)+' '+esc(g.code)+'</p><p>Date: '+dots(fd(v('date')),12)+'</p><p>Intitulé du module: '+dots(v('module'),24)+'</p></div>'
   +'<div><p>Effectif stagiaires : <b>'+n+'</b></p><p>Effectif présents : '+dots('',8)+'</p><p>Horaire du '+dots(v('horaire'),6)+'</p><p>salle '+dots(v('salle'),8)+'</p></div></div>';
  var cg=aff?'<colgroup><col style="width:8%"><col style="width:21%"><col style="width:25%"><col style="width:25%"><col></colgroup>'
            :'<colgroup><col style="width:7%"><col style="width:18%"><col style="width:19%"><col style="width:19%"><col><col><col></colgroup>';
  var th=aff?'<th>OBSERVATIONS</th>':'<th>Signature avant examen</th><th>Signature après examen</th><th>Observations</th>';
  h+='<table class="ft rows" style="--rh:'+rhFor(n)+'">'+cg+'<thead><tr><th>N°<br>Ordre</th><th>CEF</th><th>Nom</th><th>Prénom</th>'+th+'</tr></thead><tbody>'
   +ST.map(function(s,i){return listRow(i,s,blanks(aff?1:3))}).join('')+'</tbody></table>';
  if(!aff)h+='<div class="fh">Formateurs surveillants:</div><table class="ft pl"><tr><th>Nom</th><th>Prénom</th><th>Emargement</th></tr>'+dlRows(3,2)+'</table>';
  return h;
}

/* 5. Contrôle continu / Examen de fin de module */
function sCC(g){
  var k='CC', v=function(f){return gv(k,f)}, n=ST.length, tot=Math.max(n,25), mode=v('mode'), i, rows='';
  var ck='<table class="ft ck"><tr><td class="bx">'+(mode==='Contrôle continu'?'✓':'')+'</td><td>Contrôle continu</td></tr><tr><td class="bx">'+(mode==='Examen de fin de module'?'✓':'')+'</td><td>Examen de fin de module</td></tr></table>';
  var start=(v('annee')||'').slice(0,4);
  var h='<div class="eh"><div class="eh-l">'+lgL()+'<div class="sm">DRSM<br>CMFP Agadir</div></div><div class="eh-c">'+ck+'<div class="t2">RENTREE '+dots(v('annee'),9)+'</div></div><div class="eh-r">'+lgR()+'</div></div>'
   +'<div class="t3">LISTE DE PRESENCE DES PARTICIPANTS</div>'
   +'<div class="em"><div><p>Niveau: '+dots(v('niveau'),14)+'</p><p>Filière: '+esc(g.filiere)+(g.annee?' ('+yrc(g.annee)+')':'')+'-'+esc(start)+'-'+esc(g.code)+'</p><p>Date: '+dots(fd(v('date')),12)+'</p><p>Intitulé du module: '+dots(v('module'),24)+'</p></div>'
   +'<div><p>Effectif stagiaires : <b>'+n+'</b></p><p>Effectif présents : '+dots('',8)+'</p><p>Horaire de '+dots(v('horaire'),8)+' à '+dots(v('horaireFin'),8)+'</p></div></div>';
  for(i=0;i<tot;i++)rows+=listRow(i,ST[i],blanks(3));
  h+='<table class="ft rows" style="--rh:'+rhFor(tot)+'"><colgroup><col style="width:7%"><col style="width:18%"><col style="width:19%"><col style="width:19%"><col><col><col></colgroup>'
   +'<thead><tr><th>N°<br>Ordre</th><th>CEF</th><th>Nom</th><th>Prénom</th><th>Signature avant examen</th><th>Signature après examen</th><th>Observations</th></tr></thead><tbody>'+rows+'</tbody></table>'
   +'<div class="fh">Formateur évaluateur</div><table class="ft pl"><tr><th>Prénom et nom</th><th>Emargement</th></tr>'+dlRows(2,1)+'</table>';
  return h;
}

/* 6. Examen de fin de formation, liste d’affichage */
function sEFFA(g){
  var k='EFFA', v=function(f){return gv(k,f)}, n=ST.length;
  var h='<div class="eh"><div class="eh-l">'+lgL()+'<div class="sm">DRSM<br>CMFP Agadir</div></div><div class="eh-c"><div class="t1">EXAMEN DE FIN DE FORMATION</div><div class="t2">RENTREE '+dots((v('annee')||'').replace('-','/'),9)+'</div></div><div class="eh-r">'+lgR()+'</div></div>'
   +'<div class="em"><div><p>Niveau: <b>'+dots(v('niveau'),14)+'</b></p><p>Filière: '+esc(g.filiere)+'</p><p>DATE : '+dots(fd(v('date')),12)+' &nbsp;&nbsp;&nbsp; HEURE : '+dots(v('horaire'),6)+'</p></div>'
   +'<div><p>Epreuve : '+dots(v('epreuve'),10)+'</p><p>Groupe : <b>'+esc(g.code)+'</b></p><p>SALLE : '+dots(v('salle'),10)+'</p></div></div>';
  h+='<table class="ft rows" style="--rh:'+rhFor(n)+'"><colgroup><col style="width:8%"><col style="width:21%"><col style="width:25%"><col style="width:25%"><col></colgroup>'
   +'<thead><tr><th>N°<br>Ordre</th><th>CEF</th><th>Nom</th><th>Prénom</th><th>&nbsp;</th></tr></thead><tbody>'
   +ST.map(function(s,i){return listRow(i,s,blanks(1))}).join('')+'</tbody></table>';
  return h;
}

/* 7. Feuille de présence des stagiaires (EFF) */
function sEFFP(g){
  var k='EFFP', v=function(f){return gv(k,f)}, n=ST.length;
  var h='<div class="eh"><div class="eh-l">'+lgL()+'</div><div class="eh-c"><div class="t1" style="font-size:1.15em">Feuille de présence des stagiaires</div></div><div class="eh-r">'+lgR()+'</div></div>'
   +'<div class="em ni"><div><p style="margin-top:18px"><b>Examens de Fin de Formation</b></p></div><div style="text-align:right"><p>Niveau de formation : <b>'+dots(v('niveau'),6)+'</b></p><p>Session : <b>'+dots(v('session'),12)+'</b></p></div></div>'
   +'<table class="ft"><tr><th>EFP</th><th>Filière</th><th>Groupe</th><th>Epreuve</th><th>Date</th><th>Heure de démarrage</th></tr>'
   +'<tr><td class="c"><b>'+dots(v('etab'),8)+'</b></td><td class="c" style="font-size:.8em">'+esc(g.filiere)+'</td><td class="c"><b>'+esc(g.code)+'</b></td><td class="c">'+dots(v('epreuve'),8)+'</td><td class="c"><b>'+dots(fd(v('date')),10)+'</b></td><td class="c"><b>'+dots(v('horaire'),6)+'</b></td></tr></table>'
   +'<table class="ft rows" style="--rh:'+rhFor(n)+';margin-top:6px"><colgroup><col style="width:17%"><col style="width:17%"><col style="width:17%"><col style="width:17%"><col style="width:17%"><col></colgroup>'
   +'<thead><tr><th colspan="6" style="background:#fff;font-size:1em">Liste des stagiaires présents</th></tr>'
   +'<tr><th>N° inscription</th><th colspan="2">Nom et Prénom</th><th>Emargement au démarrage de l’épreuve</th><th>Emargement à la fin de l’épreuve</th><th>Observations</th></tr></thead><tbody>'
   +ST.map(function(s){return '<tr><td>'+esc(s.mat)+'</td><td>'+esc(s.nom)+'</td><td>'+esc(s.prenom)+'</td>'+blanks(3)+'</tr>'}).join('')+'</tbody></table>'
   +'<table class="ft pl" style="margin-top:22px"><tr><th style="width:22%">Matricule</th><th>Nom et Prénom</th><th style="width:30%">Emargement</th></tr>'+dlRows(3,2)+'</table>';
  return h;
}


/* 8. Relevé des absences du groupe (heures calculées à partir des appels enregistrés) */
function sREL(g){
  var n=ST.length;
  var rows=ST.map(function(s,i){
    var c=cond(state.group,s),t=c.t;
    return '<tr><td class="c">'+(i+1)+'</td><td>'+esc(s.mat)+'</td><td>'+esc(s.nom)+'</td><td>'+esc(s.prenom)+'</td><td class="c">'+fmt(t.a)+'</td><td class="c">'+fmt(t.a-t.j)+'</td><td class="c">'+(t.rm?fmt(t.rm):'—')+'</td><td class="c">'+(c.d?'−'+fp(c.d):'0')+'</td><td class="c"><b>'+fp(c.note)+'</b>'+(c.cd?' *':'')+'</td></tr>';
  }).join('');
  return '<div class="eh"><div class="eh-l">'+lgL()+'</div><div class="eh-c"><div class="t1">RELEVÉ DES ABSENCES</div><div class="t2">Année de formation '+esc(DB.set.annee)+'</div></div><div class="eh-r">'+lgR()+'</div></div>'
   +'<div class="em"><div><p>Établissement : <b>'+etabTxt()+'</b></p><p>Filière : '+esc(g.filiere)+'</p><p>Groupe : <b>'+esc(g.code)+'</b>'+(g.annee?' · '+esc(g.annee):'')+'</p></div>'
   +'<div><p>Effectif : <b>'+n+'</b></p><p>Seuil d’alerte : <b>'+SEUIL+' h</b></p><p>Édité le '+fd(iso(new Date()))+'</p></div></div>'
   +'<table class="ft rows" style="--rh:'+rhFor(n)+'"><colgroup><col style="width:4%"><col style="width:16%"><col style="width:17%"><col style="width:13%"><col><col><col><col><col></colgroup>'
   +'<thead><tr><th>N°</th><th>CEF</th><th>Nom</th><th>Prénom</th><th>Absences</th><th>Non justifiées</th><th>Retards</th><th>Points retirés</th><th>Conduite /'+fp(CFG.base)+'</th></tr></thead><tbody>'+rows+'</tbody></table>'
   +'<p style="font-size:.8em;margin:6px 0">Barème : 1 point retiré par '+fp(CFG.hpp)+' h d’absence'+(CFG.dedj?'':' non justifiée')+' et par tranche de '+fp(CFG.rpp)+' retards. * Seuil du conseil de discipline atteint (note ≤ '+fp(CFG.cd)+').</p>'
   +'<div class="sg">Surveillant Général :</div>';
}

/* 9. Certificat de scolarité et lettres (avertissement, convocation) pour un stagiaire */
function orgLine(cert){
  return '<div class="org"><span>'+(cert?'Royaume du Maroc<br>':'')+'OFPPT · '+etabTxt()+'</span><span>Année de formation '+esc(DB.set.annee)+'</span></div>';
}
function certSheet(){
  var s=cur(),g=curG();if(!s)return '<p class="note">Aucun stagiaire dans ce groupe.</p>';
  var k='CERT',dd=gv(k,'dateFait')?fd(gv(k,'dateFait')):fd(iso(new Date()));
  function row(l,v,x){return '<div class="atr"><span class="atl">'+l+'</span><span class="atv">'+v+(x||'')+'</span></div>'}
  var nai=s.dn?esc(s.dn+(s.lieu?' à '+s.lieu:'')):dots('',22);
  return '<div class="athd"><div class="athl">'+lgL()+'</div><div class="athr">Office de la Formation Professionnelle<br>et de la Promotion du Travail</div></div>'
  +'<div class="attt">ATTESTATION DE POURSUITE DE FORMATION</div>'
  +'<p class="atref">Réf : '+dots(gv(k,'ref'),14)+'/GS/'+esc((gv(k,'annee')||DB.set.annee||'').slice(0,4))+'</p>'
  +'<p class="atp">Je soussigné(e), Directeur de l’établissement : <b>CENTRE MIXTE DE FORMATION PROFESSIONNELLE AGADIR</b></p>'
  +row('Atteste que le stagiaire :','<b>'+esc(s.nom.toUpperCase()+' '+s.prenom)+'</b>')
  +row('Né le :',nai)
  +row('Niveau de formation :',dots(gv(k,'niveauF'),18))
  +row('Spécialité :',esc(g.filiere)+(g.annee?' ('+esc(yrc(g.annee))+')':''))
  +row('En :',esc(g.annee||''))
  +row('Type de formation :',dots(gv(k,'typeF'),14),'<span class="atm"><i>Mode :</i> '+dots(gv(k,'modeF'),12)+'</span>')
  +row('N° d’inscription :',dots(gv(k,'ninsc'),18))
  +row('Année de formation :',esc(gv(k,'annee')||DB.set.annee))
  +'<p class="atp" style="margin-top:22px"><i>Poursuit sa formation à l’établissement depuis : '+dots(fd(gv(k,'depuis')),14)+'</i></p>'
  +'<p class="atp"><i>Cette attestation est délivrée à l’intéressé(e) pour servir et valoir ce que de droit.</i></p>'
  +'<div class="atdt">Fait à : '+dots(gv(k,'lieuFait'),12)+'<br>Le : '+dd+'</div>'
  +'<div class="atsg"><div><u>Signature et Cachet du<br>Surveillant Général</u></div><div><u>Signature et cachet<br>du Directeur :</u></div></div>';
}
function letterSheet(kind){
  var s=cur(),g=curG();if(!s)return '<p class="note">Aucun stagiaire dans ce groupe.</p>';
  var c=cond(state.group,s),t=c.t,over=t.a>=SEUIL*60,dd=fd(iso(new Date()));
  var info='<table class="certinfo"><tbody><tr><td>Stagiaire</td><td><b>'+esc(s.nom.toUpperCase()+' '+s.prenom)+'</b></td></tr><tr><td>Matricule</td><td>'+esc(s.mat)+'</td></tr><tr><td>Filière</td><td>'+esc(g.filiere)+'</td></tr><tr><td>Groupe · Niveau</td><td>'+esc(state.group)+' · '+esc(g.annee)+'</td></tr></tbody></table>';
  var abs='à ce jour <b>'+fmt(t.a)+'</b> d’absence, dont <b>'+fmt(t.j)+'</b> justifiées et <b>'+fmt(t.a-t.j)+'</b> non justifiées. Le seuil d’alerte fixé par l’établissement est de <b>'+SEUIL+' h</b>.'+(over?' Ce seuil est donc dépassé.':'')+' Votre note de conduite est de <b>'+fp(c.note)+' / '+fp(CFG.base)+'</b> ('+fpt(c.d)+' retiré'+(c.d>1?'s':'')+' : '+fpt(c.pa)+' pour les absences, '+fpt(c.pr)+' pour les '+t.r+' retard'+(t.r>1?'s':'')+').';
  var body;
  if(kind==='AVERT'){
    body='<h2 class="certt">AVERTISSEMENT POUR ABSENCES</h2>'+info
     +'<p class="certp"><b>Objet :</b> Avertissement pour absences répétées.</p>'
     +'<p class="certp">Après vérification du registre des présences, nous constatons que vous totalisez '+abs+'</p>'
     +'<p class="certp">Nous vous invitons à régulariser votre situation et à remettre vos justificatifs éventuels à l’administration dans les meilleurs délais.</p>'
     +'<p class="certp">En cas de nouvelles absences non justifiées, des mesures disciplinaires pourront être appliquées conformément au règlement intérieur de l’établissement.</p>'
     +'<div class="meta" style="margin-top:30px"><div>Fait à ____________, le '+dd+'</div><div style="text-align:center">Le Surveillant Général<br><br><br>(Signature)</div><div style="text-align:center">Le Directeur<br><br><br>(Cachet et signature)</div></div>'
     +'<div class="meta" style="margin-top:18px"><div>Reçu par le stagiaire le ____ / ____ / ______ &nbsp; Signature : ____________</div></div>';
  }else if(kind==='CDISC'){
    body='<h2 class="certt">CONVOCATION AU CONSEIL DE DISCIPLINE</h2>'+info
     +'<p class="certp"><b>Objet :</b> Convocation devant le conseil de discipline.</p>'
     +'<p class="certp">Après vérification de votre assiduité, vous totalisez '+abs+'</p>'
     +'<p class="certp">Votre note de conduite ayant atteint le seuil fixé par le règlement intérieur (<b>'+fp(CFG.cd)+' / '+fp(CFG.base)+'</b> ou moins), vous êtes convoqué(e) devant le conseil de discipline le ____ / ____ / ______ à ____ h ____, accompagné(e) de votre tuteur légal.</p>'
     +'<p class="certp">Vous pouvez présenter vos justificatifs et vos explications à cette occasion. Votre présence est obligatoire.</p>'
     +'<div class="meta" style="margin-top:30px"><div>Fait à ____________, le '+dd+'</div><div style="text-align:center">Le Surveillant Général<br><br><br>(Signature)</div><div style="text-align:center">Le Directeur<br><br><br>(Cachet et signature)</div></div>'
     +'<div class="meta" style="margin-top:18px"><div>Reçu par le stagiaire le ____ / ____ / ______ &nbsp; Signature : ____________</div></div>';
  }else{
    body='<h2 class="certt">CONVOCATION</h2>'+info
     +'<p class="certp"><b>Objet :</b> Convocation au sujet de vos absences.</p>'
     +'<p class="certp">Vous êtes prié(e) de vous présenter au bureau du Surveillant Général le ____ / ____ / ______ à ____ h ____, accompagné(e) de votre tuteur légal et muni(e) de vos justificatifs d’absence.</p>'
     +'<p class="certp">Cette convocation fait suite à votre situation d’assiduité : vous totalisez '+abs+'</p>'
     +'<p class="certp">Votre présence est obligatoire.</p>'
     +'<div class="meta" style="margin-top:30px"><div>Fait à ____________, le '+dd+'</div><div style="text-align:center">Le Surveillant Général<br><br><br>(Cachet et signature)</div></div>';
  }
  return orgLine(false)+body;
}
function sheet(){
  var g=curG();
  switch(state.tpl){
    case 'ABS':return sABS(g);
    case 'CONV':return sCONV(g);
    case 'ERFM':return sERFM(g,false);
    case 'ERFMA':return sERFM(g,true);
    case 'CC':return sCC(g);
    case 'EFFA':return sEFFA(g);
    case 'EFFP':return sEFFP(g);
    case 'REL':return sREL(g);
    case 'AVERT':return letterSheet('AVERT');
    case 'CONVA':return letterSheet('CONVA');
    case 'CDISC':return letterSheet('CDISC');
    default:return certSheet();
  }
}
function fieldInput(f,k){
  var F=FIELDS[f], val=gv(k,f);
  if(F.sel)return '<label class="f">'+F.l+'<select data-opt="'+f+'">'+F.sel.map(function(o){return '<option value="'+esc(o)+'"'+(o===val?' selected':'')+'>'+(o||'(aucune)')+'</option>'}).join('')+'</select></label>';
  return '<label class="f"'+(F.w?' style="flex:1;min-width:220px"':'')+'>'+F.l+'<input type="'+(F.t||'text')+'" data-opt="'+f+'" dir="auto" value="'+esc(val)+'"></label>';
}
/* Fiche individuelle d'absences (impression depuis « Fiche stagiaire ») */
function recsOf(s){
  return DB.rec.filter(function(r){return r.g===state.group&&r.k===s.mat}).sort(function(x,y){return (y.d+y.s).localeCompare(x.d+x.s)});
}
/* Points retirés par une ligne d'historique (absence justifiée = 0, sauf réglage contraire) */
function recPts(r){
  if(r.t==='R')return 0;   // les retards se comptent par tranche, voir cond()
  return (r.j&&!CFG.dedj)?0:ptsOf(r.h);
}
function sName(code){var x=SEANCES.filter(function(s){return s[0]===code})[0];return x?code+' · '+x[1]:code}
function ficheSheet(){
  var s=cur(),g=curG(),t=tot(state.group,s),recs=recsOf(s).slice().reverse();
  var rows=recs.map(function(r){return '<tr><td>'+fd(r.d)+'</td><td>'+esc(sName(r.s))+'</td><td>'+esc(r.mod||'')+'</td><td>'+(r.t==='A'?'Absence':'Retard')+'</td><td>'+(r.h?fmt(r.h):'—')+'</td><td>'+(r.t==='R'?'—':(r.j?'Justifiée ('+esc(r.j)+')':'Non justifiée'))+'</td><td>'+minus(recPts(r))+'</td></tr>'}).join('');
  var base=Math.round((s.abs||0)*60);
  if(base)rows+='<tr><td>Report</td><td colspan="3">Heures importées</td><td>'+fmt(base)+'</td><td>'+fmt(Math.round((s.just||0)*60))+' justifiées</td><td>'+minus(ptsOf(CFG.dedj?base:Math.max(0,base-Math.round((s.just||0)*60)),0))+'</td></tr>';
  var c=cond(state.group,s);
  return '<div class="sheet">'+orgLine(false)+'<h2>Fiche individuelle d’absences</h2>'
  +'<table class="certinfo"><tbody><tr><td>Stagiaire</td><td><b>'+esc(s.nom.toUpperCase()+' '+s.prenom)+'</b></td></tr><tr><td>Matricule</td><td>'+esc(s.mat)+'</td></tr><tr><td>Filière</td><td>'+esc(g.filiere)+'</td></tr><tr><td>Groupe · Niveau</td><td>'+esc(state.group)+' · '+esc(g.annee)+'</td></tr><tr><td>Total des absences</td><td>'+fmt(t.a)+' (dont '+fmt(t.j)+' justifiées, '+fmt(t.a-t.j)+' non justifiées) · '+t.r+' retard(s) ('+fmt(t.rm)+') · Seuil '+SEUIL+' h</td></tr>'
  +'<tr><td>Points retirés</td><td>'+minus(c.d)+' (absences : '+minus(c.pa)+' · retards : '+minus(c.pr)+')</td></tr>'
  +'<tr><td>Note de conduite</td><td><b>'+fp(c.note)+' / '+fp(CFG.base)+'</b>'+(c.cd?' — seuil du conseil de discipline atteint (≤ '+fp(CFG.cd)+')':'')+'</td></tr></tbody></table>'
  +'<table><thead><tr><th>Date</th><th>Séance</th><th>Module</th><th>Type</th><th>Durée</th><th>Justificatif</th><th>Points</th></tr></thead><tbody>'+(rows||'<tr><td colspan="7">Aucune absence enregistrée.</td></tr>')+'</tbody></table>'
  +'<p class="note" style="margin-top:8px;color:#333">Barème : 1 point retiré par '+fp(CFG.hpp)+' h d’absence'+(CFG.dedj?'':' non justifiée')+' et par tranche de '+fp(CFG.rpp)+' retards. Note de départ : '+fp(CFG.base)+'.</p>'
  +'<div class="meta" style="margin-top:22px"><div>Édité le '+fd(iso(new Date()))+'</div><div>Le Surveillant Général : ____________</div></div></div>';
}


/* ---------- 4. Pages ---------- */
function allRows(scope){
  var rows=[];
  GROUPES.forEach(function(g){
    if(!gAllowed(g.code)||(scope!=='ALL'&&g.code!==scope))return;
    (GROUP_ST[g.code]||[]).forEach(function(s){var c=cond(g.code,s);rows.push({g:g.code,s:s,a:c.t.a,j:c.t.j,c:c})});
  });
  return rows;
}
function pDash(){
  var rows=allRows(state.dg),today=iso(new Date()),month=today.slice(0,7);
  var inScope=function(g){return gAllowed(g)&&(state.dg==='ALL'||g===state.dg)};
  var absToday={};DB.rec.forEach(function(r){if(r.d===today&&r.t==='A'&&inScope(r.g))absToday[r.g+'|'+r.k]=1});
  var n=0,a=0;DB.calls.forEach(function(c){if(c.d.slice(0,7)===month&&inScope(c.g)){n+=c.n;a+=c.a}});
  var taux=n?a/n*100:null;
  var nAbs=Object.keys(absToday).length, over=rows.filter(function(r){return r.a>=SEUIL*60}).length, ncd=rows.filter(function(r){return r.c.cd}).length;
  var todo=rows.filter(function(r){return r.a>=SEUIL*30||r.c.cd}).sort(function(x,y){return y.c.d-x.c.d||y.a-x.a});
  var last=DB.calls.filter(function(c){return inScope(c.g)}).slice().sort(function(x,y){return (y.d+y.s).localeCompare(x.d+x.s)}).slice(0,6);
  return '<div class="head"><div><h1>Bonjour, voici la journée</h1><p>'+longDate()+'. Les chiffres sont calculés à partir des appels enregistrés.</p></div><div class="row">'+groupSelect('dgsel',true)+'<button class="btn primary" data-go="appel" type="button">'+ico('appel')+'Faire l’appel</button></div></div>'
  +((DB.set.etab||!isAdmin())?'':'<div class="banner"><span>Le nom de l’établissement n’est pas renseigné : il apparaît entre crochets sur les documents imprimés.</span><button class="btn sm" data-go="param" type="button">Ouvrir les paramètres</button></div>')
  +'<div class="grid4"><div class="kpi"><small>Stagiaires</small><b>'+rows.length+'</b></div>'
  +'<div class="kpi '+(nAbs?'bad':'')+'"><small>Absents aujourd’hui</small><b>'+nAbs+'</b></div>'
  +'<div class="kpi '+(taux!=null&&taux>=5?'warn':'')+'"><small>Taux d’absence du mois</small><b>'+fpct(taux)+'</b></div>'
  +'<div class="kpi '+(over?'bad':'')+'"><small>Seuil dépassé ('+SEUIL+' h)</small><b>'+over+'</b></div>'
  +'<div class="kpi '+(ncd?'bad':'')+'"><small>Conseil de discipline (≤ '+fp(CFG.cd)+'/'+fp(CFG.base)+')</small><b>'+ncd+'</b></div></div>'
  +'<div class="card"><h2>Stagiaires à traiter</h2><p class="note" style="margin:4px 0 10px">Stagiaires à partir de '+fmt(SEUIL*30)+' d’absence (la moitié du seuil de '+SEUIL+' h), ou arrivés au seuil du conseil de discipline. Les réglages sont dans les paramètres.</p>'
  +(todo.length?'<div class="tw"><table><thead><tr><th>Stagiaire</th><th>Groupe</th><th>Matricule</th><th class="n">Heures</th><th class="n">Points retirés</th><th class="n">Conduite</th><th>Progression</th><th></th></tr></thead><tbody>'
    +todo.slice(0,12).map(function(r){return '<tr class="click" data-stu="'+r.s.id+'" data-g="'+esc(r.g)+'"><td>'+esc(r.s.nom+' '+r.s.prenom)+'</td><td class="mono">'+esc(r.g)+'</td><td class="mono">'+esc(r.s.mat)+'</td><td class="n">'+fmt(r.a)+'</td><td class="n">'+minus(r.c.d)+'</td><td class="n"><span class="pill '+cLevel(r.c)+'">'+fp(r.c.note)+' / '+fp(CFG.base)+'</span></td><td>'+bar(r.a)+'</td><td>'+(r.c.cd?cPill(r.c):pill(r.a))+'</td></tr>'}).join('')
    +'</tbody></table></div>'+(todo.length>12?'<p class="note" style="margin-top:8px">+ '+(todo.length-12)+' autres stagiaires.</p>':'')
   :'<div class="empty">Aucun stagiaire à surveiller pour le moment. Les absences apparaîtront ici dès que tu enregistres des appels.</div>')
  +'</div>'
  +pendingCard(inScope)
  +'<div class="card"><h2>Derniers appels</h2>'
  +(last.length?'<div class="tw"><table style="margin-top:8px"><thead><tr><th>Date</th><th>Groupe</th><th>Séance</th><th>Module</th><th class="n">Présents</th><th class="n">Absents</th><th class="n">Retards</th></tr></thead><tbody>'
    +last.map(function(c){return '<tr><td class="mono">'+fd(c.d)+'</td><td class="mono">'+esc(c.g)+'</td><td>'+esc(c.s)+'</td><td>'+esc(c.mod||'—')+'</td><td class="n">'+(c.n-c.a-c.r)+'</td><td class="n">'+c.a+'</td><td class="n">'+c.r+'</td></tr>'}).join('')+'</tbody></table></div>'
   :'<div class="empty">Aucun appel enregistré. Va dans « Appel du jour » pour commencer.</div>')
  +'</div>';
}
/* Demandes de justificatif envoyées par les stagiaires, à valider par le Surveillant Général */
function pendingCard(inScope){
  if(!isAdmin())return '';
  var list=DB.rec.filter(function(r){return r.jreq&&inScope(r.g)});
  if(!list.length)return '';
  return '<div class="card"><h2>Justificatifs à valider ('+list.length+')</h2><p class="note" style="margin:4px 0 10px">Envoyés par les stagiaires. Ouvre la fiche pour valider ou refuser.</p><div class="tw"><table><thead><tr><th>Stagiaire</th><th>Groupe</th><th>Absence du</th><th>Type</th><th>Remarque</th></tr></thead><tbody>'
   +list.slice(0,12).map(function(r){var st=(GROUP_ST[r.g]||[]).filter(function(x){return x.mat===r.k})[0];
     return '<tr class="click" data-stu="'+(st?st.id:'')+'" data-g="'+esc(r.g)+'"><td>'+esc(st?st.nom+' '+st.prenom:r.k)+'</td><td class="mono">'+esc(r.g)+'</td><td class="mono">'+fd(r.d)+'</td><td>'+esc(r.jreq.t)+'</td><td>'+esc(r.jreq.n||'—')+'</td></tr>'}).join('')
   +'</tbody></table></div></div>';
}
function pGroupes(){
  return '<div class="head"><div><h1>Groupes</h1><p>Tous les groupes de la base. Ouvre un groupe pour voir sa liste prête à imprimer.</p></div><div class="row"><button class="btn" id="expxl" type="button">Exporter les absences (Excel)</button><button class="btn" id="impbtn" type="button">Importer Excel</button><button class="btn primary" data-form="grp" type="button">Nouveau groupe</button></div></div>'
  +(state.form==='grp'?'<form class="card formgrid" id="fgrp"><label class="f">Code du groupe<input type="text" id="gcode" required placeholder="Ex. DEV102"></label><label class="f">Filière<input type="text" id="gfil" required placeholder="Ex. Développement Digital"></label><label class="f">Année<select id="gan"><option>1re année</option><option>2e année</option><option>3e année</option></select></label><div class="row" style="align-items:end"><button class="btn primary" type="submit">Créer le groupe</button><button class="btn" data-form="grp" type="button">Annuler</button></div></form>':'')
  +'<div class="card"><div class="tw"><table><thead><tr><th>Code</th><th>Filière</th><th>Année</th><th class="n">Effectif</th><th>Absences</th><th></th><th></th></tr></thead><tbody>'
  +GROUPES.map(function(g){var tx=groupTaux(g.code);return '<tr class="click" data-grp="'+esc(g.code)+'"><td class="mono"><b>'+esc(g.code)+'</b></td><td>'+esc(g.filiere)+'</td><td>'+esc(g.annee)+'</td><td class="n">'+(GROUP_ST[g.code]||[]).length+'</td><td>'+(tx==null?'<span class="pill ok">—</span>':'<span class="pill '+(tx>8?'bad':tx>5?'warn':'ok')+'">'+fpct(tx)+'</span>')+'</td><td style="color:var(--brand);font-weight:600">Ouvrir la liste</td><td><button class="btn sm danger" data-delgrp="'+esc(g.code)+'" type="button">Supprimer</button></td></tr>'}).join('')
  +'</tbody></table></div></div>';
}
function pListe(){
  var t=tp(state.tpl)||{f:[]}, pick='';
  if(state.tpl==='CERT'||state.tpl==='AVERT'||state.tpl==='CONVA'||state.tpl==='CDISC'){
    pick='<label class="f" style="flex:1;min-width:160px">Stagiaire<select id="csel">'+ST.map(function(x){return '<option value="'+x.id+'"'+(cur()&&x.id===cur().id?' selected':'')+'>'+esc(x.nom+' '+x.prenom)+'</option>'}).join('')+'</select></label>';
  }else if(state.tpl==='CONV'){
    pick='<label class="f" style="flex:1;min-width:200px">Stagiaire<select id="vsel"><option value="all"'+(state.convStu==='all'?' selected':'')+'>Tous (une page par stagiaire)</option>'
      +ST.map(function(x){return '<option value="'+x.id+'"'+(String(x.id)===String(state.convStu)?' selected':'')+'>'+esc(x.nom+' '+x.prenom)+'</option>'}).join('')+'</select></label>';
  }
  return '<div class="head"><div><h1>Listes et impression</h1><p>Choisis le groupe puis le format. Les feuilles reprennent les modèles papier du CMFP Agadir. Complète les champs, l’aperçu change tout de suite.</p></div>'+(state.tpl?'<button class="btn primary" id="printList" type="button">'+ico('liste')+'Imprimer cette liste</button>':'')+'</div>'
  +'<div class="card" style="display:flex;flex-direction:column;gap:14px"><div class="row">'+groupSelect()+pick+'</div>'
  +'<div class="cats" role="group" aria-label="Catégorie">'+CATS.map(function(c){return '<button class="cat" data-cat="'+c[0]+'" aria-pressed="'+(c[0]===state.cat)+'">'+c[1]+' <small>'+TPLS.filter(function(x){return x.c===c[0]}).length+'</small></button>'}).join('')+'</div>'
  +(state.cat?'<div class="tpls" role="group" aria-label="Format de liste">'+TPLS.filter(function(x){return x.c===state.cat}).map(function(x){return '<button class="tpl" data-tpl="'+x.k+'" aria-pressed="'+(x.k===state.tpl)+'"><b>'+x.t+'</b><span>'+x.s+'</span></button>'}).join('')+'</div>':'<p class="note">Choisis une catégorie pour voir les formats disponibles.</p>')
  +(t.f.length?'<div class="row">'+t.f.map(function(f){return fieldInput(f,state.tpl)}).join('')+'</div>':'')
  +((state.tpl==='AVERT'||state.tpl==='CONVA'||state.tpl==='CDISC')?'<p class="note">Modèle de lettre à adapter selon le règlement intérieur de l’établissement. Les heures d’absence viennent des appels enregistrés.</p>':'')
  +(state.tpl==='REL'?'<p class="note">Heures et points de conduite calculés à partir des appels enregistrés (et des heures importées d’Excel). Le barème se règle dans les paramètres.</p>':'')
  +'</div>'
  +(state.tpl?'<div class="sheetwrap"><div class="sheet" id="sheet">'+sheet()+'</div></div>'
  +'<p class="note">Aperçu à l’échelle d’une feuille A4. Les points « ..... » restent vides pour être remplis à la main.</p>':'');
}
function counts(){var c={P:0,A:0,R:0};ST.forEach(function(s){c[state.pres[s.id]]++});return c}
function cnt(c){return '<span class="pill ok">'+c.P+' présents</span><span class="pill bad">'+c.A+' absents</span><span class="pill warn">'+c.R+' retards</span>'}
function durCell(id){
  var v=state.pres[id];
  if(v!=='A'&&v!=='R')return '<span class="note">—</span>';
  var m=state.dur[id]||(v==='A'?sessMin():CFG.ret);
  return '<input type="number" class="dur" data-dur="'+id+'" min="1" step="5" value="'+m+'" aria-label="Durée en minutes"> <span class="note">min</span>'+(v==='A'?' <button class="btn" type="button" data-sd="'+id+':150">2h30</button> <button class="btn" type="button" data-sd="'+id+':300">5 h</button>':'')+' <span class="pv" id="pv'+id+'">'+durPv(id)+'</span>';
}
function durPv(id){
  var v=state.pres[id],m=state.dur[id]||(v==='A'?sessMin():CFG.ret);
  return '= '+fmt(m)+' · <b class="pvp '+(v==='A'?'bad':'warn')+'">'+(v==='A'?minus(ptsOf(m)):'')+'</b>';
}
function pAppel(){
  var c=counts();
  return '<div class="head"><div><h1>Appel du jour</h1></div><div class="row"><button class="btn" id="allp" type="button">Tous présents</button><button class="btn primary" id="save" type="button">Enregistrer l’appel</button></div></div>'
  +'<div class="card" style="display:flex;flex-direction:column;gap:14px"><div class="row">'+groupSelect()
  +'<label class="f">Date<input type="date" id="dsel" value="'+state.date+'"></label>'
  +'<label class="f">Séance<select id="ssel">'+SEANCES.map(function(s){return '<option value="'+s[0]+'"'+(s[0]===state.seance?' selected':'')+'>'+s[0]+' · '+s[1]+'</option>'}).join('')+'</select></label>'
  +'<label class="f">Module<input type="text" id="amod" list="modlist" value="'+esc(state.appelMod)+'" placeholder="Facultatif"><datalist id="modlist">'+MODS.map(function(m){return '<option value="'+esc(m)+'">'}).join('')+'</datalist></label>'
  +'<div class="row" id="cnt" style="margin-left:auto">'+cnt(c)+'</div></div>'
  +(state.called?'<p class="note" style="color:var(--warn)">Un appel existe déjà pour cette séance. Enregistrer à nouveau le remplace.</p>':'')
  +(ST.length?'<div class="tw"><table><thead><tr><th>N°</th><th>Stagiaire</th><th class="n">Absences</th><th class="n">Conduite</th><th>Présence</th><th>Durée · points</th></tr></thead><tbody>'
  +ST.map(function(s,i){var v=state.pres[s.id],o=cond(state.group,s);return '<tr><td class="n">'+(i+1)+'</td><td>'+esc(s.nom+' '+s.prenom)+'</td><td class="n"><span class="pill '+level(o.t.a)+'">'+fmt(o.t.a)+'</span></td><td class="n"><span class="pill '+cLevel(o)+'">'+fp(o.note)+' / '+fp(CFG.base)+'</span></td><td><div class="seg" data-id="'+s.id+'">'
    +[['P','Présent'],['A','Absent'],['R','Retard']].map(function(b){return '<button class="'+b[0]+'" data-v="'+b[0]+'" aria-pressed="'+(v===b[0])+'">'+b[1]+'</button>'}).join('')+'</div></td><td id="dc'+s.id+'" class="dcell">'+durCell(s.id)+'</td></tr>'}).join('')
  +'</tbody></table></div>':'<div class="empty">Ce groupe n’a pas encore de stagiaires. Ajoute-en depuis « Fiche stagiaire ».</div>')
  +'</div>';
}
function saveAppel(){
  var g=state.group,d=state.date,s=state.seance;
  if(!isAdmin()&&ROLE!=='form')return;
  if(!gAllowed(g))return toast('Ce groupe ne t’est pas attribué.');
  if(!g||!ST.length)return toast('Aucun stagiaire dans ce groupe.');
  if(!d)return toast('Choisis une date.');
  var dur=SEANCES.filter(function(x){return x[0]===s})[0][2];
  var before={},beforeC={};ST.forEach(function(st){var c0=cond(g,st);before[st.id]=c0.t.a;beforeC[st.id]=c0.cd});
  var oldJ={};DB.rec.forEach(function(r){if(r.g===g&&r.d===d&&r.s===s)oldJ[r.k]=r});
  DB.rec=DB.rec.filter(function(r){return !(r.g===g&&r.d===d&&r.s===s)});
  DB.calls=DB.calls.filter(function(c){return !(c.g===g&&c.d===d&&c.s===s)});
  var a=0,rr=0,mod=(state.appelMod||'').trim();
  ST.forEach(function(st){var v=state.pres[st.id];
    if(v==='A'||v==='R'){var m=Math.round(+state.dur[st.id])||(v==='A'?dur:CFG.ret);
      var o=oldJ[st.mat]||{};DB.rec.push({g:g,k:st.mat,d:d,s:s,t:v,h:m,j:o.j||'',jn:o.jn,jreq:o.jreq,jrej:o.jrej,mod:mod});v==='A'?a++:rr++}});
  DB.calls.push({g:g,d:d,s:s,mod:mod,n:ST.length,a:a,r:rr});
  if(mod&&MODS.indexOf(mod)<0){MODS.push(mod);DB.set.mods=MODS}
  saveDB();state.called=true;
  var over=ST.filter(function(st){return before[st.id]<SEUIL*60&&tot(g,st).a>=SEUIL*60});
  var msg='Appel enregistré : '+a+' absent(s), '+rr+' retard(s).';
  if(over.length)msg+=' Seuil dépassé : '+over.map(function(x){return x.nom+' '+x.prenom}).join(', ')+'.';
  var cdn=ST.filter(function(st){return !beforeC[st.id]&&cond(g,st).cd});
  if(cdn.length)msg+=' Conseil de discipline : '+cdn.map(function(x){return x.nom+' '+x.prenom}).join(', ')+'.';
  toast(msg,(over.length||cdn.length)?8000:3200);
  render();
}
function pFiche(){
  var s=cur();
  var addBtn=isAdmin()?'<button class="btn" data-form="stu" type="button">Nouveau stagiaire</button>':'';
  var stuForm=(isAdmin()&&state.form==='stu')?'<form class="card formgrid" id="fstu"><label class="f">Nom<input type="text" id="snom" required></label><label class="f">Prénom<input type="text" id="spre" required></label><label class="f">Matricule<input type="text" id="smat" placeholder="Automatique si vide"></label><label class="f">CIN<input type="text" id="scin"></label><label class="f">Date de naissance<input type="text" id="sdn" placeholder="jj/mm/aaaa"></label><label class="f">Lieu de naissance<input type="text" id="slieu"></label><div class="row" style="align-items:end"><button class="btn primary" type="submit">Ajouter au groupe '+esc(state.group)+'</button><button class="btn" data-form="stu" type="button">Annuler</button></div></form>':'';
  if(!s)return '<div class="head"><div><h1>Fiche stagiaire</h1><p>Le groupe '+esc(state.group)+' est vide.</p></div><div class="row">'+groupSelect()+addBtn+'</div></div>'+stuForm+'<div class="card empty">Aucun stagiaire dans ce groupe.</div>';
  var c=cond(state.group,s),t=c.t,recs=recsOf(s);
  var jusForm='';
  if(isAdmin()&&state.form==='jus'){
    var lastD=recs.length?recs[0].d:state.date;
    jusForm='<form class="card formgrid" id="fjus"><label class="f">Type de justificatif<select id="jtype">'+JUS_TYPES.map(function(x){return '<option>'+esc(x)+'</option>'}).join('')+'</select></label><label class="f">Du<input type="date" id="jfrom" value="'+lastD+'" required></label><label class="f">Au<input type="date" id="jto" value="'+lastD+'" required></label><div class="row" style="align-items:end"><button class="btn primary" type="submit">Justifier les absences</button><button class="btn" data-form="jus" type="button">Annuler</button></div></form>';
  }
  var rowsH=recs.map(function(r){
    var i=DB.rec.indexOf(r);
    var jc=r.t==='R'?'—':(r.j?'<span class="pill ok">Justifiée</span> <small class="note">'+esc(r.j)+(r.jn?' · '+esc(r.jn):'')+'</small>'
      :(r.jreq?'<span class="pill warn">Demande reçue</span> <small class="note">'+esc(r.jreq.t)+(r.jreq.n?' · '+esc(r.jreq.n):'')+'</small>'
      :(r.jrej?'<span class="pill bad">Refusée</span>':'<span class="pill warn">En attente</span>')));
    var pp=recPts(r);
    var acts=!isAdmin()?'':((r.jreq?'<button class="btn sm primary" data-vjr="'+i+'" type="button">Valider</button> <button class="btn sm" data-rjr="'+i+'" type="button">Refuser</button> ':'')+(r.t==='A'&&r.j?'<button class="btn sm" data-unj="'+i+'" type="button">Annuler</button> ':'')+'<button class="btn sm danger" data-delrec="'+i+'" type="button">Supprimer</button>');
    return '<tr><td class="mono">'+fd(r.d)+'</td><td>'+esc(sName(r.s))+'</td><td>'+esc(r.mod||'—')+'</td><td>'+(r.t==='A'?'<span class="pill bad">Absence</span>':'<span class="pill warn">Retard</span>')+'</td><td class="n">'+(r.h?fmt(r.h):'—')+'</td><td>'+jc+'</td><td class="n"><b class="pvp '+(pp>0?(r.t==='A'?'bad':'warn'):'')+'">'+minus(pp)+'</b></td>'+(isAdmin()?'<td>'+acts+'</td>':'')+'</tr>';
  }).join('');
  var base=Math.round((s.abs||0)*60);
  if(base)rowsH+='<tr><td class="mono">Report</td><td colspan="2">Heures importées depuis Excel</td><td></td><td class="n">'+fmt(base)+'</td><td>'+fmt(Math.round((s.just||0)*60))+' justifiées</td><td class="n"><b class="pvp bad">'+minus(ptsOf(CFG.dedj?base:Math.max(0,base-Math.round((s.just||0)*60)),0))+'</b></td>'+(isAdmin()?'<td></td>':'')+'</tr>';
  var needLetter=t.a>=SEUIL*60;
  return '<div class="head"><div><h1>'+esc(s.prenom+' '+s.nom)+'</h1><p class="mono">Matricule '+esc(s.mat)+' · Groupe '+esc(state.group)+(s.cin?' · CIN '+esc(s.cin.toUpperCase()):'')+'</p></div><div class="row">'+groupSelect()+'<label class="f"><select id="ssel2" aria-label="Choisir un stagiaire">'+ST.map(function(x){return '<option value="'+x.id+'"'+(x.id===s.id?' selected':'')+'>'+esc(x.nom+' '+x.prenom)+'</option>'}).join('')+'</select></label></div></div>'
  +'<div class="row"><button class="btn" id="printFiche" type="button">'+ico('liste')+'Imprimer la fiche</button>'+(isAdmin()?'<button class="btn'+(needLetter?' primary':'')+'" data-letter="AVERT" type="button">Avertissement</button><button class="btn" data-letter="CONVA" type="button">Convocation</button><button class="btn'+(c.cd?' primary':'')+'" data-letter="CDISC" type="button">Conseil de discipline</button>':'')+addBtn+'</div>'
  +stuForm
  +(c.cd?'<div class="banner" style="background:var(--bad-soft);color:var(--bad);border-color:var(--bad)"><span>Note de conduite '+fp(c.note)+' / '+fp(CFG.base)+' : le seuil du conseil de discipline (≤ '+fp(CFG.cd)+') est atteint.</span>'+(isAdmin()?'<button class="btn sm" data-letter="CDISC" type="button">Convocation au conseil</button>':'')+'</div>':'')
  +'<div class="grid4"><div class="kpi"><small>Heures d’absence</small><b>'+fmt(t.a)+'</b></div><div class="kpi"><small>Justifiées</small><b>'+fmt(t.j)+'</b></div><div class="kpi '+(level(t.a)==='ok'?'':level(t.a))+'"><small>Non justifiées</small><b>'+fmt(t.a-t.j)+'</b></div><div class="kpi"><small>Retards</small><b>'+t.r+'</b><small>'+fmt(t.rm)+' au total</small></div><div class="kpi"><small>Statut heures</small><b style="font-size:16px;padding-top:8px">'+pill(t.a)+'</b></div></div>'
  +'<div class="card"><h2>Conduite</h2><div class="grid4" style="margin-top:10px"><div class="kpi '+(c.d>0?'warn':'')+'"><small>Points retirés (absences)</small><b>'+minus(c.pa)+'</b><small>'+fmt(CFG.dedj?t.a:t.a-t.j)+(CFG.dedj?'':' non justifiées')+' ÷ '+fp(CFG.hpp)+' h</small></div>'
  +'<div class="kpi '+(c.pr>0?'warn':'')+'"><small>Points retirés (retards)</small><b>'+minus(c.pr)+'</b><small>'+t.r+' retard(s) ÷ '+fp(CFG.rpp)+'</small></div>'
  +'<div class="kpi '+(c.d>0?'bad':'')+'"><small>Total retiré</small><b>'+minus(c.d)+'</b></div>'
  +'<div class="kpi '+(c.cd?'bad':(c.warn?'warn':''))+'"><small>Note de conduite</small><b>'+fp(c.note)+' / '+fp(CFG.base)+'</b><small>'+cPill(c)+'</small></div></div>'
  +'<div style="margin-top:12px"><div class="bar '+cLevel(c)+'"><i style="width:'+Math.min(100,c.d/Math.max(.01,CFG.base-CFG.cd)*100)+'%"></i></div><p class="note" style="margin-top:6px">Progression vers le conseil de discipline : à '+fp(CFG.base-CFG.cd)+' points retirés (note ≤ '+fp(CFG.cd)+' / '+fp(CFG.base)+').</p></div></div>'
  +'<div class="card"><h2>Progression vers le seuil d’alerte ('+SEUIL+' h)</h2><div style="margin-top:10px">'+bar(t.a)+'</div></div>'
  +jusForm
  +'<div class="card"><div class="row" style="justify-content:space-between;margin-bottom:8px"><h2>Historique</h2>'+(isAdmin()?'<button class="btn" data-form="jus" type="button">Ajouter un justificatif</button>':'')+'</div>'
  +(rowsH?'<div class="tw"><table><thead><tr><th>Date</th><th>Séance</th><th>Module</th><th>Type</th><th class="n">Durée</th><th>Justificatif</th><th class="n">Points retirés</th>'+(isAdmin()?'<th></th>':'')+'</tr></thead><tbody>'+rowsH+'</tbody></table></div>':'<p class="note">Aucune absence enregistrée.</p>')+'</div>'
  +(isAdmin()?'<div><button class="btn sm danger" data-delstu="'+s.id+'" type="button">Supprimer ce stagiaire</button></div>':'');
}
/* Espace stagiaire : sa conduite, ses absences, et la possibilité d'envoyer un justificatif (rien d'autre n'est modifiable) */
function meStu(){return ME?(GROUP_ST[state.group]||[]).filter(function(x){return x.mat===ME.mat})[0]:null}
function pMoi(){
  var s=meStu();
  if(!s)return '<div class="card empty">Compte introuvable. Contacte l’administration.</div>';
  var g=curG(),c=cond(state.group,s),t=c.t,recs=recsOf(s);
  var gsel=ME.gs.length>1?'<label class="f">Groupe<select id="gsel">'+ME.gs.map(function(x){return '<option'+(x===state.group?' selected':'')+'>'+esc(x)+'</option>'}).join('')+'</select></label>':'';
  var jusForm='';
  if(state.form==='jusS'&&DB.rec[state.jrec]){
    var r0=DB.rec[state.jrec];
    jusForm='<form class="card formgrid" id="fjusS"><p class="note" style="grid-column:1/-1">Absence du <b>'+fd(r0.d)+'</b> · '+esc(sName(r0.s))+' · '+fmt(r0.h)+'. L’administration validera ton justificatif.</p>'
     +'<label class="f">Type de justificatif<select id="jtype">'+JUS_TYPES.map(function(x){return '<option>'+esc(x)+'</option>'}).join('')+'</select></label>'
     +'<label class="f">Remarque (facultatif)<input type="text" id="jnote" maxlength="200" placeholder="Ex. certificat remis au bureau"></label>'
     +'<div class="row" style="align-items:end"><button class="btn primary" type="submit">Envoyer le justificatif</button><button class="btn" data-form="jusS" type="button">Annuler</button></div></form>';
  }
  var rowsH=recs.map(function(r){
    var i=DB.rec.indexOf(r),pp=recPts(r),jc,act='';
    if(r.t==='R')jc='—';
    else if(r.j)jc='<span class="pill ok">Justifiée</span> <small class="note">'+esc(r.j)+'</small>';
    else if(r.jreq)jc='<span class="pill warn">Envoyé · en attente de validation</span> <small class="note">'+esc(r.jreq.t)+'</small>';
    else{jc=r.jrej?'<span class="pill bad">Refusée</span>':'<span class="pill warn">Non justifiée</span>';act='<button class="btn sm" data-jusabs="'+i+'" type="button">'+(r.jrej?'Renvoyer':'Justifier')+'</button>'}
    return '<tr><td class="mono">'+fd(r.d)+'</td><td>'+esc(sName(r.s))+'</td><td>'+esc(r.mod||'—')+'</td><td>'+(r.t==='A'?'<span class="pill bad">Absence</span>':'<span class="pill warn">Retard</span>')+'</td><td class="n">'+(r.h?fmt(r.h):'—')+'</td><td>'+jc+'</td><td class="n"><b class="pvp '+(pp>0?(r.t==='A'?'bad':'warn'):'')+'">'+minus(pp)+'</b></td><td>'+act+'</td></tr>';
  }).join('');
  var base=Math.round((s.abs||0)*60);
  if(base)rowsH+='<tr><td class="mono">Report</td><td colspan="2">Heures importées</td><td></td><td class="n">'+fmt(base)+'</td><td>'+fmt(Math.round((s.just||0)*60))+' justifiées</td><td class="n"><b class="pvp bad">'+minus(ptsOf(CFG.dedj?base:Math.max(0,base-Math.round((s.just||0)*60)),0))+'</b></td><td></td></tr>';
  return '<div class="head"><div><h1>'+esc(s.prenom+' '+s.nom)+'</h1><p class="mono">Matricule '+esc(s.mat)+' · Groupe '+esc(state.group)+' · '+esc(g.filiere||'')+'</p></div><div class="row">'+gsel+'</div></div>'
  +(c.cd?'<div class="banner" style="background:var(--bad-soft);color:var(--bad);border-color:var(--bad)"><span>Ta note de conduite est de '+fp(c.note)+' / '+fp(CFG.base)+' : le seuil du conseil de discipline (≤ '+fp(CFG.cd)+') est atteint.</span></div>'
    :(c.warn?'<div class="banner"><span>Attention : ta note de conduite baisse ('+fp(c.note)+' / '+fp(CFG.base)+'). Pense à justifier tes absences.</span></div>':''))
  +'<div class="card"><h2>Ma conduite</h2><div class="grid4" style="margin-top:10px"><div class="kpi '+(c.cd?'bad':(c.warn?'warn':''))+'"><small>Note de conduite</small><b>'+fp(c.note)+' / '+fp(CFG.base)+'</b><small>'+cPill(c)+'</small></div>'
  +'<div class="kpi '+(c.d>0?'bad':'')+'"><small>Points retirés au total</small><b>'+minus(c.d)+'</b></div>'
  +'<div class="kpi '+(c.pa>0?'warn':'')+'"><small>Points retirés (absences)</small><b>'+minus(c.pa)+'</b></div>'
  +'<div class="kpi '+(c.pr>0?'warn':'')+'"><small>Points retirés (retards)</small><b>'+minus(c.pr)+'</b><small>'+t.r+' retard(s)</small></div></div>'
  +'<div style="margin-top:12px"><div class="bar '+cLevel(c)+'"><i style="width:'+Math.min(100,c.d/Math.max(.01,CFG.base-CFG.cd)*100)+'%"></i></div><p class="note" style="margin-top:6px">Barème : 1 point retiré par '+fp(CFG.hpp)+' h d’absence'+(CFG.dedj?'':' non justifiée')+' et par tranche de '+fp(CFG.rpp)+' retards. Conseil de discipline si la note est ≤ '+fp(CFG.cd)+' / '+fp(CFG.base)+'.</p></div></div>'
  +'<div class="grid4"><div class="kpi"><small>Heures d’absence</small><b>'+fmt(t.a)+'</b></div><div class="kpi"><small>Justifiées</small><b>'+fmt(t.j)+'</b></div><div class="kpi '+(level(t.a)==='ok'?'':level(t.a))+'"><small>Non justifiées</small><b>'+fmt(t.a-t.j)+'</b></div><div class="kpi"><small>Seuil d’alerte</small><b>'+SEUIL+' h</b><small>'+pill(t.a)+'</small></div></div>'
  +jusForm
  +'<div class="card"><h2>Mes absences et retards</h2>'
  +(rowsH?'<div class="tw"><table style="margin-top:8px"><thead><tr><th>Date</th><th>Séance</th><th>Module</th><th>Type</th><th class="n">Durée</th><th>Justificatif</th><th class="n">Points retirés</th><th></th></tr></thead><tbody>'+rowsH+'</tbody></table></div>':'<p class="note" style="margin-top:8px">Aucune absence enregistrée. Continue ainsi !</p>')+'</div>';
}
/* Comptes formateurs (Paramètres) : identifiant, mot de passe et groupes attribués */
function pForm(){
  var us=DB.users||[];
  return '<div class="card" style="display:flex;flex-direction:column;gap:12px"><h2>Comptes formateurs</h2><p class="note">Un formateur voit seulement ses groupes : tableau de bord, appel du jour et fiches en lecture seule. Les stagiaires se connectent avec leur matricule (CEF) et leur CIN comme mot de passe (date de naissance jjmmaaaa si le CIN manque).</p>'
  +(us.length?'<div class="tw"><table><thead><tr><th>Nom</th><th>Identifiant</th><th>Groupes</th><th></th></tr></thead><tbody>'
    +us.map(function(u){return '<tr><td><b>'+esc(u.nom)+'</b></td><td class="mono">'+esc(u.login)+'</td><td style="white-space:normal">'+esc((u.g||[]).join(', ')||'Aucun groupe')+'</td><td><button class="btn sm" data-gf="'+u.id+'" type="button">Groupes</button> <button class="btn sm" data-pwf="'+u.id+'" type="button">Nouveau mot de passe</button> <button class="btn sm danger" data-delf="'+u.id+'" type="button">Supprimer</button></td></tr>'}).join('')+'</tbody></table></div>':'<p class="note">Aucun formateur pour le moment.</p>')
  +'<form id="ffor" class="formgrid"><label class="f">Nom complet<input type="text" id="fnom" required></label><label class="f">Identifiant<input type="text" id="flogin" required autocomplete="off" placeholder="Ex. m.alami"></label><label class="f">Mot de passe (4 car. min.)<input type="text" id="fpw" required minlength="4" autocomplete="off"></label>'
  +'<label class="f" style="grid-column:1/-1">Groupes attribués<select id="fgsel" multiple size="6" style="width:100%">'+GROUPES.map(function(g){return '<option value="'+esc(g.code)+'">'+esc(g.code)+' · '+esc(g.filiere)+'</option>'}).join('')+'</select><span class="note">Ctrl (ou Cmd) + clic pour en choisir plusieurs.</span></label>'
  +'<div class="row" style="align-items:end"><button class="btn primary" type="submit">Ajouter le formateur</button></div></form></div>';
}
function pParam(){
  return '<div class="head"><div><h1>Paramètres</h1><p>Ces réglages apparaissent sur les documents imprimés et dans le calcul des alertes.</p></div></div>'
  +'<form class="card" id="fset" style="display:flex;flex-direction:column;gap:12px"><div class="formgrid">'
  +'<label class="f">Nom de l’établissement<input type="text" id="setetab" value="'+esc(DB.set.etab)+'" placeholder="Ex. CMFP Agadir"></label>'
  +'<label class="f">Année de formation<input type="text" id="setannee" value="'+esc(DB.set.annee)+'"></label>'
  +'<label class="f">Seuil d’alerte (heures d’absence)<input type="number" id="setseuil" min="1" step="1" value="'+SEUIL+'"></label></div>'
  +'<h2 style="margin-top:6px">Conduite (points retirés)</h2><div class="formgrid">'
  +'<label class="f">Note de conduite de départ<input type="number" id="setbase" min="1" step="1" value="'+CFG.base+'"></label>'
  +'<label class="f">Heures d’absence pour 1 point<input type="number" id="sethpp" min="0.5" step="0.5" value="'+CFG.hpp+'"></label>'
  +'<label class="f">Nombre de retards pour 1 point<input type="number" id="setrpp" min="1" step="1" value="'+CFG.rpp+'"></label>'
  +'<label class="f">Durée par défaut d’un retard (min)<input type="number" id="setret" min="1" step="5" value="'+CFG.ret+'"></label>'
  +'<label class="f">Conseil de discipline si note ≤<input type="number" id="setcd" min="0" step="0.5" value="'+CFG.cd+'"></label></div>'
  +'<label class="f" style="flex-direction:row;align-items:center;gap:8px"><input type="checkbox" id="setdedj"'+(CFG.dedj?' checked':'')+'> Retirer aussi des points pour les absences justifiées (par défaut : seules les non justifiées comptent)</label>'
  +'<p class="note">Exemple avec le barème actuel : 2h30 d’absence = '+fpt(ptsOf(150))+' retiré · '+fp(CFG.hpp)+' h = '+fpt(ptsOf(CFG.hpp*60))+'.</p>'
  +'<label class="f">Modules proposés dans l’appel (un par ligne)<textarea id="setmods">'+esc(MODS.join('\n'))+'</textarea></label>'
  +'<div class="row"><button class="btn primary" type="submit">Enregistrer les paramètres</button></div></form>'
  +pForm()
  +'<div class="card" style="display:flex;flex-direction:column;gap:10px"><h2>Données</h2><p class="note">Les groupes, stagiaires, absences et appels restent uniquement en mémoire pendant cette session. Au prochain chargement, l’application repart avec 0 stagiaire. Aucun import Excel n’est enregistré dans le navigateur.</p>'
  +'<div class="row"><button class="btn" id="bkexp" type="button">Exporter une sauvegarde (.json)</button><button class="btn" id="bkimp" type="button">Importer une sauvegarde</button><button class="btn danger" id="rstabs" type="button">Effacer toutes les absences</button></div>'
  +'<p class="note">'+DB.rec.length+' absence(s) et retard(s) enregistrés, '+DB.calls.length+' appel(s).</p></div>';
}
function pSecu(){
  return '<div class="head"><div><h1>Mot de passe</h1><p>Change ton mot de passe ou génère un nouveau code de récupération. Le mot de passe actuel est demandé dans les deux cas.</p></div></div>'
  +'<div class="card secu"><label class="f" for="cpw">Mot de passe actuel<input id="cpw" type="password" autocomplete="current-password"></label>'
  +'<label class="f" for="npw">Nouveau mot de passe<input id="npw" type="password" autocomplete="new-password"></label>'
  +'<label class="f" for="npw2">Confirmer le nouveau mot de passe<input id="npw2" type="password" autocomplete="new-password"></label>'
  +'<p class="lerr" id="smsg" role="alert" hidden></p>'
  +'<div class="row"><button class="btn primary" id="csave" type="button">Changer le mot de passe</button><button class="btn" id="ncode" type="button">Nouveau code de récupération</button></div>'
  +'<div id="scode"></div></div>';
}
var RENDER={moi:pMoi,dash:pDash,groupes:pGroupes,liste:pListe,appel:pAppel,fiche:pFiche,param:pParam,secu:pSecu};


/* ---------- 5. Sauvegarde, export, rendu, événements, impression ---------- */
function download(name,blob){var a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=name;document.body.appendChild(a);a.click();setTimeout(function(){URL.revokeObjectURL(a.href);a.remove()},500)}
function exportBackup(){
  var data={v:1,date:iso(new Date()),groupes:GROUPES,students:GROUP_ST,db:DB};
  download('stagiflow_sauvegarde_'+iso(new Date())+'.json',new Blob([JSON.stringify(data)],{type:'application/json'}));
  toast('Sauvegarde téléchargée.');
}
function importBackup(file){
  if(!file)return;
  var rd=new FileReader();
  rd.onload=function(ev){
    try{
      var d=JSON.parse(ev.target.result);
      if(!d||!d.groupes||!d.students||!d.db)throw 0;
      if(!confirm('Remplacer toutes les données actuelles par cette sauvegarde ?'))return;
      GROUPES.length=0;d.groupes.forEach(function(x){GROUPES.push(x)});GROUP_ST=d.students;
      DB.rec=d.db.rec||[];DB.calls=d.db.calls||[];DB.users=d.db.users||[];for(var k in (d.db.set||{}))DB.set[k]=d.db.set[k];
      applySet();saveGroups();saveDB();
      switchGroup(GROUPES.length?GROUPES[0].code:'');render();toast('Sauvegarde restaurée.');
    }catch(e){toast('Fichier de sauvegarde invalide.')}
  };
  rd.readAsText(file);
}
function exportXlsx(){
  if(!window.XLSX)return toast('Bibliothèque Excel non chargée. Vérifie la connexion internet puis réessaie.',4500);
  var sum=[['Groupe','Matricule','Nom','Prénom','Heures d’absence','Justifiées','Non justifiées','Retards','Heures de retard','Points retirés (absences)','Points retirés (retards)','Total points retirés','Note de conduite','Statut heures','Conduite']],who={};
  GROUPES.forEach(function(g){(GROUP_ST[g.code]||[]).forEach(function(s){
    var c=cond(g.code,s),t=c.t;who[g.code+'|'+s.mat]=s;
    sum.push([g.code,s.mat,s.nom,s.prenom,+(t.a/60).toFixed(2),+(t.j/60).toFixed(2),+((t.a-t.j)/60).toFixed(2),t.r,+(t.rm/60).toFixed(2),c.pa,c.pr,c.d,c.note,statusTxt(t.a),c.cd?'Conseil de discipline':(c.warn?'À surveiller':'Normale')]);
  })});
  var det=[['Date','Groupe','Matricule','Nom','Prénom','Séance','Module','Type','Durée (h)','Justification','Points retirés']];
  DB.rec.slice().sort(function(x,y){return (x.d+x.s).localeCompare(y.d+y.s)}).forEach(function(r){
    var s=who[r.g+'|'+r.k]||{nom:'',prenom:''};
    det.push([fd(r.d),r.g,r.k,s.nom,s.prenom,r.s,r.mod||'',r.t==='A'?'Absence':'Retard',+(r.h/60).toFixed(2),r.t==='R'?'':(r.j||'Non justifiée'),recPts(r)]);
  });
  var wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(sum),'Récapitulatif');
  XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(det),'Détail');
  XLSX.writeFile(wb,'absences_StagiFlow_'+iso(new Date())+'.xlsx');
  toast('Fichier Excel téléchargé.');
}

/* Impression : une fenêtre propre avec print.css + sheets.css (même dossier que index.html) */
function printSheet(html){
  var w=window.open('','_blank');
  if(!w){toast('Autorise les fenêtres pop-up pour imprimer.');return}
  var base=new URL('./',location.href).href;
  w.document.open();
  w.document.write('<!doctype html><html lang="fr"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>StagiFlow — Impression</title>'
    +'<link rel="stylesheet" href="'+base+'print.css"><link rel="stylesheet" href="'+base+'sheets.css"></head><body>'+html+'</body></html>');
  w.document.close();
  var done=false;
  function go(){if(done||w.closed)return;done=true;w.focus();w.print()}
  w.addEventListener('load',function(){setTimeout(go,200)});
  setTimeout(go,2500);
}

function go(p){if(!pageOk(p))p=pagesFor()[0][0];state.page=p;state.form=null;render();window.scrollTo(0,0)}
function render(){
  if(!pageOk(state.page))state.page=pagesFor()[0][0];
  var who=isAdmin()?'':'<div class="who"><b>'+esc(ROLE==='form'?ME.nom:(meStu()?meStu().prenom+' '+meStu().nom:'Stagiaire'))+'</b><span>'+(ROLE==='form'?'Formateur':'Stagiaire')+'</span></div>';
  $('nav').innerHTML=who+pagesFor().map(function(p){return '<button class="nav" data-page="'+p[0]+'"'+(p[0]===state.page?' aria-current="page"':'')+'>'+ico(p[0])+p[1]+'</button>'}).join('');
  $('lock').textContent=isAdmin()?'Verrouiller':'Se déconnecter';
  $('main').innerHTML=RENDER[state.page]();
}
function refreshSheet(){var sh=$('sheet');if(sh)sh.innerHTML=sheet()}

/* Droits : le Surveillant Général peut tout faire ; le formateur ne fait que l'appel et la consultation ; le stagiaire ne peut qu'envoyer un justificatif */
function canClick(el){
  if(isAdmin())return true;
  var d=el.dataset;
  if(ROLE==='stu')return !!(d.page||d.jusabs||d.form==='jusS');
  return !!(d.page||d.go||d.stu||d.v||d.sd||el.id==='save'||el.id==='allp'||el.id==='printFiche');
}
var CLICK_SEL='[data-page],[data-go],[data-grp],[data-stu],[data-tpl],[data-cat],[data-v],[data-form],[data-letter],[data-delgrp],[data-delstu],[data-delrec],[data-unj],[data-jusabs],[data-vjr],[data-rjr],[data-delf],[data-pwf],[data-gf],[data-sd],#save,#allp,#printList,#printFiche,#expxl,#impbtn,#bkexp,#bkimp,#rstabs';
document.addEventListener('click',function(e){
  var el=e.target.closest(CLICK_SEL);if(!el)return;
  var d=el.dataset;
  if(!canClick(el))return toast('Action non autorisée avec ce compte.');
  if(el.id==='impbtn')return $('xlin').click();
  if(el.id==='expxl')return exportXlsx();
  if(el.id==='bkexp')return exportBackup();
  if(el.id==='bkimp')return $('bkin').click();
  if(el.id==='rstabs'){
    if(confirm('Effacer toutes les absences et tous les appels enregistrés ? Les groupes et stagiaires sont conservés.')){DB.rec=[];DB.calls=[];saveDB();loadPres();render();toast('Absences effacées.')}
    return;
  }
  if(el.id==='save')return saveAppel();
  if(el.id==='allp'){ST.forEach(function(s){state.pres[s.id]='P'});return render()}
  if(el.id==='printList'){
    var sh=$('sheet');
    if(!sh||!sh.innerHTML.trim())return toast('Aucune liste à imprimer.');
    return printSheet(sh.outerHTML);
  }
  if(el.id==='printFiche'){if(!cur())return;return printSheet(ficheSheet())}
  if(d.page)return go(d.page);
  if(d.go)return go(d.go);
  if(d.grp){switchGroup(d.grp);return go('liste')}
  if(d.stu){if(d.g&&d.g!==state.group)switchGroup(d.g);state.student=+d.stu;return go('fiche')}
  if(d.cat){state.cat=d.cat;var f1=TPLS.filter(function(x){return x.c===d.cat});if(!f1.some(function(x){return x.k===state.tpl}))state.tpl='';return render()}
  if(d.tpl){state.tpl=d.tpl;state.cat=tp(d.tpl).c;return render()}
  if(d.form){state.form=state.form===d.form?null:d.form;return render()}
  if(d.letter){state.tpl=d.letter;state.cat=tp(d.letter).c;return go('liste')}
  if(d.delgrp){
    var code=d.delgrp,n=(GROUP_ST[code]||[]).length;
    if(!confirm('Supprimer le groupe '+code+' et ses '+n+' stagiaire(s) ? Cette action est définitive.'))return;
    var gi=GROUPES.map(function(g){return g.code}).indexOf(code);if(gi>-1)GROUPES.splice(gi,1);
    delete GROUP_ST[code];
    DB.rec=DB.rec.filter(function(r){return r.g!==code});DB.calls=DB.calls.filter(function(c){return c.g!==code});
    saveGroups();saveDB();
    if(state.group===code)switchGroup(GROUPES.length?GROUPES[0].code:'');
    if(state.dg===code)state.dg='ALL';
    render();return toast('Groupe supprimé.');
  }
  if(d.delstu){
    var s=cur();if(!s||!confirm('Supprimer '+s.nom+' '+s.prenom+' et ses absences ? Cette action est définitive.'))return;
    ST.splice(ST.indexOf(s),1);
    DB.rec=DB.rec.filter(function(r){return !(r.g===state.group&&r.k===s.mat)});
    saveGroups();saveDB();state.student=ST.length?ST[0].id:null;loadPres();render();return toast('Stagiaire supprimé.');
  }
  if(d.delrec){
    var dr=DB.rec[+d.delrec];if(!dr)return;
    var dst=(GROUP_ST[dr.g]||[]).filter(function(x){return x.mat===dr.k})[0];
    if(!confirm('Supprimer '+(dr.t==='A'?'cette absence':'ce retard')+' ?\n\n'+(dst?dst.nom+' '+dst.prenom+' · ':'')+'Groupe '+dr.g+'\n'+fd(dr.d)+' · '+sName(dr.s)+' · '+(dr.h?fmt(dr.h):'—')+'\n\nLa note de conduite sera recalculée. Cette action est définitive.'))return;
    DB.rec.splice(+d.delrec,1);saveDB();loadPres();render();return toast('Ligne supprimée.');
  }
  if(d.unj){var r=DB.rec[+d.unj];if(r&&confirm('Annuler le justificatif de cette absence du '+fd(r.d)+' ? Elle redeviendra non justifiée et les points seront recalculés.')){r.j='';delete r.jn;saveDB();render();toast('Justificatif annulé.')}return}
  if(d.jusabs){var ja=DB.rec[+d.jusabs],me=meStu();if(!ja||!me||ja.g!==state.group||ja.k!==me.mat||ja.t!=='A'||ja.j)return;state.jrec=+d.jusabs;state.form='jusS';return render()}
  if(d.vjr){var v1=DB.rec[+d.vjr];if(v1&&v1.jreq){v1.j=v1.jreq.t;v1.jn=v1.jreq.n||'';delete v1.jreq;delete v1.jrej;saveDB();render();toast('Justificatif validé.')}return}
  if(d.rjr){var v2=DB.rec[+d.rjr];if(v2&&v2.jreq&&confirm('Refuser ce justificatif ? Le stagiaire pourra en renvoyer un autre.')){delete v2.jreq;v2.jrej=1;saveDB();render();toast('Justificatif refusé.')}return}
  if(d.delf){
    var uf=(DB.users||[]).filter(function(x){return String(x.id)===d.delf})[0];
    if(uf&&confirm('Supprimer le compte formateur '+uf.nom+' ?')){DB.users=DB.users.filter(function(x){return x!==uf});saveDB();render();toast('Compte supprimé.')}
    return;
  }
  if(d.pwf){
    var up=(DB.users||[]).filter(function(x){return String(x.id)===d.pwf})[0];if(!up)return;
    var np=prompt('Nouveau mot de passe pour '+up.nom+' (4 caractères minimum) :');
    if(np==null)return;if(np.length<4)return toast('Mot de passe trop court.');
    hashTxt(up.s+':fu:'+np).then(function(h){up.h=h;saveDB();toast('Mot de passe modifié.')});return;
  }
  if(d.gf){
    var ug=(DB.users||[]).filter(function(x){return String(x.id)===d.gf})[0];if(!ug)return;
    var tx=prompt('Groupes de '+ug.nom+' (codes séparés par des virgules) :',(ug.g||[]).join(', '));
    if(tx==null)return;
    var codes=tx.split(/[,;\s]+/).map(function(x){return x.trim().toUpperCase()}).filter(Boolean);
    var bad=codes.filter(function(c){return !GROUPES.some(function(g){return g.code.toUpperCase()===c})});
    if(bad.length)return toast('Groupe(s) introuvable(s) : '+bad.join(', '),4000);
    ug.g=codes.map(function(c){return GROUPES.filter(function(g){return g.code.toUpperCase()===c})[0].code});saveDB();render();return toast('Groupes mis à jour.');
  }
  if(d.sd){var q=d.sd.split(':');state.dur[q[0]]=+q[1];$('dc'+q[0]).innerHTML=durCell(+q[0]);return}
  if(d.v){
    var id=el.closest('.seg').dataset.id,prev=state.pres[id];state.pres[id]=d.v;
    if(d.v==='P')delete state.dur[id];else if(prev!==d.v)state.dur[id]=d.v==='A'?sessMin():CFG.ret;
    el.closest('.seg').querySelectorAll('button').forEach(function(b){b.setAttribute('aria-pressed',b===el)});
    $('dc'+id).innerHTML=durCell(id);
    $('cnt').innerHTML=cnt(counts());return;
  }
});
document.addEventListener('change',function(e){
  var t=e.target;
  if(!isAdmin()&&(t.id==='xlin'||t.id==='bkin'))return;
  if(t.id==='gsel'){switchGroup(t.value);render()}
  else if(t.id==='dgsel'){state.dg=t.value;render()}
  else if(t.id==='xlin'){importFile(t.files[0]);t.value=''}
  else if(t.id==='bkin'){importBackup(t.files[0]);t.value=''}
  else if(t.id==='ssel'){state.seance=t.value;loadPres();render()}
  else if(t.id==='dsel'){if(t.value){state.date=t.value;loadPres();render()}}
  else if(t.id==='ssel2'){state.student=+t.value;render()}
  else if(t.id==='csel'){state.student=+t.value;refreshSheet()}
  else if(t.id==='vsel'){state.convStu=t.value;refreshSheet()}
});
document.addEventListener('input',function(e){
  var t=e.target;
  if(t.id==='amod'){state.appelMod=t.value}
  else if(t.dataset&&t.dataset.dur){var m=Math.round(+t.value);state.dur[t.dataset.dur]=m>0?m:0;var pv=$('pv'+t.dataset.dur);if(pv)pv.innerHTML=durPv(t.dataset.dur)}
});
/* Champs des formats papier (date, horaire, salle...) : l'aperçu se met à jour à chaque frappe */
function onOpt(e){
  var t=e.target;if(!t||!t.dataset||!t.dataset.opt)return;
  var o=state.opts[state.tpl]=state.opts[state.tpl]||{};o[t.dataset.opt]=t.value;refreshSheet();
}
document.addEventListener('input',onOpt);
document.addEventListener('change',onOpt);

function numPos(id,def,min){var v=parseFloat($(id).value);return isNaN(v)||v<min?def:v}
document.addEventListener('submit',function(e){
  var f=e.target;if(!f||!f.id||f.id==='lf')return;
  e.preventDefault();
  if(!isAdmin()&&!(ROLE==='stu'&&f.id==='fjusS'))return;
  if(f.id==='fjusS'){
    var r1=DB.rec[state.jrec],me1=meStu(),jt=$('jtype').value;
    if(!r1||!me1||r1.g!==state.group||r1.k!==me1.mat||r1.t!=='A'||r1.j||JUS_TYPES.indexOf(jt)<0)return toast('Justificatif impossible pour cette ligne.');
    r1.jreq={t:jt,n:$('jnote').value.trim().slice(0,200),d:iso(new Date())};delete r1.jrej;
    saveDB();state.form=null;state.jrec=-1;render();toast('Justificatif envoyé. Il sera validé par l’administration.',4000);
  }else if(f.id==='ffor'){
    var fn=$('fnom').value.trim(),fl=$('flogin').value.trim().toLowerCase(),fpw=$('fpw').value;
    var fg=Array.prototype.filter.call($('fgsel').options,function(o){return o.selected}).map(function(o){return o.value});
    if(!fn||!fl||fpw.length<4)return toast('Renseigne le nom, l’identifiant et un mot de passe de 4 caractères minimum.',4000);
    if(DB.users.some(function(u){return u.login===fl}))return toast('Cet identifiant existe déjà.');
    var nu={id:Date.now(),nom:fn,login:fl,s:newSalt(),g:fg};
    hashTxt(nu.s+':fu:'+fpw).then(function(h){nu.h=h;DB.users.push(nu);saveDB();render();toast('Formateur '+fn+' ajouté.')});
  }else if(f.id==='fgrp'){
    var code=$('gcode').value.trim().toUpperCase(),fil=$('gfil').value.trim();
    if(!code||!fil)return;
    if(GROUPES.some(function(g){return g.code===code}))return toast('Ce code de groupe existe déjà.');
    GROUPES.push({code:code,filiere:fil,annee:$('gan').value,eff:0,taux:0});GROUP_ST[code]=[];
    saveGroups();state.form=null;render();toast('Groupe '+code+' créé. Ajoute ses stagiaires depuis « Fiche stagiaire ».',4500);
  }else if(f.id==='fstu'){
    var nom=$('snom').value.trim().toUpperCase(),pre=$('spre').value.trim().toUpperCase(),mat=$('smat').value.trim();
    if(!nom||!pre)return;
    if(mat&&ST.some(function(s){return s.mat===mat}))return toast('Ce matricule existe déjà dans le groupe.');
    if(!mat){var k=ST.length+1;do{mat='S'+('000'+k).slice(-3);k++}while(ST.some(function(s){return s.mat===mat}))}
    var id=ST.reduce(function(m,s){return Math.max(m,s.id)},-1)+1;
    ST.push({id:id,nom:nom,prenom:pre,mat:mat,abs:0,just:0,dn:$('sdn').value.trim(),lieu:$('slieu').value.trim(),cin:$('scin').value.trim()});
    var gm=curG();if(gm)gm.eff=ST.length;
    saveGroups();state.student=id;state.form=null;loadPres();render();toast(nom+' '+pre+' ajouté(e) au groupe '+state.group+'.');
  }else if(f.id==='fjus'){
    var s=cur(),from=$('jfrom').value,to=$('jto').value,type=$('jtype').value;
    if(!s||!from||!to)return;
    if(from>to){var x=from;from=to;to=x}
    var n=0;DB.rec.forEach(function(r){if(r.g===state.group&&r.k===s.mat&&r.t==='A'&&r.d>=from&&r.d<=to){r.j=type;delete r.jreq;delete r.jrej;n++}});
    if(!n)return toast('Aucune absence entre ces dates.');
    saveDB();state.form=null;render();toast(n+' absence(s) justifiée(s) : '+type+'.');
  }else if(f.id==='fset'){
    var mods=$('setmods').value.split('\n').map(function(x){return x.trim()}).filter(Boolean);
    DB.set.etab=$('setetab').value.trim();DB.set.annee=$('setannee').value.trim()||'2026/2027';
    var sv=parseFloat($('setseuil').value);DB.set.seuil=sv>0?sv:20;DB.set.mods=mods;
    DB.set.base=numPos('setbase',20,1);DB.set.hpp=numPos('sethpp',5,0.5);DB.set.rpp=Math.round(numPos('setrpp',4,1));DB.set.ret=numPos('setret',15,1);
    var cdv=parseFloat($('setcd').value);DB.set.cd=isNaN(cdv)||cdv<0?10:cdv;DB.set.dedj=$('setdedj').checked?1:0;
    applySet();saveDB();render();toast('Paramètres enregistrés.');
  }
});

/* ---------- 6. Thème clair / sombre et mot de passe ---------- */
/* Mode clair / sombre */
var root=document.documentElement;
function curTheme(){
  var t=root.getAttribute('data-theme');
  if(t==='dark'||t==='light')return t;
  return window.matchMedia&&window.matchMedia('(prefers-color-scheme: dark)').matches?'dark':'light';
}
function paintTheme(){
  var dark=curTheme()==='dark';
  document.querySelectorAll('.theme:not(#lock)').forEach(function(b){
  b.innerHTML=(dark
    ?'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true"><circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/></svg>Mode clair'
    :'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M21 12.8A9 9 0 1 1 11.2 3a7 7 0 0 0 9.8 9.8z"/></svg>Mode sombre');
  b.setAttribute('aria-label',dark?'Passer en mode clair':'Passer en mode sombre');
  });
}
try{var saved=localStorage.getItem('suivi-theme');if(saved==='dark'||saved==='light')root.setAttribute('data-theme',saved)}catch(err){}
document.addEventListener('click',function(e){
  var b=e.target.closest('.theme:not(#lock)');if(!b)return;
  var next=curTheme()==='dark'?'light':'dark';
  root.setAttribute('data-theme',next);
  try{localStorage.setItem('suivi-theme',next)}catch(err){}
  paintTheme();
});
/* Mot de passe : on ne stocke jamais le mot de passe, seulement son empreinte (SHA-256 + sel) */
var mem={};
function sget(k){try{var v=localStorage.getItem(k);if(v!==null)return v}catch(e){}return mem[k]||null}
function sset(k,v){mem[k]=v;try{localStorage.setItem(k,v)}catch(e){}}
function soft(t){var h=5381;for(var i=0;i<t.length;i++)h=((h<<5)+h+t.charCodeAt(i))|0;return 'x'+h}
function hashTxt(t){
  if(window.crypto&&crypto.subtle&&window.TextEncoder){
    return crypto.subtle.digest('SHA-256',new TextEncoder().encode(t)).then(function(b){
      return Array.from(new Uint8Array(b)).map(function(x){return ('0'+x.toString(16)).slice(-2)}).join('')
    }).catch(function(){return soft(t)});
  }
  return Promise.resolve(soft(t));
}
function newSalt(){return Math.random().toString(36).slice(2)+Date.now().toString(36)}
function genCode(){
  var A='ABCDEFGHJKLMNPQRSTUVWXYZ23456789',o='',r=new Uint8Array(8),i;
  if(window.crypto&&crypto.getRandomValues)crypto.getRandomValues(r);else for(i=0;i<8;i++)r[i]=Math.floor(Math.random()*256);
  for(i=0;i<8;i++)o+=A.charAt(r[i]%A.length);
  return o.slice(0,4)+'-'+o.slice(4);
}
function normCode(c){return c.replace(/[^A-Za-z0-9]/g,'').toUpperCase()}
function salt(){var s=sget('sf-salt');if(!s){s=newSalt();sset('sf-salt',s)}return s}
function setPwOnly(pw){return hashTxt(salt()+':pw:'+pw).then(function(h){sset('sf-pw',h)})}
function setCodeOnly(code){return hashTxt(salt()+':rc:'+normCode(code)).then(function(h){sset('sf-rc',h)})}
function savePw(pw,code){return Promise.all([setPwOnly(pw),setCodeOnly(code)])}
function checkPw(pw){return hashTxt(salt()+':pw:'+pw).then(function(h){return h===sget('sf-pw')})}
function checkCode(c){return hashTxt(salt()+':rc:'+normCode(c)).then(function(h){return h===sget('sf-rc')})}

/* Réinitialiser les anciens identifiants une seule fois après cette mise à jour.
   Le nouveau mot de passe créé ensuite sera conservé normalement. */
var RESET_PW_MARK='sf-password-reset-v1';
try{
  if(localStorage.getItem(RESET_PW_MARK)!=='done'){
    localStorage.removeItem('sf-pw');
    localStorage.removeItem('sf-rc');
    localStorage.removeItem('sf-salt');
    localStorage.setItem(RESET_PW_MARK,'done');
  }
}catch(e){}

/* ---------- 7. Connexion ---------- */
/* Formateur : identifiant + mot de passe (empreinte SHA-256 salée, comme le mot de passe principal) */
function loginForm(lu,pw){
  var u=(DB.users||[]).filter(function(x){return x.login===lu.toLowerCase()})[0];
  if(!u)return Promise.resolve(null);
  return hashTxt(u.s+':fu:'+pw).then(function(h){return h===u.h?u:null});
}
/* Stagiaire : matricule (CEF) + CIN (ou date de naissance jjmmaaaa si le CIN manque). Un même stagiaire peut figurer dans plusieurs groupes. */
function normId(v){return String(v==null?'':v).replace(/[^A-Za-z0-9]/g,'').toUpperCase()}
function loginStu(mat,pw){
  var m=normId(mat),p=normId(pw),gs=[],real='';
  if(m&&p)GROUPES.forEach(function(g){(GROUP_ST[g.code]||[]).forEach(function(st){
    if(normId(st.mat)!==m)return;
    var secret=normId(st.cin)||normId(String(st.dn||'').replace(/\D/g,''));
    if(secret&&secret===p){gs.push(g.code);real=st.mat}
  })});
  return Promise.resolve(gs.length?{mat:real,gs:gs}:null);
}
function startSession(role,u){
  ROLE=role;ME=u;
  state.page=pagesFor()[0][0];state.form=null;state.dg='ALL';state.jrec=-1;
  var ok=myGroups();
  switchGroup(ok.length?ok[0].code:'');
  if(role==='stu'){var st=meStu();state.student=st?st.id:null}
  render();showApp(true);
}
var AUTH={mode:sget('sf-pw')?'login':'setup',code:'',role:'admin'};
function fld(id,label,ph,auto,eye){
  return '<label class="f" for="'+id+'">'+label+'</label><div class="pwrow"><input class="pwi" id="'+id+'" type="password" autocomplete="'+auto+'" placeholder="'+ph+'">'
    +(eye?'<button type="button" data-act="eye" aria-label="Afficher le mot de passe">Afficher</button>':'')+'</div>';
}
function lerr(){return '<p class="lerr" id="lerr" role="alert" hidden></p>'}
function renderLogin(focus){
  var m=AUTH.mode,h='';
  if(m==='login'){
    var R=AUTH.role,tabs='<div class="rtabs" role="tablist" aria-label="Type de compte">'+[['admin','Surveillant'],['form','Formateur'],['stu','Stagiaire']].map(function(x){return '<button type="button" role="tab" data-act="role" data-role="'+x[0]+'" aria-selected="'+(R===x[0])+'">'+x[1]+'</button>'}).join('')+'</div>';
    if(R==='admin')h=tabs+fld('pw','Mot de passe','Saisis ton mot de passe','current-password',1)+lerr()
     +'<button class="btn primary" type="submit">Se connecter</button><button class="linkb" type="button" data-act="forgot">Mot de passe oublié ?</button>';
    else h=tabs+'<label class="f" for="lu">'+(R==='form'?'Identifiant':'Matricule (CEF)')+'</label><div class="pwrow"><input id="lu" type="text" autocomplete="username" autocapitalize="off" spellcheck="false" placeholder="'+(R==='form'?'Ton identifiant':'Ex. 2004032600409')+'"></div>'
     +fld('pw',R==='stu'?'Mot de passe (ton CIN)':'Mot de passe','','current-password',1)+lerr()
     +'<button class="btn primary" type="submit">Se connecter</button>';
  }else if(m==='setup'||m==='reset'){
    h='<h2 class="ltitle">'+(m==='setup'?'Crée ton mot de passe':'Nouveau mot de passe')+'</h2><p class="note" style="text-align:center">6 caractères minimum. Il protège l’accès à StagiFlow.</p>'
     +fld('pw','Mot de passe','Choisis un mot de passe','new-password',1)+fld('pw2','Confirmer','Répète le mot de passe','new-password',0)+lerr()
     +'<button class="btn primary" type="submit">'+(m==='setup'?'Créer et continuer':'Enregistrer')+'</button>'
     +(m==='reset'?'<button class="linkb" type="button" data-act="back">Annuler</button>':'');
  }else if(m==='code'){
    h='<h2 class="ltitle">Ton code de récupération</h2><p class="note" style="text-align:center">Note-le dans un endroit sûr. Il te permet de choisir un nouveau mot de passe si tu l’oublies. Il ne s’affichera plus.</p>'
     +'<div class="rcode mono" id="rcode">'+AUTH.code+'</div>'
     +'<button class="btn" type="button" data-act="copy">Copier le code</button>'
     +'<button class="btn primary" type="button" data-act="enter">J’ai noté le code, entrer</button>';
  }else if(m==='forgot'){
    h='<h2 class="ltitle">Mot de passe oublié</h2><p class="note" style="text-align:center">Saisis le code de récupération reçu à la création du mot de passe.</p>'
     +'<label class="f" for="rc">Code de récupération</label><div class="pwrow"><input id="rc" type="text" autocomplete="off" autocapitalize="characters" placeholder="XXXX-XXXX"></div>'+lerr()
     +'<button class="btn primary" type="submit">Continuer</button><button class="linkb" type="button" data-act="back">Retour</button>';
  }
  $('lf').innerHTML=h;
  var f=$('lf').querySelector('input');
  if(focus&&f){try{f.focus()}catch(e){}}
}
function showApp(on){
  $('app').hidden=!on; $('login').hidden=on;
  if(on){AUTH.code='';window.scrollTo(0,0)}
  else{AUTH.mode=sget('sf-pw')?'login':'setup';AUTH.role='admin';renderLogin(true)}
}
$('lf').addEventListener('submit',function(e){
  e.preventDefault();
  var m=AUTH.mode;
  function bad(t){var p=$('lerr');p.textContent=t;p.hidden=false}
  if(m==='login'){
    var pw=$('pw').value,R=AUTH.role;
    if(R!=='admin'){
      var lu=$('lu').value.trim();
      if(!lu||!pw)return bad('Saisis ton identifiant et ton mot de passe.');
      (R==='form'?loginForm(lu,pw):loginStu(lu,pw)).then(function(u){if(u)startSession(R,u);else bad(R==='form'?'Identifiant ou mot de passe incorrect.':'Matricule ou mot de passe incorrect. Le mot de passe est ton CIN.')});
      return;
    }
    if(!pw)return bad('Saisis ton mot de passe pour continuer.');
    checkPw(pw).then(function(ok){if(ok)startSession('admin',null);else bad('Mot de passe incorrect. Réessaie ou utilise « Mot de passe oublié ».')});
  }else if(m==='setup'||m==='reset'){
    var a=$('pw').value,b=$('pw2').value;
    if(a.length<6)return bad('Le mot de passe doit contenir au moins 6 caractères.');
    if(a!==b)return bad('Les deux mots de passe sont différents.');
    var code=genCode();
    savePw(a,code).then(function(){AUTH.code=code;AUTH.mode='code';renderLogin(false)});
  }else if(m==='forgot'){
    var c=normCode($('rc').value);
    if(c.length<8)return bad('Le code contient 8 caractères, par exemple K7MQ-4X2P.');
    checkCode(c).then(function(ok){if(ok){AUTH.mode='reset';renderLogin(true)}else bad('Code incorrect. Vérifie-le et réessaie.')});
  }
});
$('lf').addEventListener('click',function(e){
  var b=e.target.closest('[data-act]');if(!b)return;
  var act=b.dataset.act;
  if(act==='eye'){
    var show=$('lf').querySelector('.pwi').type==='password';
    $('lf').querySelectorAll('.pwi').forEach(function(i){i.type=show?'text':'password'});
    b.textContent=show?'Masquer':'Afficher';
    b.setAttribute('aria-label',show?'Masquer le mot de passe':'Afficher le mot de passe');
  }else if(act==='forgot'){AUTH.mode='forgot';renderLogin(true)}
  else if(act==='back'){AUTH.mode='login';renderLogin(true)}
  else if(act==='enter'){startSession('admin',null)}
  else if(act==='role'){AUTH.role=b.dataset.role;renderLogin(true)}
  else if(act==='copy'){
    var done=function(){toast('Code copié.')},fail=function(){toast('Copie impossible. Note le code à la main.')};
    try{navigator.clipboard.writeText(AUTH.code).then(done,fail)}catch(err){fail()}
  }
});
$('lock').addEventListener('click',function(){ROLE='admin';ME=null;state.page='dash';state.form=null;$('main').innerHTML='';$('nav').innerHTML='';showApp(false)});
document.addEventListener('click',function(e){
  var b=e.target.closest('#csave,#ncode');if(!b)return;
  var msg=$('smsg');msg.hidden=true;
  function bad(t){msg.textContent=t;msg.hidden=false}
  var cur=$('cpw').value;
  if(!cur)return bad('Saisis ton mot de passe actuel.');
  checkPw(cur).then(function(ok){
    if(!ok)return bad('Mot de passe actuel incorrect.');
    if(b.id==='csave'){
      var a=$('npw').value,c=$('npw2').value;
      if(a.length<6)return bad('Le nouveau mot de passe doit contenir au moins 6 caractères.');
      if(a!==c)return bad('Les deux mots de passe sont différents.');
      setPwOnly(a).then(function(){['cpw','npw','npw2'].forEach(function(i){$(i).value=''});toast('Mot de passe modifié.')});
    }else{
      var code=genCode();
      setCodeOnly(code).then(function(){$('scode').innerHTML='<div class="rcode mono">'+code+'</div><p class="note">Nouveau code enregistré. L’ancien ne fonctionne plus. Note celui-ci maintenant.</p>'});
    }
  });
});
if(window.matchMedia){var mq=window.matchMedia('(prefers-color-scheme: dark)');var onMq=function(){paintTheme()};if(mq.addEventListener)mq.addEventListener('change',onMq)}

/* ---------- 8. Démarrage ---------- */
/* Nettoyer les anciennes clés de données créées par les versions précédentes.
   Le thème (suivi-theme) est conservé. */
try{localStorage.removeItem('sf-import2');localStorage.removeItem('sf-db')}catch(e){}
loadDB();
switchGroup(GROUPES.length?GROUPES[0].code:'');
paintTheme();
render();
renderLogin(false);
