// Le cours charge les données une fois. Chaque atelier possède son propre document et son propre moteur.
const base='https://chaoli22000bzh.github.io/R2D3/distribution/portails/30.2.0/';
const script=import.meta.url;
function failure(el,error){
  console.error(error);
  el.textContent='Chargement impossible. Contrôle la connexion puis recommence l’exercice.';
}
// La boîte de réception sert à consulter le signalement. Les réponses se font dans le ticket.
function inbox(mail){
  const host=document.querySelector('#courrier-accueil'), chapter=host.closest('details');
  async function open(){
    if(!chapter.open)return;
    chapter.removeEventListener('toggle',open);
    try{
      const [{mountOutlook}]=await Promise.all([import(base+'src/outlook.js'),resource('src/outlook.css')]);
      mountOutlook(host,{
        account:{email:mail.to,username:mail.to},
        avatar:{initials:'AR',fallbackUrl:'',alt:'Alex Riedones'},
        messages:[mail],messageStore:'external'
      });
      host.querySelector('[data-message]').click();
    }catch(error){
      console.error(error);
      host.style.whiteSpace='pre-line';
      host.textContent=[mail.from,mail.date,mail.subject,'',mail.body].join('\\n');
    }
  }
  chapter.addEventListener('toggle',open);
  open();
}
async function course(){
  const data=await QCMCore.load('qcm.json?v=201');
  inbox(data.assistance.mail);
  for(const host of document.querySelectorAll('.qcmcore-host')){
    QCMCore.bindDetails(host.closest('details.nested'),host,data,host.dataset.quizId);
  }
  for(const lab of document.querySelectorAll('[data-lab]')){
    const fold=lab.closest('details'), guide=lab.querySelector('.guide'), box=lab.querySelector('.outil');
    function start(){
      guide.classList.remove('ok');
      guide.textContent='Chargement du gestionnaire…';
      const frame=document.createElement('iframe');
      frame.title='Gestionnaire de tickets du chapitre '+lab.dataset.lab;
      frame.exercise=structuredClone(data.assistance);
      frame.srcdoc='<!doctype html><html lang="fr"><head><meta charset="utf-8"><meta name="color-scheme" content="light dark"><script type="module" src="'+script+'"></script></head><body><main><div id="staff"></div><div id="tickets"></div></main></body></html>';
      box.replaceChildren(frame);
    }
    lab.querySelector('.reset').onclick=()=>{start();guide.scrollIntoView()};
    function open(){if(fold.open&&!box.firstChild)start()}
    fold.addEventListener('toggle',open);
    open();
  }
}
function resource(path){
  return new Promise((ok,fail)=>{
    const js=path.endsWith('.js'), el=document.createElement(js?'script':'link');
    if(js)el.src=base+path;
    else {el.rel='stylesheet';el.href=base+path}
    el.onload=ok;el.onerror=()=>fail(Error(path));document.head.append(el);
  });
}
function provider(rows){
  const fold=s=>s.normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().trim();
  return {get:id=>rows.find(x=>x.id===id), search:q=>rows.filter(x=>fold(x.label).includes(fold(q)))};
}
async function exercise(frame,lab,guide){
  const n=Number(lab.dataset.lab), data=frame.exercise;
  const theme=matchMedia('(prefers-color-scheme: dark)');
  const apply=()=>document.documentElement.dataset.ctpTheme=theme.matches?'dark':'pure';
  apply();theme.addEventListener('change',apply);
  const [engine,ui,refs,editor]=await Promise.all([
    ...['d3-core-v1','d3-ui-v1','d3-adapters-v1','c2-editor-v1'].map(x=>import(base+'src/'+x+'.js')),
    ...['vendor/quill/quill.js','vendor/quill/quill.snow.css','src/c2-editor-v1.css','src/c2-modal-v1.css','src/c2-parc-theme-v27.css','src/d3-ui-v1.css'].map(resource)
  ]);
  if(!frame.isConnected)return;
  const style=document.createElement('style');
  style.textContent='body{margin:0;font:16px/1.45 Arial,sans-serif}main{display:flow-root;overflow-wrap:anywhere}button,input,select{font:inherit;max-width:100%}button{cursor:pointer}.parc-scroll{overflow:auto}table{width:100%;border-collapse:collapse}.parc-scroll table{min-width:620px}th,td{padding:6px;border-bottom:1px solid #8794a4;text-align:left}.d3-technicians button,.d3-technicians input{padding:6px}.d3-technicians .d3-filter-bar{display:flex;flex-wrap:wrap;gap:6px}.d3 .d3-picker-popup{position:static;width:auto}.d3 *{min-width:0}.d3 .d3-table-wrap table{min-width:1060px}@media(max-width:600px){.d3{padding:3px}.d3 .d3-counters{grid-template-columns:repeat(2,minmax(0,1fr))}.d3 .d3-field-pair{grid-template-columns:1fr}.d3 .d3-toolbar,.d3 .d3-compose{flex-wrap:wrap}.d3 button{white-space:normal}}';
  document.head.append(style);
  new ResizeObserver(([entry])=>{
    if(entry.contentRect.height)frame.height=Math.ceil(entry.contentRect.height)+4;
  }).observe(document.querySelector('main'));
  const users=provider(data.users), assets=provider(data.assets);
  const adapters=refs.createD3Adapters({users,assets:{...assets,searchByUser:(id,q)=>assets.search(q).filter(x=>x.user===id)}});
  const ctx={actorId:'user-1',provenance:'student'};
  let selected='',diagnosed=false,found=false,filtered=false,sorted=false,chosen=false;
  let time=Date.parse(data.date)-data.exercises[n].length*60000;
  const today=Date.parse(data.date);
  const plain=v=>typeof v==='string'?v:(v?.ops||[]).map(x=>typeof x.insert==='string'?x.insert:'').join('').trim();
  function guard(action,p,actor,state){
    if(actor.provenance!=='student')return true;
    const require=(ok,why)=>{if(!ok)throw Error(why)};
    if(action==='create'){
      require(plain(p.description).trim(),'Décris le symptôme, le moment et les personnes concernées.');
      require(p.source===(n===2?'s1':'s2'),n===2?'Sam appelle. Choisis Téléphone.':'Pour un email, choisis Courriel.');
      require(!p.assignee||p.assignee===ctx.actorId,'Laisse ce ticket libre ou choisis Alex.');
    }
    if(n===8&&action==='start'){
      const t=state.tickets[0];
      require(t.requester==='user-4'&&t.asset==='asset-3'&&t.type==='Incident'&&t.category==='acces'&&t.source==='s2'&&t.urgency===3&&t.impact===2,'Termine la qualification avant de prendre en charge le ticket.');
    }
    if(n===8&&action==='resolve')require(state.tickets[0].escalations.length,'Le N2 doit intervenir sur les droits avant la résolution.');
    if(action==='assign')require(p.assignee===ctx.actorId,'Dans cet exercice, attribue le ticket à Alex.');
    if(action==='wait'&&n===5)require(/14\s*[:h]/i.test(p.reason)&&/salle|accès|occup|B12/i.test(p.reason),'Indique le blocage et le rendez-vous à 14:00.');
    if(n===8&&action==='note.add')require(diagnosed,'Termine le diagnostic avant de rédiger la note.');
    if(action==='note.add'&&p.sendToRequester)require(state.tickets[0].notes.length,'Conserve d’abord une note interne pour tes collègues.');
    if(n===8&&p.sendToRequester)require(state.tickets[0].escalations.length,'Attends le retour du spécialiste avant de demander un test.');
    if(action==='escalate')require(state.tickets[0].notes.length,'Ajoute une note technique pour expliquer tes tests au spécialiste.');
    if(n===5&&action==='resolve')require(state.events.some(x=>x.action==='resume')&&state.tickets[0].notes.length,'Reprends le ticket et ajoute le résultat de ton test dans une note technique.');
    if(n===5){
      const minutes={start:5,wait:10,'note.add':310,resolve:310};
      if(action in minutes)time=today+minutes[action]*60000;
    }
    if(action==='dialogue.advance')time+=86400000;
    if(n===5&&action==='resume')time=today+5*3600000;
    if(n===5&&action==='close')time=today+315*60000;
    return true;
  }
  const core=engine.createD3({actorSource:{...users,listTechnicians:()=>data.users.filter(x=>x.supportLevel)},
    authorize:()=>true,guard,prioritySort:true,clock:()=>new Date(time).toISOString()});
  core.restore({...core.export(),catalogs:{...core.export().catalogs,category:data.categories}});
  const seed={...ctx,provenance:'simulated'};
  for(const key of data.exercises[n]){
    core.command('create',data.tickets[key],seed);
    time+=60000;
  }
  const first=core.observe().tickets[0];
  if(n===6){
    const other=core.observe().tickets[1];
    core.command('start',{ticketId:other.id},{actorId:other.assignee,provenance:'simulated'});
    core.command('escalate',{ticketId:other.id,n2:'user-7'},{actorId:other.assignee,provenance:'simulated'});
  }
  if(data.dialogues[n]){
    const dialogue=data.dialogues[n];
    if(first)dialogue.ticketId=first.id;
    core.restore({...core.export(),dialogues:[dialogue]});
  }
  const root=document.querySelector('#tickets');
  if([5,6,8].includes(n))ui.mountD3Technicians(document.querySelector('#staff'),{core});
  const doc=lab.ownerDocument, zone=doc.createElement('div'), back=doc.createElement('button');
  zone.className='diag-zone';zone.hidden=true;back.hidden=true;back.className='restart';
  back.textContent='Consulter le retour du N2';
  frame.before(zone,back);
  back.onclick=()=>{
    const t=core.observe().tickets[0], actor={actorId:t.escalation.n2,provenance:'simulated'};
    core.command('note.add',{ticketId:t.id,text:data.retour},actor);
    core.command('return',{ticketId:t.id},actor);
    guide.scrollIntoView();
  };
  function diagnostic(){
    if(!zone.firstChild){
      zone.addEventListener('diagcore:complete',()=>{diagnosed=true;update();guide.scrollIntoView()});
      parent.DiagCore.mount(zone,parent.INCIDENTS_SCENARIOS.final,{mode:'vertical'});
    }
    zone.hidden=false;zone.scrollIntoView();
  }
  function say(message,ok=false){
    if(guide.textContent!==message)guide.textContent=message;
    guide.classList.toggle('ok',ok);
  }
  const done=message=>say('Étape réussie. '+message,true);
  function update(){
    const state=core.observe(), t=state.tickets[0], active=selected.startsWith('#1 ');
    if(n===1)return active?done('Lina David est titulaire. Le lecteur PDF se ferme sur PC12. Le ticket est encore Nouveau.'):say(selected?'Sam signale un bourrage. Sélectionne Retour aux tickets puis ouvre le PDF.':'Sélectionne le titre du ticket d’Inès.');
    if(n===2){
      if(state.tickets.length>4)return done('Signalement créé. Compare ton texte avec cet exemple « Clavier de PC18 sans réponse depuis 08:55. Sam ne peut plus saisir de texte. »');
      if(!found)return say(selected?'Sélectionne Retour aux tickets puis recherche Inès.':'Saisis Inès dans Rechercher un ticket. Ouvre son ticket pour éviter un doublon.');
      if(chosen)return say(selected?'Sélectionne Retour aux tickets.':'Efface les filtres. Sélectionne ＋ Nouveau ticket. Renseigne Titre, Description et Source pour l’appel de Sam puis sélectionne Créer.');
      if(selected)return say(active?'Le PDF est déjà signalé. Sélectionne Retour aux tickets.':'Compare les dates d’ouverture des tickets de priorité Élevée. Retourne à la liste et ouvre le plus ancien.');
      if(!filtered)return say('Efface les filtres. Active Filtres par colonne. Saisis Non attribué dans Technicien.');
      if(!sorted)return say('Trie la colonne Priorité pour afficher la priorité Élevée en premier.');
      return say('Ouvre le plus ancien des deux tickets de priorité Élevée sans technicien.');
    }
    if(!t)return say('Sélectionne ＋ Nouveau ticket. Renseigne le titre, la description et la source puis sélectionne Créer.');
    if(!active)return say('Ouvre le ticket n° 1 pour poursuivre.');
    if(n===3||n===8){
      if(t.requester!==(n===3?'user-5':'user-4'))return say('Dans Demandeur, sélectionne la personne qui a signalé l’incident.');
      if(t.asset!==(n===3?'asset-4':'asset-3'))return say(n===3?'Choisis Éléments du demandeur puis le poste cité dans le signalement.':'Le serveur est partagé. Choisis Tous les éléments puis SRV01.');
      if(t.source!==(n===3?'s1':'s2')||t.type!=='Incident'||t.category!==(n===3?'logiciel':'acces'))return say('Renseigne Source, Type, Catégorie, Urgence et Impact puis sélectionne Enregistrer. '+(n===3?'Sam appelle pour une panne du logiciel.':'L’email signale un refus d’accès.'));
      if(t.urgency!==3||t.impact!==(n===3?1:2))return say('L’échéance est immédiate. '+(n===3?'Un seul poste est touché.':'Un service est bloqué, les autres travaillent.')+' Corrige Urgence et Impact puis enregistre.');
      if(n===3)return done('Urgence Élevée et impact Limité donnent une priorité Moyenne. Une échéance proche ne bloque pas toute l’entreprise.');
    }
    if(!t.assignee)return say('Sélectionne M’attribuer le ticket. Tu es Alex.');
    if(t.status==='Nouveau')return say('Alex est titulaire. Le ticket reste Nouveau. Sélectionne Prendre en charge pour démarrer.');
    if(t.status==='Clôturé')return done('Ticket clôturé. Le contrôle porte sur les actions. Compare ton texte avec cet exemple. '+({
      5:'« Papier retiré sur IMP01. Page de test imprimée sans défaut. »',
      7:'« Bonjour Inès, pouvez-vous redémarrer votre poste et me confirmer que l’image reste stable ? Merci, Alex. »',
      8:'« Bonjour Léa, les accès sont rétablis. Pouvez-vous ouvrir le dossier Accueil et enregistrer un document avec vos collègues ? Merci, Alex. »'
    })[n]);
    if(t.escalation){
      if(n===6)return done('Le N2 mène l’intervention. Alex reste titulaire et redevient disponible. Compare ta note avec « Planning refusé sur PC18. Autres dossiers accessibles. Contrôler les droits de Sam. »');
      back.hidden=false;zone.hidden=true;
      return say('Le spécialiste intervient. Sélectionne Consulter le retour du N2 pour simuler sa restitution.');
    }
    back.hidden=true;
    if(n===5){
      if(t.status==='Résolu')return say('Le 24/12/2026 à 14:15, Sam confirme que son document s’imprime. Sélectionne Clôturer.');
      if(t.status==='En attente')return say('Alex est disponible. Le 24/12/2026 à 14:00, Sam ouvre la salle. Sélectionne Reprendre.');
      if(!state.events.some(e=>e.action==='resume'))return say('Salle B12 occupée jusqu’à 14:00. Sélectionne Mettre en attente. Saisis le Motif et confirme.');
      return say(t.notes.length?'La page de test est correcte. Sélectionne Le problème est réglé.':'Tu as retiré le papier coincé. La page de test est correcte. Dans Message, décris l’action et le résultat puis sélectionne Ajouter une note technique.');
    }
    if(n===8&&!diagnosed)return say('Sélectionne Diagnostic. Retrouve le signalement, teste un autre partage et consulte les autorisations. Termine le diagnostic.');
    if(!t.notes.length)return say('Dans Message, indique '+(n===7?'le câble rebranché et le résultat du test':'les symptômes, les tests et leurs résultats')+'. Sélectionne Ajouter une note technique.');
    if((n===6||n===8)&&!t.escalations.length){
      zone.hidden=true;
      return say('Dans Techniciens, repère un spécialiste disponible de niveau 2. Sélectionne son nom dans Technicien attribué puis Escalader.');
    }
    const flow=engine.ticketDialogue(state,t);
    if(flow.confirmed)return say('Le demandeur confirme que tout fonctionne. Sélectionne Clôturer.');
    if(flow.ready)return say('Sélectionne Avancer à J+'+flow.due+' et consulter la réponse.');
    if(t.status==='En attente')return say(flow.index?'Inès a posé une question. Sélectionne Reprendre pour lui répondre.':'Tu n’as pas encore envoyé le message. Sélectionne Reprendre pour écrire à Inès.');
    if(flow.sent)return say(flow.requiresResolution?'Le test technique a réussi. Sélectionne Marquer comme résolu.':'Sélectionne Mettre en attente. Indique que tu attends le retour d’Inès le 25/12/2026 à 09:00 puis confirme.');
    return say((n===8?'Le N2 a rétabli les droits. Demande à Léa de tester l’ouverture et l’enregistrement.':flow.index?'Demande à Inès de redémarrer le poste et de confirmer que l’image reste stable.':'Informe Inès de la réparation et demande-lui de te contacter à son retour.')+' Dans Message, rédige une phrase simple puis sélectionne Répondre au demandeur.');
  }
  function canAct(action,p){
    if(n===1||action.startsWith('catalog.'))return false;
    if(action==='create')return n===2?chosen&&core.observe().tickets.length===4:n===8&&!core.observe().tickets.length;
    if(n===2||p.ticketId&&first&&p.ticketId!==first.id)return false;
    if(n===3)return action==='qualify';
    if(action==='qualify')return n===8&&core.observe().tickets[0]?.status==='Nouveau';
    if(action==='assign')return p.assignee===ctx.actorId;
    if(action==='escalate')return n===6||n===8;
    if(action==='wait')return n===5&&!core.observe().events.some(e=>e.action==='resume')||n===7;
    if(action==='resolve'||action==='close')return n!==6;
    return true;
  }
  let searched=false;
  // Les filtres natifs agissent dès la saisie. Mettre la consigne à jour avant la perte de focus.
  if(n===2)root.addEventListener('input',event=>{
    const input=event.target;
    if(input.type!=='search'&&!input.matches('[aria-label="Filtrer Technicien"]'))return;
    const rows=[...root.querySelectorAll('tbody tr')].map(tr=>Number(tr.cells[0].textContent));
    if(input.type==='search'&&input.value&&rows.length===1&&rows[0]===1)searched=true;
    if(found&&input.matches('[aria-label="Filtrer Technicien"]')&&input.value&&rows.length===3&&!rows.includes(1))filtered=true;
    update();
  });
  ui.mountD3(root,{core,adapters,getContext:()=>ctx,prioritySort:true,mountEditor:editor.mountC2Editor,
    initialTicketId:[3,5,6,7].includes(n)?first.id:null,canAct,
    observe:(event,p)=>{
      if(n!==2||event!=='ui.ticket.list')return;
      if(p.members.includes('search')&&p.count===1&&p.rows[0]===1)searched=true;
      if(found&&p.members.includes('assignee')&&p.count===3&&!p.rows.includes(1))filtered=true;
      if(filtered&&p.field==='priority'&&p.direction===-1)sorted=true;
      update();
    },
    onNavigate:title=>{
      selected=title||'';
      if(n===2&&searched&&selected.startsWith('#1 '))found=true;
      if(n===2&&sorted&&selected.startsWith('#2 '))chosen=true;
      update();
    },
    canOpenDiagnostic:()=>n===8&&core.observe().tickets[0]?.status==='En cours'&&!diagnosed,
    onOpenDiagnostic:diagnostic
  });
  core.subscribe(()=>queueMicrotask(update));
  update();
}
if(window.frameElement?.exercise){
  const lab=frameElement.closest('[data-lab]'), guide=lab.querySelector('.guide');
  exercise(frameElement,lab,guide).catch(error=>failure(guide,error));
}else course().catch(error=>document.querySelectorAll('.guide,.qcmcore-host').forEach(el=>failure(el,error)));
