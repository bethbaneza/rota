/* Banheza Rota — telas internas. Este arquivo só é carregado depois do login (veja carregaApp em index.html).
   Usa o que já existe em index.html: $, sleep, supa, show. A proteção dos dados está nas regras do banco. */
"use strict";

$("#v-app").innerHTML=`
  <aside class="side" id="side">
    <div class="lockup"><img class="mk" src="assets/mark-green.png" alt=""><div class="wm"><img src="assets/wordmark-white.png" alt="Banheza"><span>ROTA</span></div></div>
    <nav class="sidenav" id="sidenav"></nav>
    <div class="who"><span id="who-nome"></span><button class="btn ghostw sm" id="b-sair" type="button">Sair</button></div>
  </aside>
  <div class="main">
    <header class="top"><div class="lockup sm"><img class="mk" src="assets/mark-green.png" alt=""><div class="wm"><img src="assets/wordmark-white.png" alt="Banheza"><span>ROTA</span></div></div></header>
    <div class="wrap" id="view"></div>
  </div>
  <nav class="nav" id="nav"></nav>
`;

/* ===================== utilitários ===================== */
const esc=s=>String(s==null?"":s).replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const RE_ACENTOS=new RegExp("["+String.fromCharCode(768)+"-"+String.fromCharCode(879)+"]","g");
const semAcento=s=>String(s==null?"":s).normalize("NFD").replace(RE_ACENTOS,"").toLowerCase();
const chave=s=>semAcento(s).replace(/[^a-z0-9]/g,"");
const dig=s=>String(s==null?"":s).replace(/\D/g,"");
const fmtData=d=>{try{return new Date(d).toLocaleDateString("pt-BR");}catch(e){return "";}};
const IC=(n,c)=>`<span class="ic ${c||""}" style="--i:url(https://unpkg.com/lucide-static@0.454.0/icons/${n}.svg)"></span>`;
function fmtDoc(s){const d=dig(s);if(d.length===14)return d.replace(/^(\d{2})(\d{3})(\d{3})(\d{4})(\d{2})$/,"$1.$2.$3/$4-$5");if(d.length===11)return d.replace(/^(\d{3})(\d{3})(\d{3})(\d{2})$/,"$1.$2.$3-$4");return String(s||"").trim();}
function fmtCep(s){const d=dig(s);return d.length===8?d.slice(0,5)+"-"+d.slice(5):String(s||"").trim();}
function fmtTel(s){let d=dig(s);if(d.length>=12&&d.startsWith("55"))d=d.slice(2);if(d.length===11)return `(${d.slice(0,2)}) ${d.slice(2,7)}-${d.slice(7)}`;if(d.length===10)return `(${d.slice(0,2)}) ${d.slice(2,6)}-${d.slice(6)}`;return String(s||"").trim();}
const hrefTel=s=>{const d=dig(s);return d?"tel:+55"+(d.startsWith("55")&&d.length>11?d.slice(2):d):"";};
const hrefWpp=s=>{let d=dig(s);if(d.length>=12&&d.startsWith("55"))d=d.slice(2);return d.length>=10?"https://wa.me/55"+d:"";};
const ehCelular=s=>{let d=dig(s);if(d.length>=12&&d.startsWith("55"))d=d.slice(2);return d.length===11&&d[2]==="9";};
const nomeCli=c=>(c.fantasia||c.razao||"").trim();
const iniciais=c=>(nomeCli(c).replace(/[^A-Za-zÀ-ÿ0-9]/g," ").trim()[0]||"?").toUpperCase();

function toast(t){const e=document.createElement("div");e.className="toast";e.textContent=t;e.setAttribute("role","status");document.body.appendChild(e);setTimeout(()=>e.remove(),3200);}
function sheet(html,onReady){
  closeSheet();
  const d=document.createElement("div");d.className="scrim";d.id="scrim";d.innerHTML=`<div class="sheet" role="dialog" aria-modal="true">${html}</div>`;
  d.addEventListener("click",e=>{if(e.target===d)closeSheet();});document.body.appendChild(d);
  onReady&&onReady(d);return d;
}
function closeSheet(){const d=$("#scrim");if(d)d.remove();}
function confirma(titulo,texto,rotulo,fn){
  sheet(`<h2>${esc(titulo)}</h2><p>${esc(texto)}</p><div class="actbar"><button class="btn sec" id="cn">Cancelar</button><button class="btn danger" id="cs">${esc(rotulo)}</button></div>`,d=>{
    d.querySelector("#cn").onclick=closeSheet;d.querySelector("#cs").onclick=()=>{closeSheet();fn();};
  });
}

/* ===================== CSV / planilha ===================== */
function lerCSV(texto){
  texto=String(texto||"");if(texto.charCodeAt(0)===65279)texto=texto.slice(1);
  const prim=texto.split(/\r?\n/)[0]||"";
  const sep=[";","\t",","].map(s=>[s,prim.split(s).length]).sort((a,b)=>b[1]-a[1])[0][0];
  const linhas=[];let cel="",lin=[],asp=false;
  const fim=()=>{lin.push(cel);cel="";if(lin.some(x=>x.trim()!==""))linhas.push(lin);lin=[];};
  for(let i=0;i<texto.length;i++){
    const c=texto[i];
    if(asp){if(c==='"'){if(texto[i+1]==='"'){cel+='"';i++;}else asp=false;}else cel+=c;}
    else if(c==='"')asp=true;
    else if(c===sep){lin.push(cel);cel="";}
    else if(c==="\n"||c==="\r"){if(c==="\r"&&texto[i+1]==="\n")i++;fim();}
    else cel+=c;
  }
  if(cel!==""||lin.length)fim();
  return linhas;
}
function decodifica(buf){
  try{return new TextDecoder("utf-8",{fatal:true}).decode(buf);}
  catch(e){return new TextDecoder("windows-1252").decode(buf);}   // planilhas antigas (Excel em português)
}
let xlsxP=null;
function carregaXLSX(){
  if(window.XLSX)return Promise.resolve(window.XLSX);
  if(xlsxP)return xlsxP;
  xlsxP=new Promise((res,rej)=>{const s=document.createElement("script");s.src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js";s.onload=()=>res(window.XLSX);s.onerror=()=>rej(new Error("Não foi possível carregar o leitor de Excel."));document.head.appendChild(s);});
  return xlsxP;
}
async function lerArquivo(file){
  const buf=await file.arrayBuffer();
  if(/\.(xlsx|xls)$/i.test(file.name)){
    const X=await carregaXLSX();const wb=X.read(buf,{type:"array"});
    const ws=wb.Sheets[wb.SheetNames[0]];
    return X.utils.sheet_to_json(ws,{header:1,raw:false,defval:""}).map(l=>l.map(c=>String(c==null?"":c))).filter(l=>l.some(c=>c.trim()!==""));
  }
  return lerCSV(decodifica(buf));
}

/* ===================== estado e dados ===================== */
const S={perfil:null,uid:null,reps:[],clientes:[],contatos:[],visitas:[],semVisitas:false};
async function pagina(tabela){
  const out=[];
  for(let de=0;;de+=1000){
    const{data,error}=await supa.from(tabela).select("*").order("id").range(de,de+999);
    if(error)throw error;out.push(...(data||[]));if(!data||data.length<1000)break;
  }
  return out;
}
async function carregar(){
  const[r,c,t]=await Promise.all([pagina("rota_representadas"),pagina("rota_clientes"),pagina("rota_contatos")]);
  S.reps=r;S.clientes=c;S.contatos=t;
  try{S.visitas=await pagina("rota_visitas");S.semVisitas=false;}
  catch(e){S.visitas=[];S.semVisitas=true;}   // a agenda (Etapa 3) pode ainda não existir: o resto do app segue funcionando
}
const cliPorId=id=>S.clientes.find(c=>c.id===id);
const contatosDe=id=>S.contatos.filter(t=>t.cliente_id===id);
const repNome=id=>(S.reps.find(r=>r.id===id)||{}).nome||"";
function erroBanco(e){
  const m=String((e&&e.message)||e||"");
  if(/rota_clientes_doc_uk|duplicate key/i.test(m))return "Já existe um cliente com este CNPJ/CPF.";
  if(/vendas/i.test(m)&&/column|schema cache/i.test(m))return "O banco ainda não tem o campo de vendas. Rode o arquivo supabase-rota-etapa4.sql no SQL Editor do Supabase.";
  if(/rota_visitas|checkin_(lat|lng)/i.test(m))return "A agenda ainda não foi ativada no banco. Rode o arquivo supabase-rota-etapa3.sql no SQL Editor do Supabase.";
  // campos e tabela da Etapa 2 (mapa e rota) ainda não criados
  if(/geo_status|casa_(lat|lng|cep|endereco|numero|bairro|cidade|uf)|visita_padrao_min|rota_rotas/i.test(m))return "O banco ainda não tem os campos do mapa e da rota. Rode o arquivo supabase-rota-etapa2.sql no SQL Editor do Supabase.";
  if(/relation .* does not exist|could not find the table|schema cache/i.test(m))return "As tabelas do Rota ainda não foram criadas no banco. Rode o arquivo supabase-rota-clientes.sql.";
  if(/JWT|not authenticated|permission denied|row-level security/i.test(m))return "Sua sessão expirou. Entre de novo.";
  if(/network|failed to fetch/i.test(m))return "Sem conexão com a internet. Tente de novo.";
  return "Não foi possível salvar. Tente de novo.";
}

/* ===================== entrada e saída ===================== */
async function iniciaApp(user,perfil){
  S.uid=user.id;S.perfil=perfil;
  try{await carregar();}catch(e){S.carregouErro=erroBanco(e);}
  $("#b-sair").onclick=sair;
  show("v-app");
  if(!location.hash||location.hash==="#")location.hash="#/inicio";
  rota();
}
// recarrega a página para não deixar telas nem dados na memória do navegador
async function sair(){
  try{const{error}=await supa.auth.signOut();if(error)throw error;}
  catch(e){try{await supa.auth.signOut({scope:"local"});}catch(e2){}}
  location.reload();
}

/* ===================== roteador ===================== */
// menu principal (celular: barra de baixo; computador: menu lateral)
const NAV_MOB=[["inicio","house","Início"],["agenda","calendar-days","Agenda"],["clientes","users","Clientes"],["rota","route","Rota"],["mais","ellipsis","Mais"]];
const NAV_SIDE=[["inicio","house","Início"],["agenda","calendar-days","Agenda"],["clientes","users","Clientes"],["rota","route","Rota do dia"],["mapa","map-pin","Mapa"],["relatorios","chart-column","Relatórios"],["-"],["representadas","building-2","Representadas"],["importar","file-spreadsheet","Importar planilha"],["casa","settings","Minha casa"]];
function desenhaNav(atual){
  const grupoMob={inicio:"inicio",agenda:"agenda",clientes:"clientes",mapa:"clientes",rota:"rota",mais:"mais",representadas:"mais",importar:"mais",casa:"mais",relatorios:"mais"}[atual]||"inicio";
  $("#nav").innerHTML=NAV_MOB.map(([k,i,t])=>`<a href="#/${k}" class="${k===grupoMob?"on":""}">${IC(i)}<span>${t}</span></a>`).join("");
  $("#sidenav").innerHTML=NAV_SIDE.map(([k,i,t])=>k==="-"?'<div class="sep"></div>':`<a href="#/${k}" class="${k===atual?"on":""}">${IC(i)}<span>${t}</span></a>`).join("");
  $("#who-nome").textContent=S.perfil?(S.perfil.nome||""):"";
}
function rota(){
  if(!S.perfil)return;
  const [r,a]=(location.hash.replace(/^#\/?/,"")||"inicio").split("/");
  const v=$("#view");window.scrollTo(0,0);
  desenhaNav(r);
  const mapa={inicio:telaInicio,agenda:telaAgenda,clientes:()=>a?telaCliente(v,a):telaClientes(v),mapa:telaMapa,relatorios:telaRelatorios,rota:telaRota,casa:telaCasa,representadas:telaReps,importar:telaImportar,mais:telaMais};
  (mapa[r]||telaInicio)(v);
}
window.addEventListener("hashchange",rota);

/* ===================== painel inicial ===================== */
function telaInicio(v){
  const nome=(S.perfil.nome||"").split(" ")[0];
  const trial=S.perfil.plano==="trial"&&S.perfil.trial_ate?"Seu teste grátis vai até "+fmtData(S.perfil.trial_ate)+".":"";
  const hoje=hojeISO(),fimSem=somaDias(hoje,6);
  const ativas=S.visitas.filter(x=>x.status==="agendada");
  const proximas=ativas.filter(x=>x.data>=hoje).sort((a,b)=>chaveVis(a).localeCompare(chaveVis(b)));
  const atrasadas=ativas.filter(x=>x.data<hoje);
  const ultimas=S.visitas.filter(x=>x.status==="realizada").sort((a,b)=>String(b.realizada_em||b.data).localeCompare(String(a.realizada_em||a.data))).slice(0,5);
  const nHoje=proximas.filter(x=>x.data===hoje).length,nSem=proximas.filter(x=>x.data<=fimSem).length;
  const semLoc=S.clientes.filter(c=>c.ativo&&c.lat==null&&(c.endereco||c.cep||c.cidade)&&c.geo_status!=="falhou").length;
  // clientes que passaram da frequência de visita combinada
  const venc=S.clientes.filter(c=>c.ativo&&c.freq_dias>0&&!proximaVisita(c.id)).map(c=>{
    const u=ultimaVisita(c.id);const dias=u?Math.floor((new Date(hoje+"T12:00:00")-new Date(u.data+"T12:00:00"))/86400000):null;
    return{c,dias,atraso:dias==null?9999:dias-c.freq_dias};
  }).filter(x=>x.atraso>0).sort((a,b)=>b.atraso-a.atraso).slice(0,6);
  v.innerHTML=`<div class="ph"><div><p class="eyebrow">Início</p><h1>Olá${nome?", "+esc(nome):""}.</h1><p class="lead" style="margin:4px 0 0">${esc(trial)}</p></div>
      <div class="actbar"><button class="btn primary" id="nv">${IC("plus","sm")} Nova visita</button><a class="btn sec" href="#/rota">${IC("route","sm")} Montar a rota de hoje</a></div></div>
    ${S.carregouErro?`<div class="msg err">${esc(S.carregouErro)}</div>`:""}
    ${S.semVisitas?`<div class="msg warn">A agenda ainda não foi ativada no banco. Rode o arquivo <b>supabase-rota-etapa3.sql</b> no SQL Editor do Supabase.</div>`:""}
    ${atrasadas.length?`<div class="msg warn row between"><span>${atrasadas.length} visita${atrasadas.length>1?"s":""} agendada${atrasadas.length>1?"s":""} com data passada. Conclua, reagende ou cancele.</span><a class="btn sec sm" href="#/agenda">Ver agenda</a></div>`:""}
    ${semLoc?`<div class="msg warn row between"><span>${semLoc} cliente${semLoc>1?"s":""} sem localização no mapa. Eles não entram na rota do dia.</span><a class="btn sec sm" href="#/clientes">Localizar</a></div>`:""}
    <div class="kpis4">
      <div class="kpi"><b>${nHoje}</b><span>Visitas hoje</span></div>
      <div class="kpi"><b>${nSem}</b><span>Próximos 7 dias</span></div>
      <div class="kpi"><b>${atrasadas.length}</b><span>Atrasadas</span></div>
      <div class="kpi"><b>${S.clientes.filter(c=>c.ativo).length}</b><span>Clientes · ${S.reps.length} representada${S.reps.length===1?"":"s"}</span></div>
    </div>
    <div class="dash">
      <section class="card"><div class="sec-h" style="margin-top:0"><h2 style="margin:0">Próximas visitas</h2><a href="#/agenda" class="btn sec sm">Ver agenda</a></div>
        ${proximas.length?`<div class="list" style="border:0;border-radius:0">${proximas.slice(0,5).map(x=>linhaVisita(x,{data:1})).join("")}</div>`:`<div class="empty" style="border:0"><p>Nenhuma visita agendada. Agende a primeira para ela aparecer aqui.</p><button class="btn primary" id="nv2">Agendar visita</button></div>`}
      </section>
      <section class="card"><div class="sec-h" style="margin-top:0"><h2 style="margin:0">Últimas 5 visitas</h2></div>
        ${ultimas.length?`<div class="list" style="border:0;border-radius:0">${ultimas.map(x=>linhaVisita(x,{data:1,resultado:1})).join("")}</div>`:`<div class="empty" style="border:0"><p>Ainda não há visitas concluídas. Quando você concluir uma visita na agenda, ela aparece aqui.</p></div>`}
      </section>
    </div>
    ${venc.length?`<section class="card" style="margin-top:16px"><h2>Clientes para visitar</h2><p>Passaram do intervalo de visita combinado e não têm nada agendado.</p>
      <div class="list" style="border:0;border-radius:0">${venc.map(x=>`<div class="item"><span class="avatar">${esc(iniciais(x.c))}</span><div class="grow"><div class="t"><a href="#/clientes/${esc(x.c.id)}" style="color:inherit;text-decoration:none">${esc(nomeCli(x.c))}</a></div><div class="d">${x.dias==null?"Nunca visitado":"Última visita há "+x.dias+" dias"} · combinado a cada ${x.c.freq_dias} dias</div></div><button class="btn sec sm" data-ag="${esc(x.c.id)}">Agendar</button></div>`).join("")}</div></section>`:""}
    ${S.clientes.length?"":`<div class="empty" style="margin-top:16px"><p>Você ainda não tem clientes. Cadastre o primeiro ou importe a sua carteira por planilha.</p><div class="actbar" style="justify-content:center"><a class="btn primary" href="#/clientes/novo">Novo cliente</a><a class="btn sec" href="#/importar">Importar planilha</a></div></div>`}`;
  const novo=()=>formVisita(null,null);
  v.querySelector("#nv").onclick=novo;v.querySelector("#nv2")&&(v.querySelector("#nv2").onclick=novo);
  v.querySelectorAll("[data-ag]").forEach(b=>b.onclick=()=>formVisita(null,b.dataset.ag));
  ligaVisitas(v);
}

/* ===================== mais (celular) ===================== */
function telaMais(v){
  v.innerHTML=`<p class="eyebrow">Mais</p><h1>Mais opções</h1><p class="lead">${esc(S.perfil.nome||"")}</p>
    <div class="list">
      <a class="item" href="#/relatorios"><span class="avatar">${IC("chart-column")}</span><div class="grow"><div class="t">Relatórios</div><div class="d">Visitas por empresa, mês, semana e cliente</div></div>${IC("chevron-right","sm")}</a>
      <a class="item" href="#/mapa"><span class="avatar">${IC("map-pin")}</span><div class="grow"><div class="t">Mapa dos clientes</div><div class="d">Veja a carteira no mapa</div></div>${IC("chevron-right","sm")}</a>
      <a class="item" href="#/casa"><span class="avatar">${IC("house")}</span><div class="grow"><div class="t">Minha casa e visitas</div><div class="d">${S.perfil.casa_lat!=null?"Ponto de saída definido":"Defina o seu ponto de saída"} · visita padrão de ${S.perfil.visita_padrao_min||45} min</div></div>${IC("chevron-right","sm")}</a>
      <a class="item" href="#/representadas"><span class="avatar">${IC("building-2")}</span><div class="grow"><div class="t">Representadas</div><div class="d">As empresas que você atende</div></div>${IC("chevron-right","sm")}</a>
      <a class="item" href="#/importar"><span class="avatar">${IC("file-spreadsheet")}</span><div class="grow"><div class="t">Importar planilha</div><div class="d">Traga clientes do Bling ou de qualquer sistema</div></div>${IC("chevron-right","sm")}</a>
    </div>
    <div style="margin-top:20px"><button class="btn sec block" id="sair">Sair</button></div>`;
  v.querySelector("#sair").onclick=sair;
}

/* ---------- representadas ---------- */
function telaReps(v){
  v.innerHTML=`<div class="row between"><div><p class="eyebrow">Mais</p><h1>Representadas</h1></div><button class="btn primary sm" id="nova">${IC("plus","sm")} Nova</button></div>
    <p class="lead">As empresas que você representa. Cada cliente pode ser atendido por mais de uma.</p>
    ${S.reps.length?`<div class="list">${S.reps.map(r=>`<div class="item" data-id="${esc(r.id)}"><span class="avatar">${esc((r.nome[0]||"?").toUpperCase())}</span><div class="grow"><div class="t">${esc(r.nome)}</div><div class="d">${S.clientes.filter(c=>(c.representadas||[]).includes(r.id)).length} cliente(s)${r.comissao!=null?" · comissão "+String(r.comissao).replace(".",",")+"%":""}</div></div>${IC("chevron-right","sm")}</div>`).join("")}</div>`
      :`<div class="empty"><p>Nenhuma representada ainda. Cadastre a primeira para vincular os seus clientes.</p></div>`}`;
  v.querySelector("#nova").onclick=()=>formRep(null);
  v.querySelectorAll(".item[data-id]").forEach(e=>e.onclick=()=>formRep(S.reps.find(r=>r.id===e.dataset.id)));
}
function formRep(r){
  sheet(`<h2>${r?"Editar representada":"Nova representada"}</h2>
    <div class="f"><label for="rn">Nome da empresa</label><input id="rn" value="${esc(r?r.nome:"")}" placeholder="Ex.: Indústria Exemplo Ltda"></div>
    <div class="f"><label for="rc">Comissão (%) — opcional</label><input id="rc" inputmode="decimal" value="${r&&r.comissao!=null?esc(String(r.comissao).replace(".",",")):""}" placeholder="Ex.: 5"></div>
    <div class="f"><label for="ro">Observações</label><textarea id="ro">${esc(r?r.obs:"")}</textarea></div>
    <div id="rm"></div>
    <div class="actbar"><button class="btn primary" id="rs">Salvar</button>${r?'<button class="btn danger" id="rd">Excluir</button>':""}<button class="btn sec" id="rx">Cancelar</button></div>`,d=>{
    d.querySelector("#rx").onclick=closeSheet;
    d.querySelector("#rs").onclick=async()=>{
      const nome=d.querySelector("#rn").value.trim();if(!nome){d.querySelector("#rm").innerHTML='<div class="msg err">Digite o nome da empresa.</div>';return;}
      const cm=d.querySelector("#rc").value.trim().replace(",",".");const comissao=cm===""?null:Number(cm);
      if(cm!==""&&!isFinite(comissao)){d.querySelector("#rm").innerHTML='<div class="msg err">Comissão inválida.</div>';return;}
      const obj={nome,comissao,obs:d.querySelector("#ro").value.trim()};
      const q=r?supa.from("rota_representadas").update(obj).eq("id",r.id).select().single():supa.from("rota_representadas").insert(obj).select().single();
      const{data,error}=await q;
      if(error){d.querySelector("#rm").innerHTML=`<div class="msg err">${esc(erroBanco(error))}</div>`;return;}
      if(r)Object.assign(r,data);else S.reps.push(data);
      S.reps.sort((a,b)=>a.nome.localeCompare(b.nome,"pt-BR"));closeSheet();toast("Representada salva.");rota();
    };
    r&&(d.querySelector("#rd").onclick=()=>confirma("Excluir representada?","Os clientes não são apagados; só deixam de estar vinculados a ela.","Excluir",async()=>{
      const{error}=await supa.from("rota_representadas").delete().eq("id",r.id);
      if(error)return toast(erroBanco(error));
      S.reps=S.reps.filter(x=>x.id!==r.id);toast("Representada excluída.");rota();
    }));
  });
}

/* ---------- lista de clientes ---------- */
let FILTRO={q:"",rep:""};
function telaClientes(v){
  const semLoc=S.clientes.filter(c=>c.ativo&&c.lat==null&&(c.endereco||c.cep||c.cidade)&&c.geo_status!=="falhou").length;
  v.innerHTML=`<div class="ph"><div><p class="eyebrow">Cadastro</p><h1>Clientes</h1></div><div class="actbar"><a class="btn sec" href="#/mapa">${IC("map-pin","sm")} Mapa</a><a class="btn sec" href="#/importar">${IC("file-spreadsheet","sm")} Importar</a><a class="btn primary" href="#/clientes/novo">${IC("plus","sm")} Novo cliente</a></div></div>
    ${semLoc?`<div class="msg warn row between" style="margin-bottom:14px"><span>${semLoc} cliente${semLoc>1?"s":""} sem localização no mapa.</span><button class="btn sec sm" id="loc">Localizar agora</button></div>`:""}
    <div class="row" style="margin-bottom:6px;align-items:flex-start"><div class="search grow" style="min-width:240px">${IC("search")}<input id="q" type="search" placeholder="Buscar nome, CNPJ, cidade ou comprador" value="${esc(FILTRO.q)}" aria-label="Buscar clientes"></div></div>
    ${S.reps.length?`<div class="chips" id="chips"><button class="chip ${FILTRO.rep===""?"on":""}" data-r="">Todas as empresas</button>${S.reps.map(r=>`<button class="chip ${FILTRO.rep===r.id?"on":""}" data-r="${esc(r.id)}">${esc(r.nome)}</button>`).join("")}</div>`:""}
    <p class="lead" id="cont" style="margin-bottom:10px"></p><div id="lista"></div>`;
  const desenha=()=>{
    const q=semAcento(FILTRO.q).trim();
    const lista=S.clientes.filter(c=>c.ativo).filter(c=>!FILTRO.rep||(c.representadas||[]).includes(FILTRO.rep)).filter(c=>{
      if(!q)return true;
      const t=semAcento([c.razao,c.fantasia,c.cidade,c.bairro,c.segmento,contatosDe(c.id).map(x=>x.nome).join(" ")].join(" "));
      const td=dig(c.doc);   // o CNPJ pode ser digitado com ou sem pontos
      return q.split(/\s+/).every(w=>t.includes(w)||(dig(w).length>=3&&td.includes(dig(w))));
    }).sort((a,b)=>nomeCli(a).localeCompare(nomeCli(b),"pt-BR"));
    v.querySelector("#cont").textContent=lista.length+(lista.length===1?" cliente":" clientes");
    const mostra=lista.slice(0,300),hoje=hojeISO();
    if(!lista.length){
      v.querySelector("#lista").innerHTML=`<div class="empty"><p>${S.clientes.length?"Nenhum cliente encontrado. Tente outra busca.":"Você ainda não tem clientes. Cadastre o primeiro ou importe uma planilha."}</p>${S.clientes.length?"":`<div class="actbar" style="justify-content:center"><a class="btn primary" href="#/clientes/novo">Novo cliente</a><a class="btn sec" href="#/importar">Importar planilha</a></div>`}</div>`;
      return;
    }
    // celular: lista; computador: tabela larga
    const mob=`<div class="list only-mob">${mostra.map(c=>{
      const comp=contatosDe(c.id).find(t=>t.principal)||contatosDe(c.id)[0];
      const loc=[c.cidade&&(c.cidade+(c.uf?"/"+c.uf:"")),comp&&comp.nome].filter(Boolean).join(" · ");
      return `<a class="item" href="#/clientes/${esc(c.id)}"><span class="avatar">${esc(iniciais(c))}</span><div class="grow"><div class="t">${esc(nomeCli(c))}</div><div class="d">${esc(loc||"Sem endereço")}</div></div>${!c.cep&&!c.endereco?'<span class="badge warn">sem endereço</span>':""}${IC("chevron-right","sm")}</a>`;
    }).join("")}</div>`;
    const desk=`<div class="tblwrap only-desk"><table class="tbl-click"><thead><tr><th>Cliente</th><th>Comprador</th><th>Telefone</th><th>Cidade</th><th>Representadas</th><th>Última visita</th><th>Próxima visita</th><th></th></tr></thead><tbody>${mostra.map(c=>{
      const comp=contatosDe(c.id).find(t=>t.principal)||contatosDe(c.id)[0];
      const fone=(comp&&comp.tel)||c.celular||c.tel||"";
      const u=ultimaVisita(c.id),p=proximaVisita(c.id);
      return `<tr data-cli="${esc(c.id)}"><td><b>${esc(nomeCli(c))}</b>${c.fantasia&&c.razao&&c.fantasia!==c.razao?`<div style="color:var(--n-500);font-size:12px">${esc(c.razao)}</div>`:""}</td>
        <td>${esc(comp?comp.nome:"")}</td><td style="white-space:nowrap">${esc(fmtTel(fone))}</td>
        <td>${esc([c.cidade,c.uf].filter(Boolean).join("/"))||'<span class="badge warn">sem endereço</span>'}</td>
        <td><div class="badges" style="margin:0">${(c.representadas||[]).map(id=>`<span class="badge">${esc(repNome(id))}</span>`).join("")}</div></td>
        <td style="white-space:nowrap">${u?esc(dataCurta(u.data)):"—"}</td><td style="white-space:nowrap">${p?esc(dataCurta(p.data)):"—"}</td>
        <td style="text-align:right"><button class="btn sec sm" data-ag="${esc(c.id)}">Agendar</button></td></tr>`;
    }).join("")}</tbody></table></div>`;
    v.querySelector("#lista").innerHTML=mob+desk+(lista.length>300?`<p class="lead" style="margin-top:10px">Mostrando 300 de ${lista.length}. Use a busca para achar os demais.</p>`:"");
    v.querySelectorAll("#lista tr[data-cli]").forEach(tr=>tr.onclick=e=>{if(e.target.closest("[data-ag]"))return;location.hash="#/clientes/"+tr.dataset.cli;});
    v.querySelectorAll("#lista [data-ag]").forEach(b=>b.onclick=e=>{e.stopPropagation();formVisita(null,b.dataset.ag);});
  };
  v.querySelector("#loc")&&(v.querySelector("#loc").onclick=()=>abreLocalizacao(()=>rota()));
  v.querySelector("#q").oninput=e=>{FILTRO.q=e.target.value;desenha();};
  v.querySelectorAll("#chips .chip").forEach(b=>b.onclick=()=>{FILTRO.rep=b.dataset.r;v.querySelectorAll("#chips .chip").forEach(x=>x.classList.toggle("on",x===b));desenha();});
  desenha();
}

/* ---------- cadastro / edição de cliente ---------- */
function telaCliente(v,id){
  const novo=id==="novo";
  const c=novo?{id:null,razao:"",fantasia:"",doc:"",ie:"",segmento:"",cep:"",endereco:"",numero:"",complemento:"",bairro:"",cidade:"",uf:"",tel:"",celular:"",email:"",site:"",obs:"",horario:"",tempo_visita_min:null,freq_dias:null,representadas:[],origem:"manual",ativo:true}:cliPorId(id);
  if(!c){v.innerHTML=`<div class="empty"><p>Cliente não encontrado.</p><a class="btn sec" href="#/clientes">Voltar</a></div>`;return;}
  let ctts=novo?[{_id:"n0",nome:"",cargo:"",tel:"",email:"",principal:true}]:contatosDe(c.id).map(t=>({_id:t.id,...t}));
  let seq=1;
  const campo=(k,rot,extra)=>`<div class="f"><label for="c_${k}">${rot}</label><input id="c_${k}" value="${esc(c[k]==null?"":c[k])}" ${extra||""}></div>`;
  const desenhaCtts=()=>{
    v.querySelector("#ctts").innerHTML=ctts.map((t,i)=>`<div class="ctt" data-i="${i}">
      <div class="grid2"><div class="f"><label>Nome</label><input data-f="nome" value="${esc(t.nome)}" placeholder="Ex.: Carlos (comprador)"></div><div class="f"><label>Cargo</label><input data-f="cargo" value="${esc(t.cargo)}" placeholder="Comprador, financeiro…"></div></div>
      <div class="grid2"><div class="f"><label>Telefone / WhatsApp</label><input data-f="tel" inputmode="tel" value="${esc(t.tel)}"></div><div class="f"><label>E-mail</label><input data-f="email" type="email" value="${esc(t.email)}"></div></div>
      <div class="row between"><div class="actbar">${hrefTel(t.tel)?`<a class="btn sec sm" href="${hrefTel(t.tel)}">${IC("phone","sm")} Ligar</a>`:""}${hrefWpp(t.tel)?`<a class="btn sec sm" target="_blank" rel="noopener" href="${hrefWpp(t.tel)}">${IC("message-circle","sm")} WhatsApp</a>`:""}</div>
      <button type="button" class="btn danger sm" data-rm="${i}">${IC("trash-2","sm")} Remover</button></div></div>`).join("")||`<p class="lead">Nenhum contato. Adicione o comprador ou o responsável.</p>`;
    v.querySelectorAll("#ctts [data-rm]").forEach(b=>b.onclick=()=>{lerCtts();ctts.splice(+b.dataset.rm,1);desenhaCtts();});
  };
  const lerCtts=()=>v.querySelectorAll("#ctts .ctt").forEach(el=>{const t=ctts[+el.dataset.i];el.querySelectorAll("[data-f]").forEach(i=>{t[i.dataset.f]=i.value.trim();});});
  v.innerHTML=`<div class="ph"><div class="row"><a class="iconbtn" href="#/clientes" aria-label="Voltar">${IC("arrow-left")}</a><div><p class="eyebrow" style="margin:0 0 4px">Cliente</p><h1>${novo?"Novo cliente":esc(nomeCli(c))}</h1></div></div>
      <div class="actbar">${novo?"":`<button class="btn sec" id="agv" type="button">${IC("calendar-plus","sm")} Agendar visita</button>`}<button class="btn primary" id="salvar2" type="button">Salvar cliente</button></div></div>
    <div id="msg"></div>
    <div class="formgrid">
    <div class="card"><h2>Empresa</h2>
      <div class="f"><label for="c_razao">Razão social ou nome</label><input id="c_razao" value="${esc(c.razao)}" autocomplete="off"></div>
      ${campo("fantasia","Nome fantasia")}
      <div class="grid2">${campo("doc","CNPJ ou CPF",'inputmode="numeric"')}${campo("segmento","Segmento")}</div>
      ${campo("ie","Inscrição estadual")}
    </div>
    <div class="card"><h2>Endereço</h2>
      <div class="f"><label for="c_cep">CEP</label><input id="c_cep" inputmode="numeric" maxlength="9" value="${esc(fmtCep(c.cep))}" placeholder="00000-000"><span class="hint" id="cepmsg">Digite o CEP para preencher o endereço.</span></div>
      <div class="f"><label for="c_endereco">Rua / avenida</label><input id="c_endereco" value="${esc(c.endereco)}"></div>
      <div class="grid2">${campo("numero","Número")}${campo("complemento","Complemento")}</div>
      <div class="grid2">${campo("bairro","Bairro")}<div class="grid2 keep"><div class="f"><label for="c_cidade">Cidade</label><input id="c_cidade" value="${esc(c.cidade)}"></div><div class="f"><label for="c_uf">UF</label><input id="c_uf" maxlength="2" value="${esc(c.uf)}"></div></div></div>
    </div>
    <div class="card"><h2>Telefones e e-mail da empresa</h2>
      <div class="grid2">${campo("tel","Telefone",'inputmode="tel"')}${campo("celular","Celular / WhatsApp",'inputmode="tel"')}</div>
      <div class="grid2">${campo("email","E-mail",'type="email"')}${campo("site","Site")}</div>
      <div class="actbar">${hrefTel(c.tel||c.celular)?`<a class="btn sec sm" href="${hrefTel(c.celular||c.tel)}">${IC("phone","sm")} Ligar</a>`:""}${hrefWpp(c.celular||c.tel)?`<a class="btn sec sm" target="_blank" rel="noopener" href="${hrefWpp(c.celular||c.tel)}">${IC("message-circle","sm")} WhatsApp</a>`:""}</div>
    </div>
    <div class="card"><div class="sec-h" style="margin-top:0"><h2 style="margin:0">Contatos (comprador e outros)</h2><button class="btn sec sm" id="addc" type="button">${IC("plus","sm")} Adicionar</button></div><div id="ctts"></div></div>
    <div class="card"><h2>Preferências de visita</h2>
      <div class="f"><label for="c_horario">Dias e horários em que atende</label><input id="c_horario" value="${esc(c.horario)}" placeholder="Ex.: seg a sex, 8h às 17h"></div>
      <div class="grid2"><div class="f"><label for="c_tempo">Tempo médio de visita (min)</label><input id="c_tempo" inputmode="numeric" value="${c.tempo_visita_min==null?"":esc(c.tempo_visita_min)}"></div><div class="f"><label for="c_freq">Visitar a cada (dias)</label><input id="c_freq" inputmode="numeric" value="${c.freq_dias==null?"":esc(c.freq_dias)}"></div></div>
    </div>
    <div class="card"><h2>Representadas que atendem este cliente</h2>
      ${S.reps.length?S.reps.map(r=>`<label class="chk"><input type="checkbox" data-rep="${esc(r.id)}" ${(c.representadas||[]).includes(r.id)?"checked":""}> ${esc(r.nome)}</label>`).join(""):`<p>Você ainda não cadastrou representadas. <a href="#/representadas">Cadastrar agora</a>.</p>`}
    </div>
    <div class="card"><h2>Observações</h2><div class="f" style="margin:0"><textarea id="c_obs">${esc(c.obs)}</textarea></div></div>
    ${novo?"":`<div class="card"><div class="sec-h" style="margin-top:0"><h2 style="margin:0">Histórico de visitas</h2></div>${visDoCliente(c.id).length?`<div class="list" style="border:0;border-radius:0">${visDoCliente(c.id).sort((a,b)=>chaveVis(b).localeCompare(chaveVis(a))).slice(0,8).map(x=>linhaVisita(x,{data:1,status:1,resultado:1})).join("")}</div>`:`<p style="margin:0">Nenhuma visita registrada para este cliente.</p>`}</div>`}
    </div>
    <div class="actbar" style="margin-top:16px"><button class="btn primary" id="salvar">Salvar cliente</button>${novo?"":'<button class="btn danger" id="excluir">Excluir</button>'}<a class="btn sec" href="#/clientes">Cancelar</a></div>`;
  desenhaCtts();
  v.querySelector("#salvar2").onclick=()=>v.querySelector("#salvar").click();
  v.querySelector("#agv")&&(v.querySelector("#agv").onclick=()=>formVisita(null,c.id));
  ligaVisitas(v);
  v.querySelector("#addc").onclick=()=>{lerCtts();ctts.push({_id:"n"+(seq++),nome:"",cargo:"",tel:"",email:"",principal:!ctts.length});desenhaCtts();};
  // busca do endereço pelo CEP (ViaCEP)
  const cep=v.querySelector("#c_cep"),cm=v.querySelector("#cepmsg");
  cep.oninput=async()=>{
    const d=dig(cep.value);if(d.length>5)cep.value=d.slice(0,5)+"-"+d.slice(5,8);
    if(d.length!==8){cm.textContent="Digite o CEP para preencher o endereço.";return;}
    cm.textContent="Buscando…";
    try{
      const r=await fetch("https://viacep.com.br/ws/"+d+"/json/");const j=await r.json();
      if(j.erro){cm.textContent="CEP não encontrado. Preencha o endereço à mão.";return;}
      const set=(id,val)=>{const e=v.querySelector(id);if(e&&!e.value.trim()&&val)e.value=val;};
      set("#c_endereco",j.logradouro);set("#c_bairro",j.bairro);set("#c_cidade",j.localidade);set("#c_uf",j.uf);
      cm.textContent="Endereço preenchido. Confira e informe o número.";v.querySelector("#c_numero").focus();
    }catch(e){cm.textContent="Não foi possível buscar o CEP agora. Preencha o endereço à mão.";}
  };
  v.querySelector("#salvar").onclick=async()=>{
    lerCtts();
    const g=k=>v.querySelector("#c_"+k).value.trim();
    const msg=t=>{v.querySelector("#msg").innerHTML=`<div class="msg err">${esc(t)}</div>`;window.scrollTo(0,0);};
    if(!g("razao"))return msg("Digite a razão social ou o nome do cliente.");
    const doc=dig(g("doc"));
    if(doc&&doc.length!==11&&doc.length!==14)return msg("O CNPJ tem 14 números e o CPF tem 11. Confira o que foi digitado.");
    const dup=doc&&S.clientes.find(x=>x.doc===doc&&x.id!==c.id);
    if(dup)return msg("Já existe um cliente com este CNPJ/CPF: "+nomeCli(dup)+".");
    const num=k=>{const t=g(k);return t===""?null:Math.max(0,parseInt(t,10)||0);};
    const obj={razao:g("razao"),fantasia:g("fantasia"),doc,ie:g("ie"),segmento:g("segmento"),cep:dig(g("cep")),endereco:g("endereco"),numero:g("numero"),complemento:g("complemento"),bairro:g("bairro"),cidade:g("cidade"),uf:g("uf").toUpperCase(),
      tel:g("tel"),celular:g("celular"),email:g("email"),site:g("site"),obs:v.querySelector("#c_obs").value.trim(),horario:g("horario"),tempo_visita_min:num("tempo"),freq_dias:num("freq"),
      representadas:[...v.querySelectorAll("[data-rep]")].filter(i=>i.checked).map(i=>i.dataset.rep),atualizado_em:new Date().toISOString()};
    // se o endereço mudou, o ponto no mapa antigo deixa de valer
    if(!novo&&(obj.cep!==(c.cep||"")||obj.endereco!==c.endereco||obj.numero!==c.numero||obj.cidade!==c.cidade)){obj.lat=null;obj.lng=null;}
    const b=v.querySelector("#salvar");b.disabled=true;b.textContent="Salvando…";
    try{
      const q=novo?supa.from("rota_clientes").insert({...obj,origem:"manual"}).select().single():supa.from("rota_clientes").update(obj).eq("id",c.id).select().single();
      const{data,error}=await q;if(error)throw error;
      const cid=data.id;
      // contatos: apaga os removidos, atualiza os existentes, cria os novos
      const manter=ctts.filter(t=>t.nome||t.tel||t.email||t.cargo);
      const antigos=novo?[]:contatosDe(cid);
      const remover=antigos.filter(a=>!manter.some(t=>t._id===a.id)).map(a=>a.id);
      if(remover.length){const{error:e1}=await supa.from("rota_contatos").delete().in("id",remover);if(e1)throw e1;}
      const mantidos=[];
      for(const t of manter){
        const campos={nome:t.nome,cargo:t.cargo,tel:t.tel,email:t.email,principal:false};
        if(antigos.some(a=>a.id===t._id)){const{data:u,error:e2}=await supa.from("rota_contatos").update(campos).eq("id",t._id).select().single();if(e2)throw e2;mantidos.push(u);}
        else{const{data:n,error:e3}=await supa.from("rota_contatos").insert({...campos,cliente_id:cid}).select().single();if(e3)throw e3;mantidos.push(n);}
      }
      S.contatos=S.contatos.filter(t=>t.cliente_id!==cid).concat(mantidos);
      if(novo)S.clientes.push(data);else Object.assign(c,data);
      toast("Cliente salvo.");location.hash="#/clientes";
    }catch(e){msg(erroBanco(e));b.disabled=false;b.textContent="Salvar cliente";}
  };
  const ex=v.querySelector("#excluir");
  ex&&(ex.onclick=()=>confirma("Excluir cliente?","Os contatos deste cliente também serão apagados. Isso não pode ser desfeito.","Excluir",async()=>{
    const{error}=await supa.from("rota_clientes").delete().eq("id",c.id);
    if(error)return toast(erroBanco(error));
    S.clientes=S.clientes.filter(x=>x.id!==c.id);S.contatos=S.contatos.filter(t=>t.cliente_id!==c.id);
    toast("Cliente excluído.");location.hash="#/clientes";
  }));
}

/* ===================== importação de planilha ===================== */
const CAMPOS=[
  {k:"razao",t:"Razão social ou nome",req:1,syn:["nome","razao social","razao","empresa","nome da empresa","cliente","nome do cliente"]},
  {k:"fantasia",t:"Nome fantasia",syn:["fantasia","nome fantasia"]},
  {k:"doc",t:"CNPJ ou CPF",syn:["cnpj / cpf","cnpj/cpf","cnpj","cpf","cpf/cnpj","cpf / cnpj","documento","cnpj cpf"]},
  {k:"ie",t:"Inscrição estadual",syn:["ie / rg","ie","inscricao estadual"]},
  {k:"segmento",t:"Segmento",syn:["segmento","ramo","ramo de atividade"]},
  {k:"cep",t:"CEP",syn:["cep"]},
  {k:"endereco",t:"Endereço (rua)",syn:["endereco","logradouro","rua"]},
  {k:"numero",t:"Número",syn:["numero","nro","num"]},
  {k:"complemento",t:"Complemento",syn:["complemento","compl"]},
  {k:"bairro",t:"Bairro",syn:["bairro"]},
  {k:"cidade",t:"Cidade",syn:["cidade","municipio"]},
  {k:"uf",t:"UF",syn:["uf","estado"]},
  {k:"tel",t:"Telefone",syn:["fone","telefone","tel","telefone fixo"]},
  {k:"celular",t:"Celular / WhatsApp",syn:["celular","whatsapp","movel","cel"]},
  {k:"email",t:"E-mail",syn:["e-mail","email"]},
  {k:"site",t:"Site",syn:["web site","site","website"]},
  {k:"contato",t:"Nome do comprador / contato",syn:["contatos","contato","comprador","responsavel","nome do contato"]},
  {k:"obs",t:"Observações",syn:["observacoes","observacao","obs"]},
  {k:"tipo",t:"Tipo de contato (cliente / fornecedor)",filtro:1,syn:["tipo contato","tipo de contato","tipo"]},
  {k:"vendedor",t:"Vendedor / representante",filtro:1,syn:["vendedor","representante"]},
  {k:"situacao",t:"Situação (ativo / inativo)",filtro:1,syn:["situacao","status"]},
  {k:"id_externo",t:"Código no sistema de origem",syn:["id","codigo","cod"]}
];
let IMP=null;

function chaveCab(h){return semAcento(h).replace(/\s+/g," ").trim();}
function adivinhar(cab){
  const map={},usado=new Set(),norm=cab.map(chaveCab);
  const salvo=(()=>{try{return JSON.parse(localStorage.getItem("rota_map_"+norm.join("|"))||"null");}catch(e){return null;}})();
  if(salvo){for(const k in salvo){if(salvo[k]>=0&&salvo[k]<cab.length)map[k]=salvo[k];}return{map,salvo:true};}
  for(const f of CAMPOS){
    const i=norm.findIndex((h,ix)=>!usado.has(ix)&&f.syn.includes(h));
    if(i>=0){map[f.k]=i;usado.add(i);}
  }
  return{map,salvo:false};
}
function limpaEndereco(o){
  let rua=String(o.endereco||"").trim().replace(/[,\s]+$/,"").replace(/\s{2,}/g," ");
  let num=String(o.numero||"").trim().replace(/\s{2,}/g," "),comp=String(o.complemento||"").trim();
  const m=/^(.*?),\s*(\d+[A-Za-z]?)$/.exec(rua);
  if(m){
    if(!num||/^s\/?n$/i.test(num)||!/^\d/.test(num)){ if(num&&!/^s\/?n$/i.test(num))comp=(comp+" "+num).trim(); num=m[2]; }
    rua=m[1].trim();
  }
  if(/^s\/?n$/i.test(num))num="S/N";
  o.endereco=rua;o.numero=num;o.complemento=comp;
  return o;
}
function normalizaLinha(l,map,tipoLimpo){
  const g=k=>map[k]==null?"":String(l[map[k]]==null?"":l[map[k]]).replace(/\s+\n/g,"\n").trim();
  const o={razao:g("razao"),fantasia:g("fantasia"),doc:dig(g("doc")),ie:g("ie"),segmento:g("segmento"),cep:dig(g("cep")),endereco:g("endereco"),numero:g("numero"),complemento:g("complemento"),bairro:g("bairro"),
    cidade:g("cidade"),uf:g("uf").toUpperCase().slice(0,2),tel:fmtTel(g("tel")),celular:fmtTel(g("celular")),email:g("email"),site:g("site"),obs:g("obs"),id_externo:g("id_externo")};
  if(o.cep.length!==8)o.cep=o.cep.length===7?"0"+o.cep:o.cep;
  if(o.doc&&o.doc.length!==11&&o.doc.length!==14){ if(o.doc.length===13)o.doc="0"+o.doc; else if(o.doc.length===10)o.doc="0"+o.doc; }
  if(o.fantasia&&chave(o.fantasia)===chave(o.razao))o.fantasia="";
  limpaEndereco(o);
  o._contato=g("contato");o._tipo=g("tipo");o._vendedor=g("vendedor");o._situacao=g("situacao");
  return o;
}
const chaveNomeCidade=o=>chave(o.razao)+"|"+chave(o.cidade);

function telaImportar(v){
  if(!IMP||IMP.fim)IMP={passo:1,fim:false};
  const passos=()=>`<div class="steps">${[1,2,3,4].map(n=>`<i class="${n<=IMP.passo?"on":""}"></i>`).join("")}</div>`;
  const cab=()=>`<div class="row between"><div><p class="eyebrow">Importar planilha</p><h1>${["","Escolher o arquivo","Conferir as colunas","Conferir os clientes","Importando"][IMP.passo]}</h1></div></div>${passos()}`;

  if(IMP.passo===1){
    v.innerHTML=cab()+`<p class="lead">Traga a sua carteira de clientes de qualquer sistema. Aceitamos arquivos <b>CSV</b> e <b>Excel</b> (.xlsx). No Bling: Cadastros → Contatos → Exportar.</p>
      <div id="msg"></div>
      <label class="btn primary block" for="arq" style="height:56px">${IC("upload")} Escolher arquivo</label>
      <input type="file" id="arq" accept=".csv,.txt,.xlsx,.xls,text/csv" hidden>
      <p class="lead" style="margin-top:16px">Seus dados ficam só na sua conta. Antes de gravar, você confere tudo.</p>`;
    v.querySelector("#arq").onchange=async e=>{
      const f=e.target.files[0];if(!f)return;
      if(f.size>8*1024*1024)return v.querySelector("#msg").innerHTML='<div class="msg err">Arquivo muito grande (máximo de 8 MB).</div>';
      try{
        const linhas=await lerArquivo(f);
        if(linhas.length<2)return v.querySelector("#msg").innerHTML='<div class="msg err">A planilha está vazia ou só tem o cabeçalho.</div>';
        const cabecalho=linhas[0].map(x=>String(x||"").trim());
        const{map,salvo}=adivinhar(cabecalho);
        IMP={passo:2,fim:false,nome:f.name,cab:cabecalho,linhas:linhas.slice(1),map,salvo,
             bling:cabecalho.map(chaveCab).includes("tipo contato")&&cabecalho.map(chaveCab).includes("cliente desde"),
             repId:S.reps.length===1?S.reps[0].id:"",novaRep:"",tipos:null,vendedor:"",soAtivos:true};
        telaImportar(v);
      }catch(err){v.querySelector("#msg").innerHTML=`<div class="msg err">${esc(err.message||"Não foi possível ler o arquivo.")}</div>`;}
    };
    return;
  }

  if(IMP.passo===2){
    const col=(k)=>IMP.map[k]==null?[]:IMP.linhas.map(l=>String(l[IMP.map[k]]||"").trim());
    const contar=a=>{const m=new Map();a.forEach(x=>m.set(x,(m.get(x)||0)+1));return[...m.entries()].sort((p,q)=>q[1]-p[1]);};
    const tipos=contar(col("tipo").map(x=>x||"(sem tipo)")),vends=contar(col("vendedor").filter(Boolean)),sits=contar(col("situacao").filter(Boolean));
    if(IMP.tipos==null)IMP.tipos=new Set(tipos.map(t=>t[0]).filter(n=>!/fornec/i.test(n)));
    const opcoesCol=`<option value="">— não usar —</option>`+IMP.cab.map((h,i)=>`<option value="${i}">${esc(h||"(coluna "+(i+1)+")")}</option>`).join("");
    v.innerHTML=cab()+`<p class="lead">Arquivo: <b>${esc(IMP.nome)}</b> · ${IMP.linhas.length} linha(s).${IMP.bling?" Planilha do Bling reconhecida.":""}${IMP.salvo?" Usando as colunas que você escolheu da última vez.":""}</p>
      <div id="msg"></div>
      <div class="card"><h2>Para qual representada?</h2>
        <div class="f"><label for="repsel">Representada</label><select id="repsel"><option value="">Nenhuma (só adicionar à carteira)</option>${S.reps.map(r=>`<option value="${esc(r.id)}" ${IMP.repId===r.id?"selected":""}>${esc(r.nome)}</option>`).join("")}<option value="__nova">+ Criar nova representada…</option></select></div>
        <div class="f" id="novarep" ${IMP.repId==="__nova"?"":"hidden"}><label for="nrep">Nome da nova representada</label><input id="nrep" value="${esc(IMP.novaRep)}"></div>
      </div>
      <div class="card"><h2>Quem entra na importação</h2>
        ${IMP.map.tipo!=null?`<p>Tipo de contato</p>${tipos.map(([n,q])=>`<label class="chk"><input type="checkbox" data-tipo="${esc(n)}" ${IMP.tipos.has(n)?"checked":""}> ${esc(n)} <span class="badge">${q}</span></label>`).join("")}`:""}
        ${IMP.map.vendedor!=null&&vends.length?`<div class="f" style="margin-top:10px"><label for="vend">Vendedor</label><select id="vend"><option value="">Todos os vendedores</option>${vends.map(([n,q])=>`<option value="${esc(n)}" ${IMP.vendedor===n?"selected":""}>${esc(n)} (${q})</option>`).join("")}</select></div>`:""}
        ${IMP.map.situacao!=null&&sits.length?`<label class="chk"><input type="checkbox" id="soat" ${IMP.soAtivos?"checked":""}> Somente cadastros ativos</label>`:""}
        ${IMP.map.tipo==null&&IMP.map.vendedor==null&&IMP.map.situacao==null?`<p>Todas as linhas serão conferidas na próxima etapa.</p>`:""}
      </div>
      <div class="card"><h2>Colunas da planilha</h2><p>Confira se cada informação está ligada à coluna certa.</p>
        ${CAMPOS.map(f=>`<div class="maprow"><div class="lab">${esc(f.t)}${f.req?" *":""}</div><div class="f"><select data-campo="${f.k}" aria-label="${esc(f.t)}">${opcoesCol}</select></div></div>`).join("")}
      </div>
      <div class="actbar"><button class="btn primary" id="seg">Conferir clientes</button><button class="btn sec" id="vol">Escolher outro arquivo</button></div>`;
    v.querySelectorAll("select[data-campo]").forEach(s=>{s.value=IMP.map[s.dataset.campo]==null?"":String(IMP.map[s.dataset.campo]);s.onchange=()=>{if(s.value==="")delete IMP.map[s.dataset.campo];else IMP.map[s.dataset.campo]=+s.value;IMP.tipos=null;IMP.salvo=false;};});
    v.querySelector("#repsel").onchange=e=>{IMP.repId=e.target.value;v.querySelector("#novarep").hidden=IMP.repId!=="__nova";};
    v.querySelector("#nrep").oninput=e=>{IMP.novaRep=e.target.value;};
    v.querySelectorAll("[data-tipo]").forEach(c=>c.onchange=()=>{c.checked?IMP.tipos.add(c.dataset.tipo):IMP.tipos.delete(c.dataset.tipo);});
    v.querySelector("#vend")&&(v.querySelector("#vend").onchange=e=>{IMP.vendedor=e.target.value;});
    v.querySelector("#soat")&&(v.querySelector("#soat").onchange=e=>{IMP.soAtivos=e.target.checked;});
    v.querySelector("#vol").onclick=()=>{IMP=null;telaImportar(v);};
    v.querySelector("#seg").onclick=()=>{
      if(IMP.map.razao==null)return v.querySelector("#msg").innerHTML='<div class="msg err">Escolha a coluna do nome do cliente (razão social).</div>',window.scrollTo(0,0);
      if(IMP.repId==="__nova"&&!IMP.novaRep.trim())return v.querySelector("#msg").innerHTML='<div class="msg err">Digite o nome da nova representada ou escolha outra opção.</div>',window.scrollTo(0,0);
      try{localStorage.setItem("rota_map_"+IMP.cab.map(chaveCab).join("|"),JSON.stringify(IMP.map));}catch(e){}
      montaPrevia();IMP.passo=3;telaImportar(v);
    };
    return;
  }

  if(IMP.passo===3){
    const P=IMP.previa,cont={novo:0,existe:0,repetido:0,erro:0};
    P.forEach(r=>{cont[r.estado==="semnome"?"erro":r.estado]=(cont[r.estado==="semnome"?"erro":r.estado]||0)+1;});
    const ROT={novo:["good","Novo"],existe:["","Já existe — completa os dados"],repetido:["warn","Repetido na planilha"],semnome:["crit","Sem nome"]};
    const marc=()=>P.filter(r=>r.marcado).length;
    v.innerHTML=cab()+`<p class="lead"><b>${P.length}</b> cliente(s) para conferir: ${cont.novo} novo(s), ${cont.existe} já cadastrado(s)${cont.repetido?`, ${cont.repetido} repetido(s)`:""}${cont.erro?`, ${cont.erro} sem nome`:""}. Desmarque o que não quiser importar.</p>
      <div class="tblwrap" style="max-height:56vh"><table><thead><tr><th></th><th>Cliente</th><th>Cidade</th><th>Situação</th></tr></thead><tbody>
      ${P.map((r,i)=>`<tr><td><input type="checkbox" data-r="${i}" style="width:20px;height:20px" ${r.marcado?"checked":""} ${r.estado==="semnome"||r.estado==="repetido"?"disabled":""} aria-label="Importar ${esc(r.o.razao)}"></td>
        <td><b>${esc(r.o.fantasia||r.o.razao)}</b>${r.o.fantasia?`<div class="d" style="color:var(--n-500)">${esc(r.o.razao)}</div>`:""}<div class="d" style="color:var(--n-500)">${esc(fmtDoc(r.o.doc))}${r.o._contato?" · "+esc(r.o._contato):""}</div></td>
        <td>${esc(r.o.cidade)}${r.o.uf?"/"+esc(r.o.uf):""}</td>
        <td><span class="badge ${ROT[r.estado][0]}">${ROT[r.estado][1]}</span>${!r.o.cep&&!r.o.endereco&&r.estado!=="semnome"?' <span class="badge warn">sem endereço</span>':""}</td></tr>`).join("")}
      </tbody></table></div>
      <div class="actbar" style="margin-top:16px"><button class="btn primary" id="go"></button><button class="btn sec" id="vol">Voltar</button></div>`;
    const atual=()=>{const n=marc(),b=v.querySelector("#go");b.textContent=n?`Importar ${n} cliente${n>1?"s":""}`:"Nada para importar";b.disabled=!n;};
    v.querySelectorAll("[data-r]").forEach(c=>c.onchange=()=>{P[+c.dataset.r].marcado=c.checked;atual();});
    v.querySelector("#vol").onclick=()=>{IMP.passo=2;telaImportar(v);};
    v.querySelector("#go").onclick=()=>{IMP.passo=4;telaImportar(v);executaImportacao(v);};
    atual();return;
  }

  if(IMP.passo===4){
    v.innerHTML=cab()+`<div class="card"><p id="stt">Preparando…</p><div class="progress"><i id="bar"></i></div></div><div id="res"></div>`;
  }
}

function montaPrevia(){
  const tipoSel=IMP.tipos;
  const existentesDoc=new Map(S.clientes.filter(c=>c.doc).map(c=>[c.doc,c]));
  const existentesNome=new Map(S.clientes.filter(c=>!c.doc).map(c=>[chaveNomeCidade(c),c]));
  const vistos=new Set(),out=[];
  for(const l of IMP.linhas){
    const o=normalizaLinha(l,IMP.map);
    if(IMP.map.tipo!=null&&!tipoSel.has(o._tipo||"(sem tipo)"))continue;
    if(IMP.vendedor&&o._vendedor!==IMP.vendedor)continue;
    if(IMP.soAtivos&&IMP.map.situacao!=null&&o._situacao&&!/^ativ/i.test(o._situacao))continue;
    let estado="novo",ex=null;
    if(!o.razao)estado="semnome";
    else{
      const k=o.doc||chaveNomeCidade(o);
      if(vistos.has(k))estado="repetido";
      vistos.add(k);
      if(estado==="novo"){ex=(o.doc&&existentesDoc.get(o.doc))||(!o.doc&&existentesNome.get(chaveNomeCidade(o)))||null;if(ex)estado="existe";}
    }
    out.push({o,estado,ex,marcado:estado==="novo"||estado==="existe"});
  }
  IMP.previa=out;
}

async function executaImportacao(v){
  const stt=v.querySelector("#stt"),bar=v.querySelector("#bar"),res=v.querySelector("#res");
  const set=(t,p)=>{stt.textContent=t;bar.style.width=Math.round(p*100)+"%";};
  const sel=IMP.previa.filter(r=>r.marcado);
  let falhas=0,novos=0,atualizados=0,contatosNovos=0,motivo="";
  const guardaMotivo=e=>{if(!motivo&&e)motivo=String(e.message||e).slice(0,240);};
  try{
    {const{error:e0}=await supa.from("rota_clientes").select("id").range(0,0);if(e0)throw e0;}   // as tabelas existem?
    // representada (cria se for nova)
    let repId=IMP.repId==="__nova"?"":IMP.repId;
    if(IMP.repId==="__nova"){
      const{data,error}=await supa.from("rota_representadas").insert({nome:IMP.novaRep.trim()}).select().single();
      if(error)throw error;S.reps.push(data);repId=data.id;
    }
    const camposBase=["razao","fantasia","doc","ie","segmento","cep","endereco","numero","complemento","bairro","cidade","uf","tel","celular","email","site","obs","id_externo"];
    const novosRows=sel.filter(r=>r.estado==="novo"),exist=sel.filter(r=>r.estado==="existe");
    const total=novosRows.length+exist.length;let feito=0;
    const origem=IMP.bling?"bling":"planilha";
    // 1) clientes novos, em lotes
    for(let i=0;i<novosRows.length;i+=100){
      const lote=novosRows.slice(i,i+100);
      const rows=lote.map(r=>{const x={};camposBase.forEach(k=>x[k]=r.o[k]||"");x.representadas=repId?[repId]:[];x.origem=origem;return x;});
      const{data,error}=await supa.from("rota_clientes").insert(rows).select();
      if(error){
        // se algum lote falhar (ex.: CNPJ repetido), tenta um a um para não perder o resto
        for(let j=0;j<rows.length;j++){
          const{data:d1,error:e1}=await supa.from("rota_clientes").insert(rows[j]).select().single();
          if(e1){falhas++;guardaMotivo(e1);continue;}
          S.clientes.push(d1);novos++;lote[j].novoId=d1.id;
        }
      }else{data.forEach((d,j)=>{S.clientes.push(d);lote[j].novoId=d.id;});novos+=data.length;}
      feito+=lote.length;set(`Cadastrando clientes… ${feito} de ${total}`,feito/total*0.8);
    }
    // 2) contatos (comprador) dos clientes novos
    const cts=[];
    novosRows.forEach(r=>{if(r.novoId&&r.o._contato)cts.push({cliente_id:r.novoId,nome:r.o._contato,tel:r.o.celular||r.o.tel,email:r.o.email,principal:true});});
    for(let i=0;i<cts.length;i+=200){
      const{data,error}=await supa.from("rota_contatos").insert(cts.slice(i,i+200)).select();
      if(error){falhas+=cts.slice(i,i+200).length;guardaMotivo(error);continue;}
      S.contatos.push(...data);contatosNovos+=data.length;
    }
    set("Atualizando clientes que já existiam…",0.85);
    // 3) já existentes: completa campos vazios e acrescenta a representada
    for(const r of exist){
      const c=r.ex,upd={};
      camposBase.forEach(k=>{if(!String(c[k]||"").trim()&&String(r.o[k]||"").trim())upd[k]=r.o[k];});
      if(repId&&!(c.representadas||[]).includes(repId))upd.representadas=[...(c.representadas||[]),repId];
      if(Object.keys(upd).length){
        upd.atualizado_em=new Date().toISOString();
        const{data,error}=await supa.from("rota_clientes").update(upd).eq("id",c.id).select().single();
        if(error){falhas++;guardaMotivo(error);continue;}Object.assign(c,data);atualizados++;
      }
      feito++;
    }
    set("Pronto.",1);
    IMP.fim=true;
    res.innerHTML=`<div class="msg ${falhas?"warn":"ok"}">${novos} cliente(s) novo(s), ${atualizados} atualizado(s), ${contatosNovos} contato(s) criado(s).${falhas?` ${falhas} não puderam ser gravados.`:""}${motivo?`<br><small>Motivo: ${esc(motivo)}</small>`:""}</div>
      <div class="actbar"><a class="btn primary" href="#/clientes">Ver clientes</a><button class="btn sec" id="outra">Importar outra planilha</button></div>`;
    res.querySelector("#outra").onclick=()=>{IMP=null;telaImportar(v);};
  }catch(e){
    set("Não foi possível terminar.",0);
    res.innerHTML=`<div class="msg err">${esc(erroBanco(e))} O que já foi gravado antes do erro continua salvo; você pode importar de novo — quem já existe não duplica.</div><div class="actbar"><button class="btn sec" id="vol3">Voltar</button></div>`;
    res.querySelector("#vol3").onclick=()=>{IMP.passo=3;telaImportar(v);};
  }
}

/* ===================== mapa, localização e rota (Etapa 2) ===================== */
const rad=x=>x*Math.PI/180;
function kmLinha(a,b){const R=6371,dLat=rad(b.lat-a.lat),dLng=rad(b.lng-a.lng);const h=Math.sin(dLat/2)**2+Math.cos(rad(a.lat))*Math.cos(rad(b.lat))*Math.sin(dLng/2)**2;return 2*R*Math.asin(Math.sqrt(h));}
const hojeISO=()=>{const d=new Date();return d.getFullYear()+"-"+String(d.getMonth()+1).padStart(2,"0")+"-"+String(d.getDate()).padStart(2,"0");};
const minHora=m=>{m=Math.round(m);const h=Math.floor(m/60)%24,mm=m%60;return String(h).padStart(2,"0")+":"+String(mm).padStart(2,"0");};
const horaMin=s=>{const m=/^(\d{1,2}):(\d{2})$/.exec(s||"");return m?(+m[1])*60+(+m[2]):480;};
const fmtDur=m=>{m=Math.round(m);const h=Math.floor(m/60),r=m%60;return h?(h+"h"+(r?" "+String(r).padStart(2,"0")+"min":"")):(r+" min");};
const fmtKm=k=>(Math.round(k*10)/10).toString().replace(".",",")+" km";
const fmtDiaSemana=iso=>{try{return new Date(iso+"T12:00:00").toLocaleDateString("pt-BR",{weekday:"short",day:"2-digit",month:"short"});}catch(e){return iso;}};
const lnkWaze=p=>`https://waze.com/ul?ll=${p.lat},${p.lng}&navigate=yes`;
const lnkMaps=p=>`https://www.google.com/maps/dir/?api=1&destination=${p.lat},${p.lng}&travelmode=driving`;
const enderecoLinha=c=>[[c.endereco,c.numero].filter(Boolean).join(", "),c.bairro,[c.cidade,c.uf].filter(Boolean).join("/")].filter(Boolean).join(" · ");
const ROT_GEO={numero:"",rua:"",cep:"localização aproximada (CEP)",cidade:"só a cidade — corrija o endereço",falhou:"não encontrado",pendente:""};

let leafletP=null;
function carregaLeaflet(){
  if(window.L)return Promise.resolve(true);
  if(leafletP)return leafletP;
  leafletP=new Promise(res=>{
    const css=document.createElement("link");css.rel="stylesheet";css.href="https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.css";document.head.appendChild(css);
    const s=document.createElement("script");s.src="https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.js";s.onload=()=>res(!!window.L);s.onerror=()=>res(false);document.head.appendChild(s);
  });
  return leafletP;
}
function novoMapa(el){
  const m=L.map(el).setView([-15.8,-47.9],4);
  L.tileLayer("https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png",{maxZoom:19,attribution:"© OpenStreetMap"}).addTo(m);
  return m;
}
const pino=(txt,cor)=>L.divIcon({className:"",html:`<div style="background:${cor||"#008048"};color:#fff;width:28px;height:28px;border-radius:50%;display:grid;place-items:center;font:700 13px Montserrat,sans-serif;border:2px solid #fff;box-shadow:0 2px 6px rgba(0,16,48,.35)">${esc(txt)}</div>`,iconSize:[28,28],iconAnchor:[14,14]});

/* ---- endereço -> ponto no mapa (Nominatim/OpenStreetMap, gratuito: 1 consulta por segundo) ---- */
async function nominatimBruto(params){
  for(let t=0;t<3;t++){
    let r;
    // GET simples (sem cabeçalhos extras). Quando o serviço gratuito pede calma (429), a resposta vem sem CORS e o
    // navegador a mostra como "falha de rede": tratamos igual — espera um pouco e tenta de novo.
    try{r=await fetch("https://nominatim.openstreetmap.org/search?"+new URLSearchParams({format:"jsonv2",limit:"5",addressdetails:"1",countrycodes:"br",...params}),{cache:"no-store"});}   // no-store: nunca reaproveitar uma resposta de erro guardada pelo navegador
    catch(e){await sleep(3000*(t+1));continue;}
    if(r.status===429||r.status===503){await sleep(2500*(t+1));continue;}
    if(!r.ok)throw new Error("geocoder "+r.status);
    const lista=(await r.json()).filter(x=>{const lat=+x.lat,lng=+x.lon;return lat<6&&lat>-34&&lng<-30&&lng>-74;});   // fora do Brasil = resultado errado
    return lista;
  }
  throw new Error("geocoder ocupado");
}
// Cada cidade é buscada uma vez; as ruas depois são procuradas SÓ dentro da área dessa cidade
// (sem isso, "Rua Augusta, 500, São Paulo" pode cair em outra cidade que também tem uma Rua Augusta).
const cacheCidade=new Map();
async function infoCidade(cidade,uf){
  const k=chave(cidade)+"|"+String(uf||"").toLowerCase();
  if(cacheCidade.has(k))return cacheCidade.get(k);
  const x=(await nominatimBruto({q:[cidade,uf].filter(Boolean).join(", ")}))[0];await sleep(1100);   // (countrycodes=br já restringe ao Brasil)
  let r=null;
  if(x&&x.boundingbox){const b=x.boundingbox.map(Number);r={lat:+x.lat,lng:+x.lon,vb:[b[2],b[1],b[3],b[0]].join(",")};}
  cacheCidade.set(k,r);return r;
}
async function localizar(o){
  const rua=String(o.endereco||o.casa_endereco||"").trim(),num=String(o.numero||o.casa_numero||"").trim();
  const info=o.cidade?await infoCidade(o.cidade,o.uf):null;
  const area=info?{viewbox:info.vb,bounded:"1"}:{};
  // o resultado só vale se o MUNICÍPIO dele for o do cliente (Guarulhos fica dentro da área de São Paulo, por exemplo)
  const naCidade=x=>{
    if(!o.cidade||!info)return true;
    const a=x.address||{},mun=a.city||a.town||a.municipality||a.village||a.county||"";
    return mun?chave(mun)===chave(o.cidade):semAcento(x.display_name||"").includes(semAcento(o.cidade));
  };
  const t=[];
  if(rua&&o.cidade&&/\d/.test(num))t.push(["numero",{q:`${rua}, ${num}, ${o.cidade}`,...area}]);
  if(rua&&o.cidade)t.push(["rua",{q:`${rua}, ${o.cidade}`,...area}]);
  if(dig(o.cep).length===8)t.push(["cep",{postalcode:fmtCep(o.cep)}]);   // sem "area": o CEP já é específico; a conferência da cidade vem abaixo
  for(const[status,p] of t){
    const lista=await nominatimBruto(p);await sleep(1100);   // respeita o limite gratuito do serviço
    const x=lista.find(naCidade);
    if(x)return{lat:+x.lat,lng:+x.lon,status};
  }
  if(info)return{lat:info.lat,lng:info.lng,status:"cidade"};
  return{status:"falhou"};
}
async function buscaCep(cep){
  const d=dig(cep);if(d.length!==8)return null;
  try{const r=await fetch("https://viacep.com.br/ws/"+d+"/json/");const j=await r.json();return j.erro?null:j;}catch(e){return null;}
}
function abreLocalizacao(depois){
  const lista=S.clientes.filter(c=>c.ativo&&c.lat==null&&(c.endereco||c.cep||c.cidade)&&c.geo_status!=="falhou");
  if(!lista.length)return toast("Todos os clientes já estão no mapa.");
  let cancelar=false;
  sheet(`<h2>Localizar clientes no mapa</h2><p>Buscamos cada endereço, um por vez (cerca de 1 a 3 segundos por cliente). Pode deixar esta tela aberta.</p>
    <div class="progress"><i id="pb"></i></div><p id="pt" style="margin:10px 0 16px">${lista.length} cliente(s) para localizar.</p>
    <div class="actbar"><button class="btn primary" id="pgo">Começar</button><button class="btn sec" id="pcl">Fechar</button></div>`,d=>{
    d.querySelector("#pcl").onclick=()=>{cancelar=true;closeSheet();depois&&depois();};
    d.querySelector("#pgo").onclick=async()=>{
      d.querySelector("#pgo").disabled=true;
      let exato=0,aprox=0,falha=0,erros=0,parou="";
      for(let i=0;i<lista.length&&!cancelar;i++){
        const c=lista[i],pt=d.querySelector("#pt"),pb=d.querySelector("#pb");if(!pt)break;
        pt.textContent=`Localizando ${i+1} de ${lista.length}: ${nomeCli(c)}`;pb.style.width=Math.round(i/lista.length*100)+"%";
        let r;
        try{r=await localizar(c);}catch(e){erros++;await sleep(2000);continue;}   // sem internet/serviço fora: tenta o próximo e deixa este para depois
        const upd=r.status==="falhou"?{geo_status:"falhou"}:{lat:r.lat,lng:r.lng,geo_status:r.status};
        const{data,error}=await supa.from("rota_clientes").update(upd).eq("id",c.id).select().single();
        if(error){parou=erroBanco(error);break;}
        Object.assign(c,data);
        if(r.status==="falhou")falha++;else if(r.status==="cep"||r.status==="cidade")aprox++;else exato++;
      }
      const pt=d.querySelector("#pt");if(!pt)return;
      d.querySelector("#pb").style.width="100%";
      pt.innerHTML=parou?`<span style="color:var(--danger)">${esc(parou)}</span>`
        :`Pronto. ${exato} localizado(s) com precisão, ${aprox} de forma aproximada, ${falha} não encontrado(s)${erros?`, ${erros} para tentar de novo (falha de conexão)`:""}.${aprox||falha?" Os aproximados e não encontrados podem ser corrigidos no cadastro do cliente (rua, número e CEP).":""}`;
      d.querySelector("#pgo").hidden=true;d.querySelector("#pcl").textContent="Concluir";
    };
  });
}

/* ---- matriz de tempos, melhor ordem ---- */
function matrizEstimada(pts){
  const n=pts.length,dist=[],dur=[];
  for(let i=0;i<n;i++){dist.push([]);dur.push([]);for(let j=0;j<n;j++){const km=i===j?0:kmLinha(pts[i],pts[j])*1.3;dist[i].push(km*1000);dur[i].push(km/45*3600);}}
  return{dist,dur,tipo:"estimativa"};
}
/* Tempos e distâncias PELAS RUAS. Ordem de tentativa:
   1) OpenRouteService, pela função rota-ors (só se a chave estiver configurada no Supabase);
   2) OSRM, o serviço público e gratuito do OpenStreetMap (sem chave; uso moderado, sem garantia de disponibilidade);
   3) estimativa pela distância em linha reta. */
let ORS_OFF=false;
const fixaMatriz=(M,E)=>M.map((l,i)=>l.map((x,j)=>(typeof x==="number"?x:E[i][j])));
async function matriz(pts){
  const est=matrizEstimada(pts);
  let motivo="";
  if(!ORS_OFF){
    try{
      const{data,error}=await supa.functions.invoke("rota-ors",{body:{tipo:"matriz",locais:pts.map(p=>[p.lng,p.lat])}});
      if(error)throw error;
      if(data&&data.ok)return{dist:fixaMatriz(data.distancias,est.dist),dur:fixaMatriz(data.duracoes,est.dur),tipo:"ruas",fonte:"ors"};
      if(data&&/n[aã]o configurada/i.test(data.msg||""))ORS_OFF=true;   // sem chave: não insiste nesta sessão
      motivo=(data&&data.msg)||"";
    }catch(e){ORS_OFF=true;}
  }
  try{
    const c=pts.map(p=>p.lng+","+p.lat).join(";");
    const r=await fetch("https://router.project-osrm.org/table/v1/driving/"+c+"?annotations=duration,distance",{cache:"no-store"});
    if(!r.ok)throw new Error("osrm "+r.status);
    const j=await r.json();
    if(j.code!=="Ok"||!j.durations)throw new Error("osrm "+j.code);
    return{dist:fixaMatriz(j.distances,est.dist),dur:fixaMatriz(j.durations,est.dur),tipo:"ruas",fonte:"osrm"};
  }catch(e){return{...est,motivo:motivo||"o serviço de rotas pelas ruas não respondeu"};}
}
async function tracado(seq,fonte){
  try{
    if(fonte==="ors"){
      const{data}=await supa.functions.invoke("rota-ors",{body:{tipo:"rota",locais:seq.map(p=>[p.lng,p.lat])}});
      return data&&data.ok?data.geometria:null;
    }
    await sleep(1100);   // o serviço público pede no máximo 1 consulta por segundo
    const r=await fetch("https://router.project-osrm.org/route/v1/driving/"+seq.map(p=>p.lng+","+p.lat).join(";")+"?overview=full&geometries=geojson",{cache:"no-store"});
    const j=await r.json();
    return j.code==="Ok"&&j.routes&&j.routes[0]?j.routes[0].geometry:null;
  }catch(e){return null;}   // sem traçado: o mapa desenha linhas retas
}
function melhorOrdem(dur,n,voltar){   // 0 = saída; 1..n = paradas
  if(n<=0)return[];
  if(n===1)return[1];
  const custo=ord=>{let c=dur[0][ord[0]];for(let i=0;i<ord.length-1;i++)c+=dur[ord[i]][ord[i+1]];return c+(voltar?dur[ord[ord.length-1]][0]:0);};
  if(n<=15){   // exato (programação dinâmica por subconjuntos)
    const N=1<<n,INF=1e18,dp=new Float64Array(N*n).fill(INF),pai=new Int8Array(N*n).fill(-1);
    for(let i=0;i<n;i++)dp[(1<<i)*n+i]=dur[0][i+1];
    for(let m=1;m<N;m++)for(let l=0;l<n;l++){
      const v=dp[m*n+l];if(v>=INF||!(m&(1<<l)))continue;
      for(let k=0;k<n;k++){if(m&(1<<k))continue;const nm=m|(1<<k),c=v+dur[l+1][k+1];if(c<dp[nm*n+k]){dp[nm*n+k]=c;pai[nm*n+k]=l;}}
    }
    let best=INF,bl=0;const full=N-1;
    for(let l=0;l<n;l++){const c=dp[full*n+l]+(voltar?dur[l+1][0]:0);if(c<best){best=c;bl=l;}}
    const ord=[];let m=full,l=bl;
    while(l>=0){ord.push(l+1);const p=pai[m*n+l];m&=~(1<<l);l=p;}
    return ord.reverse();
  }
  // muitas paradas: vizinho mais próximo + melhoria 2-opt
  let rest=[...Array(n).keys()].map(i=>i+1),ord=[],cur=0;
  while(rest.length){let bi=0;for(let i=1;i<rest.length;i++)if(dur[cur][rest[i]]<dur[cur][rest[bi]])bi=i;cur=rest.splice(bi,1)[0];ord.push(cur);}
  let melhorou=true,voltas=0;
  while(melhorou&&voltas++<50){melhorou=false;
    for(let i=0;i<ord.length-1;i++)for(let j=i+1;j<ord.length;j++){
      const nv=[...ord.slice(0,i),...ord.slice(i,j+1).reverse(),...ord.slice(j+1)];
      if(custo(nv)<custo(ord)-1){ord=nv;melhorou=true;}
    }
  }
  return ord;
}

/* ---- Minha casa (ponto de saída) ---- */
function telaCasa(v){
  const p=S.perfil;
  const f=(id,rot,val,extra)=>`<div class="f"><label for="${id}">${rot}</label><input id="${id}" value="${esc(val||"")}" ${extra||""}></div>`;
  v.innerHTML=`<div class="row between" style="margin-bottom:8px"><a class="iconbtn" href="#/mais" aria-label="Voltar">${IC("arrow-left")}</a><h1 style="font-size:20px;flex:1;margin:0 12px">Minha casa e visitas</h1></div>
    <p class="lead">A rota começa e termina aqui, a não ser que você escolha outro ponto.</p><div id="msg"></div>
    <div class="card"><h2>Ponto de saída</h2>
      <div class="f"><label for="h_cep">CEP</label><input id="h_cep" inputmode="numeric" maxlength="9" value="${esc(fmtCep(p.casa_cep))}" placeholder="00000-000"><span class="hint" id="h_cepmsg">Digite o CEP para preencher o endereço.</span></div>
      ${f("h_rua","Rua / avenida",p.casa_endereco)}
      <div class="grid2">${f("h_num","Número",p.casa_numero)}${f("h_bairro","Bairro",p.casa_bairro)}</div>
      <div class="grid2 keep">${f("h_cid","Cidade",p.casa_cidade)}${f("h_uf","UF",p.casa_uf,'maxlength="2"')}</div>
      ${p.casa_lat!=null?`<p style="margin:0;color:var(--green-500)">Ponto no mapa definido.</p>`:`<p style="margin:0">Ponto no mapa ainda não definido.</p>`}
    </div>
    <div class="card"><h2>Visitas</h2>
      <div class="f"><label for="h_min">Tempo padrão de cada visita (minutos)</label><input id="h_min" inputmode="numeric" value="${esc(p.visita_padrao_min||45)}"><span class="hint">Vale quando o cliente não tem um tempo próprio no cadastro.</span></div>
    </div>
    <div class="actbar"><button class="btn primary" id="h_salvar">Salvar</button><a class="btn sec" href="#/mais">Cancelar</a></div>`;
  const cep=v.querySelector("#h_cep"),cm=v.querySelector("#h_cepmsg");
  cep.oninput=async()=>{
    const d=dig(cep.value);if(d.length>5)cep.value=d.slice(0,5)+"-"+d.slice(5,8);
    if(d.length!==8){cm.textContent="Digite o CEP para preencher o endereço.";return;}
    cm.textContent="Buscando…";const j=await buscaCep(d);
    if(!j){cm.textContent="CEP não encontrado. Preencha à mão.";return;}
    const set=(id,val)=>{const e=v.querySelector(id);if(e&&!e.value.trim()&&val)e.value=val;};
    set("#h_rua",j.logradouro);set("#h_bairro",j.bairro);set("#h_cid",j.localidade);set("#h_uf",j.uf);
    cm.textContent="Endereço preenchido. Informe o número.";v.querySelector("#h_num").focus();
  };
  v.querySelector("#h_salvar").onclick=async()=>{
    const g=id=>v.querySelector(id).value.trim();
    const msg=(t,tp)=>{v.querySelector("#msg").innerHTML=`<div class="msg ${tp||"err"}">${esc(t)}</div>`;window.scrollTo(0,0);};
    const min=parseInt(g("#h_min"),10);
    if(!(min>=5&&min<=480))return msg("O tempo de visita deve ficar entre 5 e 480 minutos.");
    if(!g("#h_rua")||!g("#h_cid"))return msg("Informe pelo menos a rua e a cidade da sua casa.");
    const b=v.querySelector("#h_salvar");b.disabled=true;b.textContent="Localizando no mapa…";
    try{
      const o={endereco:g("#h_rua"),numero:g("#h_num"),bairro:g("#h_bairro"),cidade:g("#h_cid"),uf:g("#h_uf").toUpperCase(),cep:dig(g("#h_cep"))};
      const r=await localizar(o);
      if(r.status==="falhou"||r.status==="cidade"){b.disabled=false;b.textContent="Salvar";return msg("Não encontramos esse endereço no mapa. Confira a rua, o número e a cidade.");}
      const upd={casa_cep:o.cep,casa_endereco:o.endereco,casa_numero:o.numero,casa_bairro:o.bairro,casa_cidade:o.cidade,casa_uf:o.uf,casa_lat:r.lat,casa_lng:r.lng,visita_padrao_min:min};
      const{data,error}=await supa.from("rota_perfis").update(upd).eq("id",S.uid).select().single();
      if(error)throw error;
      Object.assign(S.perfil,data);toast("Salvo.");location.hash="#/mais";
    }catch(e){b.disabled=false;b.textContent="Salvar";msg(erroBanco(e));}
  };
}

/* ---- mapa da carteira ---- */
async function telaMapa(v){
  let rep="";
  v.innerHTML=`<div class="row between"><div><p class="eyebrow">Carteira</p><h1>Mapa</h1></div><a class="btn sec sm" href="#/clientes">Lista</a></div>
    ${S.reps.length?`<div class="chips" id="chips"><button class="chip on" data-r="">Todas</button>${S.reps.map(r=>`<button class="chip" data-r="${esc(r.id)}">${esc(r.nome)}</button>`).join("")}</div>`:""}
    <div id="mapa" class="mapbox"></div><p class="lead" id="mapinfo"></p>`;
  if(!(await carregaLeaflet())){v.querySelector("#mapa").innerHTML='<div class="msg err" style="margin:14px">Não foi possível carregar o mapa. Verifique a internet.</div>';return;}
  const m=novoMapa(v.querySelector("#mapa")),camada=L.layerGroup().addTo(m);
  const desenha=()=>{
    camada.clearLayers();
    const cs=S.clientes.filter(c=>c.ativo&&c.lat!=null&&(!rep||(c.representadas||[]).includes(rep)));
    cs.forEach(c=>{
      const mk=L.marker([c.lat,c.lng],{icon:pino("",c.geo_status==="cep"||c.geo_status==="cidade"?"#f2a71b":"#008048")}).addTo(camada);
      mk.bindPopup(`<b>${esc(nomeCli(c))}</b><br>${esc(enderecoLinha(c))}<br><a href="#/clientes/${esc(c.id)}">Abrir cadastro</a>`);
    });
    if(cs.length)m.fitBounds(L.latLngBounds(cs.map(c=>[c.lat,c.lng])).pad(0.15),{maxZoom:15});
    const sem=S.clientes.filter(c=>c.ativo&&c.lat==null).length;
    v.querySelector("#mapinfo").innerHTML=`${cs.length} cliente(s) no mapa${sem?` · ${sem} sem localização. <a href="#/clientes">Localizar na lista</a>`:""}. Pontos em laranja têm localização aproximada.`;
  };
  v.querySelectorAll("#chips .chip").forEach(b=>b.onclick=()=>{rep=b.dataset.r;v.querySelectorAll("#chips .chip").forEach(x=>x.classList.toggle("on",x===b));desenha();});
  desenha();setTimeout(()=>m.invalidateSize(),200);
}

/* ===================== agenda de visitas ===================== */
const STATUS_VIS={agendada:["","Agendada"],realizada:["good","Realizada"],cancelada:["crit","Cancelada"]};
const RESULTADOS=["Visita realizada","Pedido fechado","Pedido em negociação","Sem interesse","Cliente ausente — voltar depois"];
const hhmm=h=>String(h||"").slice(0,5);
const isoLocal=d=>d.getFullYear()+"-"+String(d.getMonth()+1).padStart(2,"0")+"-"+String(d.getDate()).padStart(2,"0");
const somaDias=(iso,n)=>{const d=new Date(iso+"T12:00:00");d.setDate(d.getDate()+n);return isoLocal(d);};
const dataCurta=iso=>{const p=String(iso||"").split("-");return p.length===3?p[2]+"/"+p[1]:"";};
function rotuloData(iso){
  const h=hojeISO();
  if(iso===h)return"Hoje";if(iso===somaDias(h,1))return"Amanhã";if(iso===somaDias(h,-1))return"Ontem";
  return new Date(iso+"T12:00:00").toLocaleDateString("pt-BR",{weekday:"short",day:"2-digit",month:"2-digit"});
}
const chaveVis=x=>(x.data||"")+" "+(hhmm(x.hora)||"99:99")+" "+String(x.ordem==null?99:x.ordem).padStart(3,"0");
const visDoCliente=id=>S.visitas.filter(x=>x.cliente_id===id);
const ultimaVisita=id=>visDoCliente(id).filter(x=>x.status==="realizada").sort((a,b)=>String(b.data).localeCompare(String(a.data)))[0]||null;
const proximaVisita=id=>visDoCliente(id).filter(x=>x.status==="agendada"&&x.data>=hojeISO()).sort((a,b)=>chaveVis(a).localeCompare(chaveVis(b)))[0]||null;
const pegaGPS=()=>new Promise(res=>{if(!navigator.geolocation)return res(null);navigator.geolocation.getCurrentPosition(p=>res({lat:p.coords.latitude,lng:p.coords.longitude}),()=>res(null),{enableHighAccuracy:true,timeout:9000,maximumAge:60000});});

function linhaVisita(x,o){
  o=o||{};const c=cliPorId(x.cliente_id);
  const reps=(x.representadas||[]).map(repNome).filter(Boolean);
  const loc=c?[c.cidade&&(c.cidade+(c.uf?"/"+c.uf:"")),x.assunto].filter(Boolean).join(" · "):"";
  const st=STATUS_VIS[x.status]||["",x.status];
  return `<div class="vis ${x.status==="cancelada"?"cancel":""}" data-vis="${esc(x.id)}"><div class="hr">${o.data?esc(rotuloData(x.data)):(esc(hhmm(x.hora))||"—")}<small>${o.data?(esc(hhmm(x.hora))||"sem hora"):(x.duracao_min?x.duracao_min+" min":"")}</small></div>
    <div class="grow"><div class="t">${esc(c?nomeCli(c):"Cliente removido")}</div><div class="d">${esc(loc)}${o.resultado&&x.resultado?` · ${esc(x.resultado)}`:""}</div>
    <div class="badges">${x.status!=="agendada"||o.status?`<span class="badge ${st[0]}">${st[1]}</span>`:""}${reps.map(n=>`<span class="badge">${esc(n)}</span>`).join("")}</div></div>${IC("chevron-right","sm")}</div>`;
}
const ligaVisitas=root=>root.querySelectorAll("[data-vis]").forEach(e=>e.onclick=()=>abreVisita(e.dataset.vis));

async function gravaVisita(id,campos){
  const q=id?supa.from("rota_visitas").update({...campos,atualizado_em:new Date().toISOString()}).eq("id",id).select().single():supa.from("rota_visitas").insert(campos).select().single();
  const{data,error}=await q;if(error)throw error;
  const i=S.visitas.findIndex(v=>v.id===data.id);if(i>=0)S.visitas[i]=data;else S.visitas.push(data);
  return data;
}

/* ---- detalhes da visita ---- */
function abreVisita(id){
  const x=S.visitas.find(v=>v.id===id);if(!x)return;
  const c=cliPorId(x.cliente_id);
  const reps=(x.representadas||[]).map(repNome).filter(Boolean);
  const st=STATUS_VIS[x.status]||["",x.status];
  const botoes=x.status==="agendada"
    ?`<button class="btn primary" id="vo">${IC("check","sm")} Concluir</button><button class="btn sec" id="ve">Editar</button><button class="btn danger" id="vk">Cancelar visita</button>`
    :x.status==="realizada"
      ?`<button class="btn sec" id="vo">Editar anotações</button><button class="btn sec" id="vr">Voltar para agendada</button>`
      :`<button class="btn primary" id="ve">Reagendar</button>`;
  sheet(`<h2>${esc(c?nomeCli(c):"Cliente removido")}</h2>
    <p>${esc(rotuloData(x.data))}${hhmm(x.hora)?" às "+esc(hhmm(x.hora)):""}${x.duracao_min?" · "+x.duracao_min+" min":""}</p>
    <div class="badges" style="margin:0 0 12px"><span class="badge ${st[0]}">${st[1]}</span>${reps.map(n=>`<span class="badge">${esc(n)}</span>`).join("")}</div>
    ${c?`<p style="margin-bottom:8px">${esc(enderecoLinha(c))||"Sem endereço cadastrado"}</p>`:""}
    ${x.assunto?`<p><b>Assunto:</b> ${esc(x.assunto)}</p>`:""}
    ${x.resultado?`<p><b>Resultado:</b> ${esc(x.resultado)}</p>`:""}
    ${temVenda(x)?`<p><b>Venda:</b> ${esc(textoVendas(x))}</p>`:""}
    ${x.notas?`<p style="white-space:pre-wrap">${esc(x.notas)}</p>`:""}
    <div class="actbar" style="margin-bottom:10px">${botoes}</div>
    <div class="actbar">${c?`<a class="btn sec sm" href="#/clientes/${esc(c.id)}">Abrir cliente</a>`:""}${c&&c.lat!=null?`<a class="btn sec sm" target="_blank" rel="noopener" href="${esc(lnkWaze(c))}">Waze</a><a class="btn sec sm" target="_blank" rel="noopener" href="${esc(lnkMaps(c))}">Google Maps</a>`:""}${hrefWpp(c&&(c.celular||c.tel))?`<a class="btn sec sm" target="_blank" rel="noopener" href="${esc(hrefWpp(c.celular||c.tel))}">WhatsApp</a>`:""}<button class="btn danger sm" id="vd">Excluir</button><button class="btn sec sm" id="vf">Fechar</button></div>`,d=>{
    const q=s=>d.querySelector(s);
    q("#vf").onclick=closeSheet;
    q("#vo")&&(q("#vo").onclick=()=>{closeSheet();concluirVisita(x);});
    q("#ve")&&(q("#ve").onclick=()=>{closeSheet();formVisita(x,null);});
    q("#vk")&&(q("#vk").onclick=()=>{closeSheet();confirma("Cancelar esta visita?","Ela continua no histórico, marcada como cancelada.","Cancelar visita",async()=>{try{await gravaVisita(x.id,{status:"cancelada"});toast("Visita cancelada.");rota();}catch(e){toast(erroBanco(e));}});});
    q("#vr")&&(q("#vr").onclick=async()=>{try{await gravaVisita(x.id,{status:"agendada",realizada_em:null});closeSheet();toast("Visita voltou para agendada.");rota();}catch(e){toast(erroBanco(e));}});
    q("#vd").onclick=()=>{closeSheet();confirma("Excluir esta visita?","Isso apaga a visita e as anotações dela. Não dá para desfazer.","Excluir",async()=>{
      const{error}=await supa.from("rota_visitas").delete().eq("id",x.id);if(error)return toast(erroBanco(error));
      S.visitas=S.visitas.filter(v=>v.id!==x.id);toast("Visita excluída.");rota();});};
  });
}

/* ---- concluir visita ---- */
function concluirVisita(x){
  const c=cliPorId(x.cliente_id);
  // venda (opcional): um campo por empresa da visita; sem empresa, um campo só
  const camposVenda=((x.representadas||[]).length?x.representadas:["_"]).map(id=>`<div class="f"><label for="vd_${id}">Valor vendido${id==="_"?"":" — "+esc(repNome(id))} (R$)</label><input id="vd_${id}" data-vd="${esc(id)}" inputmode="decimal" placeholder="0,00" value="${x.vendas&&+x.vendas[id]>0?esc(money(x.vendas[id])):""}">${id!=="_"&&comRep(id)!=null?`<span class="hint">Comissão combinada: ${esc(String(comRep(id)).replace(".",","))}%</span>`:""}</div>`).join("");
  sheet(`<h2>${x.status==="realizada"?"Anotações da visita":"Concluir visita"}</h2><p>${esc(c?nomeCli(c):"")} · ${esc(rotuloData(x.data))}</p>
    <div class="f"><label for="cr">Como foi?</label><select id="cr">${RESULTADOS.map(r=>`<option ${(x.resultado||RESULTADOS[0])===r?"selected":""}>${esc(r)}</option>`).join("")}</select></div>
    <div class="f"><label for="cn">Anotações</label><textarea id="cn" placeholder="O que foi conversado, pedidos, próximos passos…">${esc(x.notas)}</textarea></div>
    <p style="margin:6px 0 8px"><b>Venda</b> (opcional): só o valor dos produtos, sem frete e instalação. Deixe em branco se não houve venda.</p>${camposVenda}
    ${x.status==="realizada"?"":`<label class="chk"><input type="checkbox" id="cg"> Registrar a minha localização agora (GPS)</label>`}
    <div class="f" style="margin-top:6px"><label for="cp">Agendar a próxima visita em (opcional)</label><input id="cp" type="date"></div>
    <div id="cm"></div><div class="actbar"><button class="btn primary" id="cs2">${x.status==="realizada"?"Salvar":"Concluir"}</button><button class="btn sec" id="cx">Cancelar</button></div>`,d=>{
    const q=s=>d.querySelector(s);
    q("#cx").onclick=closeSheet;
    q("#cs2").onclick=async()=>{
      const b=q("#cs2");b.disabled=true;b.textContent="Salvando…";
      try{
        const campos={resultado:q("#cr").value,notas:q("#cn").value.trim()};
        const vendas={};let invalido=false;
        d.querySelectorAll("[data-vd]").forEach(i=>{const n=parseMoney(i.value);if(Number.isNaN(n))invalido=true;else if(n>0)vendas[i.dataset.vd]=n;});
        if(invalido)throw Object.assign(new Error("O valor da venda está inválido. Use só números, por exemplo 1.500,00."),{validacao:true});
        if(Object.keys(vendas).length||temVenda(x))campos.vendas=vendas;   // só envia o campo quando há venda (ou para limpar uma antiga)
        if(x.status!=="realizada"){campos.status="realizada";campos.realizada_em=new Date().toISOString();}
        if(q("#cg")&&q("#cg").checked){const p=await pegaGPS();if(p){campos.checkin_lat=p.lat;campos.checkin_lng=p.lng;}else toast("Não foi possível pegar a localização. A visita foi concluída assim mesmo.");}
        await gravaVisita(x.id,campos);
        const prox=q("#cp").value;
        if(prox)await gravaVisita(null,{cliente_id:x.cliente_id,data:prox,representadas:x.representadas||[],assunto:x.assunto||""});
        closeSheet();toast(prox?"Visita concluída e próxima agendada.":"Visita concluída.");rota();
      }catch(e){q("#cm").innerHTML=`<div class="msg err">${esc(e&&e.validacao?e.message:erroBanco(e))}</div>`;b.disabled=false;b.textContent=x.status==="realizada"?"Salvar":"Concluir";}
    };
  });
}

/* ---- nova visita / editar ---- */
function formVisita(x,cliId){
  const novo=!x;
  let cli=cliPorId(x?x.cliente_id:cliId)||null;
  const pad=S.perfil.visita_padrao_min||45;
  sheet(`<h2>${novo?"Nova visita":"Editar visita"}</h2>
    <div class="f"><label for="vc">Cliente</label><input id="vc" autocomplete="off" placeholder="Digite o nome do cliente" value="${esc(cli?nomeCli(cli):"")}"><div id="vcl" class="pickbox" hidden></div></div>
    <div class="grid3"><div class="f"><label for="vd">Data</label><input id="vd" type="date" value="${esc(x?x.data:(AG.dia||hojeISO()))}"></div>
      <div class="f"><label for="vh">Hora (opcional)</label><input id="vh" type="time" value="${esc(x?hhmm(x.hora):"")}"></div>
      <div class="f"><label for="vm">Duração (min)</label><input id="vm" inputmode="numeric" value="${x&&x.duracao_min?esc(x.duracao_min):""}" placeholder="${cli&&cli.tempo_visita_min?cli.tempo_visita_min:pad}"></div></div>
    <div class="f"><label>Visita em nome de (marque uma ou mais empresas)</label><div id="vr"></div></div>
    <div class="f"><label for="va">Assunto</label><input id="va" value="${esc(x?x.assunto:"")}" placeholder="Ex.: apresentar a linha nova"></div>
    <div class="f"><label for="vn">Observações</label><textarea id="vn">${esc(x?x.notas:"")}</textarea></div>
    <div id="vmsg"></div><div class="actbar"><button class="btn primary" id="vs">Salvar</button><button class="btn sec" id="vx">Cancelar</button></div>`,d=>{
    const q=s=>d.querySelector(s);
    const desenhaReps=sel=>{
      q("#vr").innerHTML=S.reps.length?S.reps.map(r=>`<label class="chk"><input type="checkbox" data-vr="${esc(r.id)}" ${sel.includes(r.id)?"checked":""}> ${esc(r.nome)}</label>`).join(""):`<p style="margin:0">Você ainda não cadastrou representadas. <a href="#/representadas">Cadastrar agora</a>.</p>`;
    };
    desenhaReps(x?(x.representadas||[]):(cli?(cli.representadas||[]):[]));
    const inp=q("#vc"),box=q("#vcl");
    inp.oninput=()=>{
      if(cli&&inp.value!==nomeCli(cli))cli=null;
      const t=semAcento(inp.value).trim();
      if(!t||cli){box.hidden=true;return;}
      const res=S.clientes.filter(c=>c.ativo).filter(c=>t.split(/\s+/).every(w=>semAcento([c.razao,c.fantasia,c.cidade].join(" ")).includes(w)||(dig(w).length>=3&&dig(c.doc).includes(dig(w))))).slice(0,8);
      box.innerHTML=res.length?res.map(c=>`<button type="button" data-p="${esc(c.id)}">${esc(nomeCli(c))}<small>${esc([c.cidade,c.uf].filter(Boolean).join("/"))}</small></button>`).join(""):`<button type="button" disabled>Nenhum cliente encontrado</button>`;
      box.hidden=false;
      box.querySelectorAll("[data-p]").forEach(b=>b.onclick=()=>{
        cli=cliPorId(b.dataset.p);inp.value=nomeCli(cli);box.hidden=true;
        q("#vm").placeholder=cli.tempo_visita_min?cli.tempo_visita_min:pad;
        desenhaReps(cli.representadas||[]);
      });
    };
    q("#vx").onclick=closeSheet;
    q("#vs").onclick=async()=>{
      const msg=t=>{q("#vmsg").innerHTML=`<div class="msg err">${esc(t)}</div>`;};
      if(!cli)return msg("Escolha o cliente na lista que aparece ao digitar.");
      const data=q("#vd").value;if(!data)return msg("Escolha a data da visita.");
      const mm=q("#vm").value.trim();const dur=mm===""?null:parseInt(mm,10);
      if(mm!==""&&!(dur>=5&&dur<=480))return msg("A duração deve ficar entre 5 e 480 minutos.");
      const campos={cliente_id:cli.id,data,hora:q("#vh").value||null,duracao_min:dur,representadas:[...d.querySelectorAll("[data-vr]")].filter(i=>i.checked).map(i=>i.dataset.vr),assunto:q("#va").value.trim(),notas:q("#vn").value.trim()};
      if(x&&x.status==="cancelada")campos.status="agendada";
      const b=q("#vs");b.disabled=true;b.textContent="Salvando…";
      try{await gravaVisita(x?x.id:null,campos);AG.dia=data;AG.mes=data.slice(0,7);closeSheet();toast("Visita salva.");rota();}
      catch(e){msg(erroBanco(e));b.disabled=false;b.textContent="Salvar";}
    };
    if(!cli)inp.focus();
  });
}

/* ---- tela da agenda ---- */
let AG={mes:null,dia:null,aba:"dia",rep:""};
function telaAgenda(v){
  const hoje=hojeISO();
  if(!AG.dia)AG.dia=hoje;
  if(!AG.mes)AG.mes=AG.dia.slice(0,7);
  v.innerHTML=`<div class="ph"><div><p class="eyebrow">Agenda</p><h1>Visitas</h1></div><div class="actbar"><button class="btn primary" id="nv">${IC("plus","sm")} Nova visita</button><a class="btn sec" href="#/rota">${IC("route","sm")} Rota do dia</a></div></div>
    ${S.semVisitas?`<div class="msg warn">A agenda ainda não foi ativada no banco. Rode o arquivo <b>supabase-rota-etapa3.sql</b> no SQL Editor do Supabase.</div>`:""}
    ${S.reps.length?`<div class="chips" id="chips"><button class="chip ${AG.rep===""?"on":""}" data-r="">Todas as empresas</button>${S.reps.map(r=>`<button class="chip ${AG.rep===r.id?"on":""}" data-r="${esc(r.id)}">${esc(r.nome)}</button>`).join("")}</div>`:""}
    <div class="agenda"><div class="card" id="cal" style="margin:0"></div><div class="card" id="dia" style="margin:0"></div></div>`;
  const vis=()=>S.visitas.filter(x=>!AG.rep||(x.representadas||[]).includes(AG.rep));
  const desenhaCal=()=>{
    const[Y,M]=AG.mes.split("-").map(Number);
    const dow=(new Date(Y,M-1,1).getDay()+6)%7,ndias=new Date(Y,M,0).getDate(),celulas=Math.ceil((dow+ndias)/7)*7;
    const conta={};vis().filter(x=>x.status!=="cancelada").forEach(x=>{conta[x.data]=(conta[x.data]||0)+1;});
    let html="";
    for(let i=0;i<celulas;i++){
      const d=new Date(Y,M-1,1-dow+i),iso=isoLocal(d),fora=d.getMonth()!==M-1;
      html+=`<button type="button" class="cald ${fora?"fora":""} ${iso===hoje?"hoje":""} ${iso===AG.dia?"sel":""}" data-d="${iso}" aria-label="${esc(rotuloData(iso))}">${d.getDate()}${conta[iso]?`<i>${conta[iso]}</i>`:""}</button>`;
    }
    v.querySelector("#cal").innerHTML=`<div class="calh"><button class="iconbtn" id="calprev" aria-label="Mês anterior">${IC("chevron-left")}</button><b>${esc(new Date(Y,M-1,1).toLocaleDateString("pt-BR",{month:"long",year:"numeric"}))}</b><button class="iconbtn" id="calnext" aria-label="Próximo mês">${IC("chevron-right")}</button></div>
      <div class="calg">${["seg","ter","qua","qui","sex","sáb","dom"].map(s=>`<div class="calw">${s}</div>`).join("")}${html}</div>
      <div class="actbar" style="margin-top:12px"><button class="btn sec sm" id="calhoje">Ir para hoje</button></div>`;
    const mover=n=>{const d=new Date(Y,M-1+n,1);AG.mes=isoLocal(d).slice(0,7);desenhaCal();};
    v.querySelector("#calprev").onclick=()=>mover(-1);v.querySelector("#calnext").onclick=()=>mover(1);
    v.querySelector("#calhoje").onclick=()=>{AG.dia=hoje;AG.mes=hoje.slice(0,7);AG.aba="dia";desenhaCal();desenhaDia();};
    v.querySelectorAll(".cald").forEach(b=>b.onclick=()=>{AG.dia=b.dataset.d;AG.aba="dia";if(AG.dia.slice(0,7)!==AG.mes)AG.mes=AG.dia.slice(0,7);desenhaCal();desenhaDia();});
  };
  const desenhaDia=()=>{
    const abas=[["dia","Dia"],["proximas","Próximas"],["feitas","Realizadas"]];
    let corpo="";
    if(AG.aba==="dia"){
      const doDia=vis().filter(x=>x.data===AG.dia).sort((a,b)=>chaveVis(a).localeCompare(chaveVis(b)));
      corpo=`<div class="sec-h" style="margin:0 0 10px"><h2 class="cap1" style="margin:0">${esc(new Date(AG.dia+"T12:00:00").toLocaleDateString("pt-BR",{weekday:"long",day:"2-digit",month:"long"}))}</h2><a class="btn sec sm" href="#/rota" id="rd">${IC("route","sm")} Rota deste dia</a></div>
        ${doDia.length?`<div class="list">${doDia.map(x=>linhaVisita(x,{status:1})).join("")}</div>`:`<div class="empty"><p>Nenhuma visita neste dia.</p><button class="btn primary" id="nvd">Agendar para este dia</button></div>`}`;
    }else if(AG.aba==="proximas"){
      const lista=vis().filter(x=>x.status==="agendada"&&x.data>=hoje).sort((a,b)=>chaveVis(a).localeCompare(chaveVis(b))).slice(0,80);
      const grupos=[];lista.forEach(x=>{const g=grupos[grupos.length-1];if(g&&g.d===x.data)g.l.push(x);else grupos.push({d:x.data,l:[x]});});
      corpo=lista.length?grupos.map(g=>`<div class="sec-h" style="margin:14px 0 8px"><h2 style="margin:0;font-size:15px">${esc(rotuloData(g.d))} <span style="color:var(--n-500);font-weight:500">· ${esc(dataCurta(g.d))}</span></h2></div><div class="list">${g.l.map(x=>linhaVisita(x)).join("")}</div>`).join(""):`<div class="empty"><p>Nenhuma visita agendada daqui para frente.</p><button class="btn primary" id="nvd">Agendar visita</button></div>`;
      const atr=vis().filter(x=>x.status==="agendada"&&x.data<hoje).sort((a,b)=>chaveVis(a).localeCompare(chaveVis(b)));
      if(atr.length)corpo=`<div class="msg warn" style="margin-bottom:6px">${atr.length} visita${atr.length>1?"s":""} atrasada${atr.length>1?"s":""} (data passada, ainda agendada):</div><div class="list" style="margin-bottom:12px">${atr.map(x=>linhaVisita(x,{data:1})).join("")}</div>`+corpo;
    }else{
      const lista=vis().filter(x=>x.status==="realizada").sort((a,b)=>String(b.realizada_em||b.data).localeCompare(String(a.realizada_em||a.data))).slice(0,80);
      corpo=lista.length?`<div class="list">${lista.map(x=>linhaVisita(x,{data:1,resultado:1})).join("")}</div>`:`<div class="empty"><p>Ainda não há visitas realizadas.</p></div>`;
    }
    v.querySelector("#dia").innerHTML=`<div class="tabs">${abas.map(([k,t])=>`<button class="chip ${AG.aba===k?"on":""}" data-a="${k}">${t}</button>`).join("")}</div>${corpo}`;
    v.querySelectorAll("#dia [data-a]").forEach(b=>b.onclick=()=>{AG.aba=b.dataset.a;desenhaDia();});
    v.querySelector("#nvd")&&(v.querySelector("#nvd").onclick=()=>formVisita(null,null));
    v.querySelector("#rd")&&(v.querySelector("#rd").onclick=()=>{R.data=AG.dia;R.desm=new Set();R.extras=[];R.res=null;});
    ligaVisitas(v.querySelector("#dia"));
  };
  v.querySelector("#nv").onclick=()=>formVisita(null,null);
  v.querySelectorAll("#chips .chip").forEach(b=>b.onclick=()=>{AG.rep=b.dataset.r;v.querySelectorAll("#chips .chip").forEach(x=>x.classList.toggle("on",x===b));desenhaCal();desenhaDia();});
  desenhaCal();desenhaDia();
}

/* ===================== rota do dia (a partir da agenda) ===================== */
let R={data:null,inicio:"08:00",voltar:true,desm:new Set(),extras:[],res:null,calculando:false};
function resumoSaida(){return {endereco:[S.perfil.casa_endereco,S.perfil.casa_numero].filter(Boolean).join(", "),lat:S.perfil.casa_lat,lng:S.perfil.casa_lng};}

async function calcularRota(){
  const casa=resumoSaida();
  const itens=[];
  for(const x of S.visitas.filter(x=>x.data===R.data&&x.status==="agendada"&&!R.desm.has(x.id))){
    const c=cliPorId(x.cliente_id);if(c&&c.lat!=null)itens.push({visita:x,cliente:c});
  }
  let criadas=0;
  for(const cid of R.extras){   // clientes adicionados ao dia viram visitas agendadas
    const c=cliPorId(cid);if(!c||c.lat==null)continue;
    const ja=S.visitas.find(x=>x.cliente_id===cid&&x.data===R.data&&x.status==="agendada");
    if(ja){if(!itens.some(i=>i.visita.id===ja.id))itens.push({visita:ja,cliente:c});continue;}
    const nv=await gravaVisita(null,{cliente_id:cid,data:R.data,representadas:c.representadas||[]});
    itens.push({visita:nv,cliente:c});criadas++;
  }
  R.extras=[];
  if(!itens.length)throw new Error("vazio");
  if(itens.length>25)throw new Error("muitas");
  const pts=[{lat:casa.lat,lng:casa.lng},...itens.map(i=>({lat:i.cliente.lat,lng:i.cliente.lng}))];
  const M=await matriz(pts);
  const ord=melhorOrdem(M.dur,itens.length,R.voltar);
  const padrao=S.perfil.visita_padrao_min||45;
  let t=horaMin(R.inicio),ant=0,km=0,seg=0,visitas=0;const paradas=[];
  ord.forEach((ix,k)=>{
    const it=itens[ix-1];
    km+=M.dist[ant][ix]/1000;seg+=M.dur[ant][ix];t+=M.dur[ant][ix]/60;
    const dur=it.visita.duracao_min||it.cliente.tempo_visita_min||padrao;
    paradas.push({visita_id:it.visita.id,cliente_id:it.cliente.id,ordem:k+1,chegada:Math.round(t),dur,lat:it.cliente.lat,lng:it.cliente.lng});
    t+=dur;visitas+=dur;ant=ix;
  });
  let retorno=null;
  if(R.voltar&&ord.length){km+=M.dist[ant][0]/1000;seg+=M.dur[ant][0];t+=M.dur[ant][0]/60;retorno=Math.round(t);}
  let geometria=null;
  if(M.tipo==="ruas")geometria=await tracado([0,...ord,...(R.voltar?[0]:[])].map(i=>pts[i]),M.fonte);
  R.res={paradas,km,minDirigindo:seg/60,minVisitas:visitas,retorno,saida:Math.round(horaMin(R.inicio)),calculo:M.tipo,motivo:M.motivo||"",geometria,voltar:R.voltar,data:R.data,casa,criadas};
}

function telaRota(v){
  if(!R.data)R.data=hojeISO();
  const casaOk=S.perfil.casa_lat!=null;
  v.innerHTML=`<div class="ph"><div><p class="eyebrow">Rota</p><h1>Rota do dia</h1></div><div class="actbar"><a class="btn sec" href="#/agenda">${IC("calendar-days","sm")} Ver agenda</a></div></div>
    ${casaOk?"":`<div class="msg warn row between"><span>Defina o endereço da sua casa para calcular a rota.</span><a class="btn sec sm" href="#/casa">Definir</a></div>`}
    <div class="rotagrid"><div id="rctl"></div><div id="res"></div></div>`;
  desenhaCtl(v);
  if(R.res)mostraResultado(v);
}

function desenhaCtl(v){
  const casaOk=S.perfil.casa_lat!=null;
  const box=v.querySelector("#rctl");
  const vs=S.visitas.filter(x=>x.data===R.data&&x.status==="agendada").sort((a,b)=>chaveVis(a).localeCompare(chaveVis(b)));
  const feitas=S.visitas.filter(x=>x.data===R.data&&x.status==="realizada").length;
  const jaNoDia=new Set(vs.map(x=>x.cliente_id));
  const linhaV=x=>{
    const c=cliPorId(x.cliente_id),ok=c&&c.lat!=null;
    const info=[hhmm(x.hora),c&&c.cidade,ok?"":"sem localização",(x.representadas||[]).map(repNome).filter(Boolean).join(", ")].filter(Boolean).join(" · ");
    return `<label class="pick ${ok?"":"dis"}"><input type="checkbox" data-v="${esc(x.id)}" ${ok&&!R.desm.has(x.id)?"checked":""} ${ok?"":"disabled"}><div class="grow"><div style="font-weight:600;color:var(--navy-900)">${esc(c?nomeCli(c):"Cliente removido")}</div><div style="font-size:13px;color:var(--n-500)">${esc(info)}</div></div></label>`;
  };
  const linhaE=id=>{const c=cliPorId(id);return c?`<label class="pick"><input type="checkbox" data-e="${esc(id)}" checked><div class="grow"><div style="font-weight:600;color:var(--navy-900)">${esc(nomeCli(c))}</div><div style="font-size:13px;color:var(--n-500)">${esc(c.cidade||"")} · será adicionado à agenda deste dia</div></div></label>`:"";};
  box.innerHTML=`<div class="card"><h2>Dia e saída</h2>
      <div class="grid2"><div class="f"><label for="r_data">Data</label><input id="r_data" type="date" value="${esc(R.data)}"></div><div class="f"><label for="r_ini">Hora de saída</label><input id="r_ini" type="time" value="${esc(R.inicio)}"></div></div>
      <label class="chk"><input type="checkbox" id="r_volta" ${R.voltar?"checked":""}> Voltar para casa no fim</label>
      ${casaOk?`<p style="margin:6px 0 0;font-size:13px">Saída: ${esc(resumoSaida().endereco)} · ${esc(S.perfil.casa_cidade||"")} · <a href="#/casa">alterar</a></p>`:""}</div>
    <div class="card"><div class="sec-h" style="margin-top:0"><h2 class="cap1" style="margin:0">Visitas de ${esc(rotuloData(R.data).toLowerCase())}</h2><button class="btn sec sm" id="nvr">${IC("plus","sm")} Nova visita</button></div>
      ${vs.length||R.extras.length?`<div style="border:1px solid var(--n-200);border-radius:16px;overflow:hidden">${vs.map(linhaV).join("")}${R.extras.map(linhaE).join("")}</div>`:`<p style="margin:0">Nenhuma visita agendada neste dia. Agende pela agenda ou adicione clientes logo abaixo.</p>`}
      ${feitas?`<p style="margin:10px 0 0;font-size:13px">${feitas} visita${feitas>1?"s":""} deste dia já realizada${feitas>1?"s":""}.</p>`:""}</div>
    <div class="card"><h2>Adicionar clientes a este dia</h2><div class="f" style="margin:0"><input id="rb" placeholder="Buscar cliente por nome ou cidade" autocomplete="off" aria-label="Buscar cliente"><div id="rbl" class="pickbox" hidden></div></div></div>
    <button class="btn primary block" id="calc" style="height:54px" ${casaOk?"":"disabled"}>Calcular melhor rota</button>`;
  const q=s=>box.querySelector(s);
  q("#r_data").onchange=e=>{R.data=e.target.value||hojeISO();R.desm=new Set();R.extras=[];R.res=null;v.querySelector("#res").innerHTML="";desenhaCtl(v);};
  q("#r_ini").onchange=e=>{R.inicio=e.target.value||"08:00";};
  q("#r_volta").onchange=e=>{R.voltar=e.target.checked;};
  q("#nvr").onclick=()=>{AG.dia=R.data;formVisita(null,null);};
  box.querySelectorAll("[data-v]").forEach(i=>i.onchange=()=>{i.checked?R.desm.delete(i.dataset.v):R.desm.add(i.dataset.v);});
  box.querySelectorAll("[data-e]").forEach(i=>i.onchange=()=>{if(!i.checked){R.extras=R.extras.filter(id=>id!==i.dataset.e);desenhaCtl(v);}});
  const rb=q("#rb"),rbl=q("#rbl");
  rb.oninput=()=>{
    const t=semAcento(rb.value).trim();if(!t){rbl.hidden=true;return;}
    const res=S.clientes.filter(c=>c.ativo&&!jaNoDia.has(c.id)&&!R.extras.includes(c.id)).filter(c=>t.split(/\s+/).every(w=>semAcento([c.razao,c.fantasia,c.cidade].join(" ")).includes(w))).slice(0,8);
    rbl.innerHTML=res.length?res.map(c=>`<button type="button" data-p="${esc(c.id)}" ${c.lat==null?"disabled":""}>${esc(nomeCli(c))}<small>${esc([c.cidade,c.uf].filter(Boolean).join("/"))}${c.lat==null?" · sem localização":""}</small></button>`).join(""):`<button type="button" disabled>Nenhum cliente encontrado</button>`;
    rbl.hidden=false;
    rbl.querySelectorAll("[data-p]").forEach(b=>b.onclick=()=>{R.extras.push(b.dataset.p);desenhaCtl(v);});
  };
  q("#calc").onclick=async()=>{
    const b=q("#calc");R.calculando=true;b.disabled=true;b.textContent="Calculando…";
    try{await calcularRota();desenhaCtl(v);await mostraResultado(v);if(R.res&&R.res.criadas)toast(R.res.criadas+" visita(s) adicionada(s) à agenda.");v.querySelector("#res").scrollIntoView({behavior:"smooth"});}
    catch(e){toast(e.message==="vazio"?"Marque pelo menos uma visita com localização.":e.message==="muitas"?"Escolha no máximo 25 visitas por rota.":erroBanco(e));}
    finally{R.calculando=false;const bb=v.querySelector("#calc");if(bb){bb.disabled=!casaOk;bb.textContent="Calcular melhor rota";}}
  };
}

async function mostraResultado(v){
  const res=R.res,box=v.querySelector("#res");if(!res||!box)return;
  const vis=res.paradas.map(p=>S.visitas.find(x=>x.id===p.visita_id));
  const nomes=res.paradas.map(p=>cliPorId(p.cliente_id));
  const trechos=[];
  {const pts=res.paradas.map(p=>({lat:p.lat,lng:p.lng}));if(res.voltar&&res.casa&&res.casa.lat!=null)pts.push({lat:res.casa.lat,lng:res.casa.lng});
   let origem={lat:res.casa.lat,lng:res.casa.lng};
   for(let i=0;i<pts.length;i+=10){const bl=pts.slice(i,i+10),dest=bl[bl.length-1],way=bl.slice(0,-1);
     trechos.push({url:`https://www.google.com/maps/dir/?api=1&origin=${origem.lat},${origem.lng}&destination=${dest.lat},${dest.lng}${way.length?"&waypoints="+encodeURIComponent(way.map(w=>w.lat+","+w.lng).join("|")):""}&travelmode=driving`});origem=dest;}}
  box.innerHTML=`<div class="eyebrow">Sua rota</div><h2 style="font-size:20px;margin-bottom:12px">${esc(fmtDiaSemana(res.data))} · ${res.paradas.length} visita${res.paradas.length>1?"s":""}</h2>
    ${res.calculo==="estimativa"?`<div class="msg warn">O serviço de rotas pelas ruas não respondeu agora, então mostramos uma estimativa pela distância em linha reta. Tente calcular de novo em instantes.</div>`:""}
    <div class="kpis4"><div class="kpi"><b>${esc(fmtKm(res.km))}</b><span>Distância total</span></div><div class="kpi"><b>${esc(fmtDur(res.minDirigindo))}</b><span>Dirigindo</span></div>
      <div class="kpi"><b>${esc(fmtDur(res.minVisitas))}</b><span>Em visitas</span></div><div class="kpi"><b>${res.retorno!=null?esc(minHora(res.retorno)):"—"}</b><span>${res.voltar?"Volta prevista":"Saída "+esc(minHora(res.saida))}</span></div></div>
    <div id="rmapa" class="mapbox"></div>
    <div class="list" id="rparadas">${res.paradas.map((p,i)=>{const c=nomes[i],x=vis[i],feita=x&&x.status==="realizada";return `<div class="stop ${feita?"feito":""}"><span class="num">${p.ordem}</span><div class="grow"><div class="t">${esc(c?nomeCli(c):"Cliente removido")}</div>
      <div class="d">Chega ${esc(minHora(p.chegada))} · fica ${esc(fmtDur(p.dur))}${c?"<br>"+esc(enderecoLinha(c)):""}</div>
      <div class="acts"><a class="btn sec sm" target="_blank" rel="noopener" href="${esc(lnkWaze(p))}">Waze</a><a class="btn sec sm" target="_blank" rel="noopener" href="${esc(lnkMaps(p))}">Google Maps</a><button class="btn sec sm" data-det="${i}">Detalhes</button>
      <label class="chk" style="min-height:40px"><input type="checkbox" data-f="${i}" ${feita?"checked":""}> Visitado</label></div></div></div>`;}).join("")}</div>
    <div class="actbar" style="margin-top:14px">${trechos.map((t,i)=>`<a class="btn sec" target="_blank" rel="noopener" href="${esc(t.url)}">${IC("route","sm")} ${trechos.length>1?"Google Maps — trecho "+(i+1):"Abrir toda a rota no Google Maps"}</a>`).join("")}
      <button class="btn primary" id="aplica">${IC("calendar-days","sm")} Aplicar horários na agenda</button></div>`;
  box.querySelectorAll("[data-det]").forEach(b=>b.onclick=()=>abreVisita(res.paradas[+b.dataset.det].visita_id));
  box.querySelectorAll("[data-f]").forEach(i=>i.onchange=async()=>{
    const p=res.paradas[+i.dataset.f],x=S.visitas.find(z=>z.id===p.visita_id);if(!x)return;
    try{await gravaVisita(x.id,i.checked?{status:"realizada",resultado:x.resultado||RESULTADOS[0],realizada_em:new Date().toISOString()}:{status:"agendada",realizada_em:null});mostraResultado(v);}
    catch(e){toast(erroBanco(e));i.checked=!i.checked;}
  });
  box.querySelector("#aplica").onclick=async()=>{
    const b=box.querySelector("#aplica");b.disabled=true;b.textContent="Aplicando…";
    try{for(const p of res.paradas)await gravaVisita(p.visita_id,{hora:minHora(p.chegada),ordem:p.ordem});toast("Horários e ordem aplicados na agenda.");}
    catch(e){toast(erroBanco(e));}
    b.disabled=false;b.innerHTML=`${IC("calendar-days","sm")} Aplicar horários na agenda`;
  };
  // mapa da rota
  if(!(await carregaLeaflet())){box.querySelector("#rmapa").innerHTML='<div class="msg err" style="margin:14px">Não foi possível carregar o mapa.</div>';return;}
  const m=novoMapa(box.querySelector("#rmapa"));const ll=[];
  if(res.casa&&res.casa.lat!=null){L.marker([res.casa.lat,res.casa.lng],{icon:pino("C","#001030")}).addTo(m).bindPopup("Saída");ll.push([res.casa.lat,res.casa.lng]);}
  res.paradas.forEach((p,i)=>{const c=nomes[i],x=vis[i];L.marker([p.lat,p.lng],{icon:pino(p.ordem,x&&x.status==="realizada"?"#8a97a8":"#008048")}).addTo(m).bindPopup(esc(c?nomeCli(c):"Parada "+p.ordem));ll.push([p.lat,p.lng]);});
  if(res.geometria)L.geoJSON(res.geometria,{style:{color:"#0090f8",weight:4,opacity:.85}}).addTo(m);
  else if(ll.length>1){const linha=res.voltar&&res.casa&&res.casa.lat!=null?[...ll,ll[0]]:ll;L.polyline(linha,{color:"#0090f8",weight:3,opacity:.7,dashArray:"6 8"}).addTo(m);}
  if(ll.length)m.fitBounds(L.latLngBounds(ll).pad(0.2),{maxZoom:15});
  setTimeout(()=>m.invalidateSize(),200);
}

/* ===================== vendas e comissão ===================== */
// valor da venda: só dos produtos (sem frete e instalação). Guardado por empresa em visita.vendas = {"<id da representada>": valor}
function parseMoney(s){
  const orig=String(s==null?"":s).trim();s=orig.replace(/[^\d.,-]/g,"");
  if(!s)return orig?NaN:null;   // campo vazio = sem venda; texto sem número = valor inválido
  if(s.includes(","))s=s.replace(/\./g,"").replace(",",".");
  else if(/^\d{1,3}(\.\d{3})+$/.test(s))s=s.replace(/\./g,"");   // "1.234" = mil duzentos e trinta e quatro
  const n=parseFloat(s);return isFinite(n)&&n>=0?Math.round(n*100)/100:NaN;
}
const money=n=>(+n||0).toLocaleString("pt-BR",{minimumFractionDigits:2,maximumFractionDigits:2});
const comRep=id=>{const r=S.reps.find(x=>x.id===id);return r&&r.comissao!=null?+r.comissao:null;};
const temVenda=x=>Object.values(x.vendas||{}).some(v=>+v>0);
function textoVendas(x){
  return Object.entries(x.vendas||{}).filter(([,v])=>+v>0).map(([k,v])=>(k==="_"?"":repNome(k)+": ")+"R$ "+money(v)).join(" · ");
}

/* ===================== relatórios ===================== */
const REL={per:"mes",de:"",ate:"",rep:"",st:"realizada",aba:"resumo",csv:null};
const MESES=["janeiro","fevereiro","março","abril","maio","junho","julho","agosto","setembro","outubro","novembro","dezembro"];
const segundaDe=iso=>{const d=new Date(iso+"T12:00:00");return somaDias(iso,-((d.getDay()+6)%7));};
function periodoRel(){
  const hoje=hojeISO(),[Y,M]=hoje.split("-").map(Number);
  const fimMes=(y,m)=>isoLocal(new Date(y,m,0));
  switch(REL.per){
    case"semana":{const s=segundaDe(hoje);return[s,somaDias(s,6),"Esta semana"];}
    case"semana_ant":{const s=somaDias(segundaDe(hoje),-7);return[s,somaDias(s,6),"Semana passada"];}
    case"mes":return[`${Y}-${String(M).padStart(2,"0")}-01`,fimMes(Y,M),"Este mês"];
    case"mes_ant":{const d=new Date(Y,M-2,1);return[isoLocal(d),fimMes(d.getFullYear(),d.getMonth()+1),"Mês passado"];}
    case"30":return[somaDias(hoje,-29),hoje,"Últimos 30 dias"];
    case"90":return[somaDias(hoje,-89),hoje,"Últimos 90 dias"];
    case"ano":return[`${Y}-01-01`,`${Y}-12-31`,"Este ano"];
    case"tudo":{const ds=S.visitas.map(x=>x.data).sort();return[ds[0]||hoje,ds[ds.length-1]||hoje,"Todo o período"];}
    default:{const de=REL.de||hoje,ate=REL.ate||hoje;return[de<=ate?de:ate,de<=ate?ate:de,"Período escolhido"];}
  }
}
const rotMes=k=>{const[a,m]=k.split("-");return MESES[+m-1].slice(0,3)+"/"+a.slice(2);};
const nomeRepVis=x=>(x.representadas||[]).map(repNome).filter(Boolean);
const eh=(x,s)=>x.status===s;
const pedido=x=>x.status==="realizada"&&x.resultado==="Pedido fechado";

function dadosRel(){
  const[de,ate,rotulo]=periodoRel();
  const base=S.visitas.filter(x=>x.data>=de&&x.data<=ate&&(!REL.rep||(x.representadas||[]).includes(REL.rep)));
  const vis=REL.st==="todas"?base:base.filter(x=>x.status===REL.st);
  return{de,ate,rotulo,base,vis};
}
const distintos=l=>new Set(l.map(x=>x.cliente_id)).size;
function resumoDe(l){
  const r=l.filter(x=>eh(x,"realizada")),c=l.filter(x=>eh(x,"cancelada")),a=l.filter(x=>eh(x,"agendada")),p=r.filter(pedido);
  return{total:l.length,real:r.length,canc:c.length,agend:a.length,pedidos:p.length,neg:r.filter(x=>x.resultado==="Pedido em negociação").length,clientes:distintos(r),min:r.reduce((s,x)=>s+(x.duracao_min||0),0)};
}
// soma das vendas e comissão estimada (valor × % da empresa). soRep = só uma empresa; sem % cadastrado = sem comissão calculada
function vendasDe(l,soRep){
  let valor=0,com=0,semCom=false,n=0;
  l.forEach(x=>{
    if(x.status!=="realizada")return;
    Object.entries(x.vendas||{}).forEach(([k,v])=>{
      if(soRep&&k!==soRep)return;if(REL.rep&&k!==REL.rep)return;
      const val=+v||0;if(val<=0)return;
      valor+=val;n++;
      const c=comRep(k);if(c==null)semCom=true;else com+=val*c/100;
    });
  });
  return{valor,com,semCom,n};
}
const pct=(a,b)=>b?Math.round(a/b*100)+"%":"—";

function barras(itens,max){
  const m=max||Math.max(1,...itens.map(i=>i[1]));
  return `<div class="bars">${itens.map(([rot,val,extra])=>`<div class="bar"><span class="bl">${esc(rot)}</span><span class="bt"><i style="width:${Math.round(val/m*100)}%"></i></span><span class="bv">${extra!=null?esc(extra):val}</span></div>`).join("")}</div>`;
}
function tabelaRel(cols,linhas,nome){
  REL.csv={nome,cols,linhas};
  return `<div class="tblwrap"><table><thead><tr>${cols.map(c=>`<th>${esc(c)}</th>`).join("")}</tr></thead><tbody>${linhas.length?linhas.map(l=>`<tr>${l.map(c=>`<td>${esc(c)}</td>`).join("")}</tr>`).join(""):`<tr><td colspan="${cols.length}" style="color:var(--n-500)">Nenhuma visita neste período.</td></tr>`}</tbody></table></div>`;
}

function telaRelatorios(v){
  const d=dadosRel();
  const ABAS=[["resumo","Resumo"],["empresa","Por empresa"],["mes","Por mês"],["semana","Por semana"],["cliente","Por cliente"],["lista","Visitas (lista)"]];
  const opt=(val,rot)=>`<option value="${val}" ${REL.per===val?"selected":""}>${rot}</option>`;
  v.innerHTML=`<div class="ph noprint"><div><p class="eyebrow">Relatórios</p><h1>Relatórios de visitas</h1></div><div class="actbar"><button class="btn sec" id="rcsv">${IC("download","sm")} Exportar planilha</button><button class="btn sec" id="rimp">${IC("printer","sm")} Imprimir / PDF</button></div></div>
    ${S.semVisitas?`<div class="msg warn">A agenda ainda não foi ativada no banco. Rode o arquivo <b>supabase-rota-etapa3.sql</b>.</div>`:""}
    <div class="card noprint"><div class="relfil">
      <div class="f"><label for="rf_per">Período</label><select id="rf_per">${opt("semana","Esta semana")}${opt("semana_ant","Semana passada")}${opt("mes","Este mês")}${opt("mes_ant","Mês passado")}${opt("30","Últimos 30 dias")}${opt("90","Últimos 90 dias")}${opt("ano","Este ano")}${opt("tudo","Todo o período")}${opt("custom","Escolher datas…")}</select></div>
      <div class="f" id="rf_dts" ${REL.per==="custom"?"":"hidden"}><label>De / até</label><div class="row" style="flex-wrap:nowrap"><input type="date" id="rf_de" value="${esc(REL.de||d.de)}"><input type="date" id="rf_ate" value="${esc(REL.ate||d.ate)}"></div></div>
      <div class="f"><label for="rf_rep">Empresa representada</label><select id="rf_rep"><option value="">Todas as empresas</option>${S.reps.map(r=>`<option value="${esc(r.id)}" ${REL.rep===r.id?"selected":""}>${esc(r.nome)}</option>`).join("")}</select></div>
      <div class="f"><label for="rf_st">Situação das visitas</label><select id="rf_st"><option value="realizada" ${REL.st==="realizada"?"selected":""}>Somente realizadas</option><option value="todas" ${REL.st==="todas"?"selected":""}>Todas (inclui agendadas e canceladas)</option><option value="agendada" ${REL.st==="agendada"?"selected":""}>Somente agendadas</option><option value="cancelada" ${REL.st==="cancelada"?"selected":""}>Somente canceladas</option></select></div>
    </div></div>
    <h1 class="onlyprint" style="margin-bottom:6px">Banheza Rota · Relatório de visitas</h1>
    <div class="relcab">${esc(d.rotulo)}: ${esc(dataCurta(d.de))}${d.de.slice(0,4)!==d.ate.slice(0,4)?"/"+d.de.slice(0,4):""} a ${esc(dataCurta(d.ate))}/${esc(d.ate.slice(0,4))}${REL.rep?" · "+esc(repNome(REL.rep)):" · todas as empresas"}</div>
    <div class="tabs noprint">${ABAS.map(([k,t])=>`<button class="chip ${REL.aba===k?"on":""}" data-a="${k}">${t}</button>`).join("")}</div>
    <div id="relcorpo"></div>`;
  const q=s=>v.querySelector(s);
  const redesenha=()=>telaRelatorios(v);
  q("#rf_per").onchange=e=>{REL.per=e.target.value;redesenha();};
  q("#rf_de")&&(q("#rf_de").onchange=e=>{REL.de=e.target.value;redesenha();});
  q("#rf_ate")&&(q("#rf_ate").onchange=e=>{REL.ate=e.target.value;redesenha();});
  q("#rf_rep").onchange=e=>{REL.rep=e.target.value;redesenha();};
  q("#rf_st").onchange=e=>{REL.st=e.target.value;redesenha();};
  v.querySelectorAll(".tabs [data-a]").forEach(b=>b.onclick=()=>{REL.aba=b.dataset.a;redesenha();});
  q("#rimp").onclick=()=>window.print();
  q("#rcsv").onclick=()=>exportaRel();
  corpoRel(q("#relcorpo"),d);
}

function corpoRel(box,d){
  const{vis,base}=d,R_=resumoDe(vis);
  let html="";
  const aviso=vd=>vd.semCom?`<div class="msg warn" style="margin-top:12px">Há vendas de empresas sem comissão cadastrada, que não entram na comissão estimada. Defina o percentual em <a href="#/representadas">Representadas</a>.</div>`:"";
  if(REL.aba==="resumo"){
    const todas=resumoDe(base),vd=vendasDe(vis);
    const porRes={};vis.filter(x=>eh(x,"realizada")).forEach(x=>{const k=x.resultado||"Sem resultado";porRes[k]=(porRes[k]||0)+1;});
    const meses={};vis.forEach(x=>{const k=x.data.slice(0,7);meses[k]=(meses[k]||0)+1;});
    const ordM=Object.keys(meses).sort();
    const porRep={};vis.forEach(x=>{const n=nomeRepVis(x);(n.length?n:["Sem empresa"]).forEach(k=>{porRep[k]=(porRep[k]||0)+1;});});
    const vendasRep=S.reps.map(r=>[r.nome,vendasDe(vis,r.id)]).filter(([,s])=>s.valor>0).sort((a,b)=>b[1].valor-a[1].valor);
    html=`<div class="kpis4"><div class="kpi"><b>${REL.st==="realizada"?R_.real:R_.total}</b><span>${REL.st==="realizada"?"Visitas realizadas":"Visitas no período"}</span></div><div class="kpi"><b>${R_.clientes}</b><span>Clientes diferentes visitados</span></div><div class="kpi"><b>${R_.pedidos}</b><span>Pedidos fechados</span></div><div class="kpi"><b>${pct(R_.pedidos,R_.real)}</b><span>Pedidos por visita realizada</span></div></div>
      <div class="kpis4"><div class="kpi"><b>R$ ${money(vd.valor)}</b><span>Vendas no período (sem frete e instalação)</span></div><div class="kpi"><b>R$ ${money(vd.com)}</b><span>Comissão estimada</span></div><div class="kpi"><b>${vd.n}</b><span>Vendas lançadas</span></div><div class="kpi"><b>${vd.n?"R$ "+money(vd.valor/vd.n):"—"}</b><span>Venda média</span></div></div>
      ${aviso(vd)}
      <div class="kpis4" style="margin-top:16px"><div class="kpi"><b>${todas.real}</b><span>Realizadas (todas as empresas do filtro)</span></div><div class="kpi"><b>${todas.agend}</b><span>Ainda agendadas</span></div><div class="kpi"><b>${todas.canc}</b><span>Canceladas</span></div><div class="kpi"><b>${pct(todas.real,todas.real+todas.canc)}</b><span>Realizadas entre realizadas + canceladas</span></div></div>
      <div class="dash">
        <section class="card"><h2>Resultado das visitas realizadas</h2>${Object.keys(porRes).length?barras(Object.entries(porRes).sort((a,b)=>b[1]-a[1])):`<p style="margin:0">Nenhuma visita realizada no período.</p>`}</section>
        <section class="card"><h2>Vendas por empresa (R$)</h2>${vendasRep.length?barras(vendasRep.map(([n,s])=>[n,s.valor,"R$ "+money(s.valor)])):`<p style="margin:0">Nenhuma venda lançada no período. O valor é informado ao concluir a visita (opcional).</p>`}</section>
        <section class="card"><h2>Visitas por empresa</h2>${Object.keys(porRep).length?barras(Object.entries(porRep).sort((a,b)=>b[1]-a[1])):`<p style="margin:0">Sem dados no período.</p>`}<p class="lead" style="margin:10px 0 0;font-size:12px">Uma visita em nome de duas empresas conta nas duas linhas.</p></section>
        ${ordM.length>1?`<section class="card"><h2>Visitas por mês</h2>${barras(ordM.map(k=>[rotMes(k),meses[k]]))}</section>`:""}
      </div>`;
    REL.csv=null;
  }else if(REL.aba==="empresa"){
    const linhas=S.reps.map(r=>[r.nome,vis.filter(x=>(x.representadas||[]).includes(r.id)),r.id,r.comissao]);
    const sem=vis.filter(x=>!(x.representadas||[]).length);
    if(sem.length)linhas.push(["Sem empresa",sem,"_",null]);
    let totCom=0,semCom=false;
    const rows=linhas.map(([n,l,id,cm])=>{const s=resumoDe(l),vd=vendasDe(l,id);totCom+=vd.com;if(vd.semCom)semCom=true;
      return[n,s.real,s.pedidos,s.neg,s.agend,s.canc,s.clientes,pct(s.pedidos,s.real),money(vd.valor),cm!=null?String(cm).replace(".",",")+"%":"—",cm!=null?money(vd.com):"—"];}).sort((a,b)=>b[1]-a[1]);
    html=`<section class="card"><h2>Visitas por empresa representada</h2>${barras(rows.map(r=>[r[0],r[1]]))}</section>`
      +tabelaRel(["Empresa","Realizadas","Pedidos fechados","Em negociação","Agendadas","Canceladas","Clientes visitados","Pedidos por visita","Vendas (R$)","Comissão (%)","Comissão estimada (R$)"],rows,"visitas-por-empresa")
      +`<div class="kpis4" style="margin-top:16px"><div class="kpi"><b>R$ ${money(totCom)}</b><span>Comissão estimada (soma das empresas)</span></div></div>`
      +(semCom?`<div class="msg warn">Há vendas de empresas sem comissão cadastrada. Defina o percentual em <a href="#/representadas">Representadas</a>.</div>`:"")
      +`<p class="lead" style="margin-top:10px;font-size:12px">Uma visita em nome de duas empresas aparece nas duas linhas; o total geral do Resumo conta uma vez só. A comissão é uma estimativa: valor vendido × percentual combinado com cada empresa.</p>`;
  }else if(REL.aba==="mes"){
    const g={};vis.forEach(x=>{const k=x.data.slice(0,7);(g[k]=g[k]||[]).push(x);});
    const ks=Object.keys(g).sort();
    const rows=ks.map(k=>{const s=resumoDe(g[k]),vd=vendasDe(g[k]);return[rotMes(k),s.real,s.pedidos,s.agend,s.canc,s.clientes,pct(s.pedidos,s.real),money(vd.valor),money(vd.com)];});
    html=(ks.length?`<section class="card"><h2>Visitas por mês</h2>${barras(ks.map(k=>[rotMes(k),g[k].length]))}</section>`:"")+tabelaRel(["Mês","Realizadas","Pedidos fechados","Agendadas","Canceladas","Clientes visitados","Pedidos por visita","Vendas (R$)","Comissão estimada (R$)"],rows,"visitas-por-mes");
  }else if(REL.aba==="semana"){
    const g={};vis.forEach(x=>{const k=segundaDe(x.data);(g[k]=g[k]||[]).push(x);});
    const ks=Object.keys(g).sort();
    const rows=ks.map(k=>{const s=resumoDe(g[k]),vd=vendasDe(g[k]);return[dataCurta(k)+" a "+dataCurta(somaDias(k,6)),s.real,s.pedidos,s.agend,s.canc,s.clientes,pct(s.pedidos,s.real),money(vd.valor),money(vd.com)];});
    html=(ks.length?`<section class="card"><h2>Visitas por semana</h2>${barras(ks.map(k=>[dataCurta(k)+" a "+dataCurta(somaDias(k,6)),g[k].length]))}</section>`:"")+tabelaRel(["Semana (segunda a domingo)","Realizadas","Pedidos fechados","Agendadas","Canceladas","Clientes visitados","Pedidos por visita","Vendas (R$)","Comissão estimada (R$)"],rows,"visitas-por-semana");
  }else if(REL.aba==="cliente"){
    const g={};vis.forEach(x=>{(g[x.cliente_id]=g[x.cliente_id]||[]).push(x);});
    const rows=Object.entries(g).map(([id,l])=>{const c=cliPorId(id),s=resumoDe(l),vd=vendasDe(l);const ult=l.filter(x=>eh(x,"realizada")).sort((a,b)=>b.data.localeCompare(a.data))[0];
      const reps=[...new Set(l.flatMap(nomeRepVis))].join(", ");
      return[c?nomeCli(c):"Cliente removido",c?[c.cidade,c.uf].filter(Boolean).join("/"):"",reps,s.real,s.pedidos,money(vd.valor),ult?dataCurta(ult.data)+"/"+ult.data.slice(0,4):"—"];}).sort((a,b)=>b[3]-a[3]||a[0].localeCompare(b[0],"pt-BR"));
    const visitados=new Set(Object.keys(g));
    const sem=S.clientes.filter(c=>c.ativo&&!visitados.has(c.id)).sort((a,b)=>nomeCli(a).localeCompare(nomeCli(b),"pt-BR"));
    html=tabelaRel(["Cliente","Cidade","Empresas","Realizadas","Pedidos fechados","Vendas (R$)","Última visita"],rows,"visitas-por-cliente")
      +`<section class="card" style="margin-top:16px"><h2>Clientes sem nenhuma visita neste período (${sem.length})</h2>${sem.length?`<p style="margin:0">${sem.slice(0,60).map(c=>`<a href="#/clientes/${esc(c.id)}">${esc(nomeCli(c))}</a>`).join(" · ")}${sem.length>60?` · e mais ${sem.length-60}…`:""}</p>`:`<p style="margin:0">Todos os clientes tiveram visita no período.</p>`}</section>`;
  }else{
    const l=[...vis].sort((a,b)=>chaveVis(b).localeCompare(chaveVis(a)));
    const rows=l.map(x=>{const c=cliPorId(x.cliente_id);return[dataCurta(x.data)+"/"+x.data.slice(0,4),hhmm(x.hora)||"",c?nomeCli(c):"Cliente removido",nomeRepVis(x).join(", "),STATUS_VIS[x.status]?STATUS_VIS[x.status][1]:x.status,x.resultado||"",textoVendas(x),x.assunto||"",(x.notas||"").replace(/\s+/g," ")];});
    html=tabelaRel(["Data","Hora","Cliente","Empresas","Situação","Resultado","Vendas","Assunto","Anotações"],rows,"visitas-lista");
  }
  box.innerHTML=html;
}

function exportaRel(){
  if(!REL.csv)return toast("Escolha uma aba com tabela (Por empresa, mês, semana, cliente ou Visitas) para exportar.");
  const[de,ate]=periodoRel();
  const cel=c=>{const s=String(c==null?"":c).replace(/"/g,'""');return /[";\n\r]/.test(s)?`"${s}"`:s;};
  const txt=String.fromCharCode(65279)+[REL.csv.cols,...REL.csv.linhas].map(l=>l.map(cel).join(";")).join("\r\n");
  const a=document.createElement("a");a.href=URL.createObjectURL(new Blob([txt],{type:"text/csv;charset=utf-8"}));
  a.download=`rota-${REL.csv.nome}-${de}-a-${ate}.csv`;document.body.appendChild(a);a.click();setTimeout(()=>{a.remove();URL.revokeObjectURL(a.href);},0);
  toast("Planilha gerada.");
}

