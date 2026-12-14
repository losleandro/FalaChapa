let registros = [];
let somAtivo = true;
let codeReader = null;
let controlsCamera = null;
const $ = id => document.getElementById(id);

async function carregarBaseInicial(){
  try{
    const resp = await fetch("dados.json");
    registros = await resp.json();
    atualizarContagem();
  }catch(e){mensagem("Não foi possível carregar a base inicial.","error");}
}
function normalizar(v){return String(v ?? "").trim().toUpperCase();}
function atualizarContagem(){$("count").textContent = `${registros.length} registros carregados`;}
function mensagem(txt,tipo=""){ $("message").textContent=txt; $("message").className="message "+tipo; }
function falar(txt){
  if(!somAtivo || !("speechSynthesis" in window)) return;
  window.speechSynthesis.cancel();
  const u = new SpeechSynthesisUtterance(String(txt));
  u.lang="pt-BR"; u.rate=0.9; window.speechSynthesis.speak(u);
}
function consultar(valor, origem="DIGITAÇÃO"){
  const codigo=normalizar(valor);
  if(!codigo){mensagem("Informe ou leia um código.","error");return;}
  let achado=null, tipoEntrada="";
  // Prioriza correspondência exata, pesquisando nas duas colunas.
  achado=registros.find(r=>normalizar(r.SERIE)===codigo);
  if(achado) tipoEntrada="SÉRIE";
  if(!achado){
    achado=registros.find(r=>normalizar(r.CHAPA)===codigo);
    if(achado) tipoEntrada="CHAPA";
  }
  if(!achado){
    $("tipo").textContent="NÃO ENCONTRADO";
    $("numero").textContent="---";
    $("numero").style.color="#ff5555";
    $("detalhe").textContent=`Código consultado: ${codigo}`;
    mensagem("Código não localizado na base.","error");
    adicionarHistorico(codigo,"Não encontrado");
    return;
  }
  const resultado = tipoEntrada==="SÉRIE" ? achado.CHAPA : achado.SERIE;
  $("tipo").textContent = tipoEntrada==="SÉRIE" ? "SÉRIE IDENTIFICADA · CHAPA" : "CHAPA IDENTIFICADA · SÉRIE";
  $("numero").textContent=resultado || "---";
  $("numero").style.color="#39e75f";
  $("detalhe").textContent=`Código lido: ${codigo}  ·  ${origem}`;
  mensagem("Patrimônio localizado.","success");
  adicionarHistorico(codigo,`${tipoEntrada} → ${resultado}`);
  falar(resultado);
  $("codeInput").value="";
}
function adicionarHistorico(codigo,resultado){
  const li=document.createElement("li");
  li.innerHTML=`<strong>${escapeHtml(codigo)}</strong> — <span>${escapeHtml(resultado)}</span>`;
  const list=$("historyList");
  if(list.querySelector(".empty")) list.innerHTML="";
  list.prepend(li);
  while(list.children.length>8) list.lastElementChild.remove();
}
function escapeHtml(s){return String(s).replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));}
$("searchForm").addEventListener("submit",e=>{e.preventDefault();consultar($("codeInput").value);});
$("soundBtn").addEventListener("click",()=>{
  somAtivo=!somAtivo;
  $("soundBtn").textContent=somAtivo?"🔊 Voz ligada":"🔇 Voz desligada";
});
$("clearHistory").addEventListener("click",()=>{$("historyList").innerHTML='<li class="empty">Nenhuma consulta ainda</li>';});
$("fileInput").addEventListener("change",async e=>{
  const file=e.target.files[0]; if(!file)return;
  try{
    if(file.name.toLowerCase().endsWith(".csv")){
      const text=await file.text();
      const lines=text.replace(/^\uFEFF/,"").split(/\r?\n/).filter(Boolean);
      const sep=lines[0].includes(";")?";":",";
      const headers=lines.shift().split(sep).map(normalizar);
      const si=headers.indexOf("SERIE"), ci=headers.indexOf("CHAPA");
      if(si<0||ci<0) throw new Error("O CSV precisa ter as colunas SERIE e CHAPA.");
      registros=lines.map(l=>{const c=l.split(sep);return {SERIE:c[si]||"",CHAPA:c[ci]||""};});
    }else{
      if(!window.XLSX) throw new Error("Leitor de Excel não carregado. Conecte-se à internet e tente novamente.");
      const data=await file.arrayBuffer();
      const wb=XLSX.read(data,{type:"array",raw:false});
      const ws=wb.Sheets[wb.SheetNames[0]];
      const rows=XLSX.utils.sheet_to_json(ws,{defval:"",raw:false});
      if(!rows.length || !("SERIE" in rows[0]) || !("CHAPA" in rows[0])) throw new Error("A primeira aba precisa conter as colunas SERIE e CHAPA.");
      registros=rows.map(r=>({SERIE:String(r.SERIE).trim(),CHAPA:String(r.CHAPA).trim()}));
    }
    atualizarContagem(); mensagem(`Base atualizada: ${registros.length} registros.`, "success");
    try{localStorage.setItem("patrimonioBase",JSON.stringify(registros));}catch(e){}
  }catch(err){mensagem(err.message,"error");}
  e.target.value="";
});
async function iniciarCamera(){
  if(!window.ZXingBrowser){mensagem("Leitor de câmera não carregado. Abra o app conectado à internet uma vez.","error");return;}
  try{
    $("readerWrap").classList.remove("hidden");
    $("scanBtn").textContent="CÂMERA ATIVA";
    codeReader=new ZXingBrowser.BrowserMultiFormatReader();
    controlsCamera=await codeReader.decodeFromVideoDevice(
      undefined,"reader",(result,error,controls)=>{
        if(result){
          const code=result.getText();
          consultar(code,"CÂMERA");
          pararCamera();
        }
      }
    );
  }catch(e){
    mensagem("Não foi possível abrir a câmera. Verifique a permissão e use HTTPS.","error");
    pararCamera();
  }
}
function pararCamera(){
  try{if(controlsCamera) controlsCamera.stop();}catch(e){}
  controlsCamera=null;
  $("readerWrap").classList.add("hidden");
  $("scanBtn").textContent="▦  LER CÓDIGO DE BARRAS";
}
$("scanBtn").addEventListener("click",iniciarCamera);
$("stopBtn").addEventListener("click",pararCamera);

(async()=>{
  await carregarBaseInicial();
  try{
    const salvo=localStorage.getItem("patrimonioBase");
    if(salvo){registros=JSON.parse(salvo);atualizarContagem();}
  }catch(e){}
  if("serviceWorker" in navigator){
    try{await navigator.serviceWorker.register("sw.js");}catch(e){}
  }
  $("offlineLabel").textContent=navigator.onLine?"Pronto para uso":"Modo offline";
  window.addEventListener("online",()=>{$("offlineLabel").textContent="Conectado";});
  window.addEventListener("offline",()=>{$("offlineLabel").textContent="Modo offline";});
})();