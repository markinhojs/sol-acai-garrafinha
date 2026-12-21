/** Sol Açaí na Garrafinha — backend Apps Script. Planilha ligada abaixo.
 * Implantar: App da Web, executar como eu, acesso qualquer pessoa.
 * Segurança: em Configurações do projeto > Propriedades do script, crie
 * ADMIN_PASSWORD com a senha do monitoramento (nunca no código/site).
 * Palavra-chave do cliente é gravada só como hash SHA-256.
 */
const SPREADSHEET_ID="1q2APybxzIs66uab0QL29ttNMa5zL21TrE5ujazQsZac";
const TZ="America/Fortaleza";
const CONFIRM_MIN=30; // trava anti pedido falso: 30 min p/ confirmar (cliente ou equipe)
const PANEL_ACTIVE_MIN=10; // painel aberto (heartbeat) protege: NÃO cancela aguardando análise
const HOLD_MIN=30; // botão "segurar p/ analisar" prorroga o prazo
const PRAZO_ENTREGA="25 a 40 minutos";
function out(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);}
function doGet(){return out({ok:true,service:"Sol Açaí na Garrafinha"});}
function ss(){return SpreadsheetApp.openById(SPREADSHEET_ID);}
function sh(n){return ss().getSheetByName(n);}
function rows(n){const s=sh(n),l=s.getLastRow();return l<2?[]:s.getRange(2,1,l-1,s.getLastColumn()).getValues();}
function now(){return Utilities.formatDate(new Date(),TZ,"dd/MM/yyyy HH:mm:ss");}
function hash(t){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(t||"").trim().toLowerCase()).map(b=>("0"+(b&255).toString(16)).slice(-2)).join("");}
function config(){const o={};rows("Config").forEach(r=>o[r[0]]=r[1]);return o;}
function stock(){return rows("Estoque").map(r=>({sabor:r[0],qtd:Number(r[1]||0),preco:Number(r[2]||14)}));}
function adminOk(p){const s=PropertiesService.getScriptProperties().getProperty("ADMIN_PASSWORD");return !!s&&String(p||"")===s;}
function discount(q,opts){ // UM desconto só, o maior
  const cands=[["Combo Família",Math.floor(q/3)*3]];
  const hoje=Utilities.formatDate(new Date(),TZ,"yyyy-MM-dd");
  if(hoje<="2026-12-25")cands.push(["Natal 6 por R$72",Math.floor(q/6)*12]);
  if(opts.amigo)cands.push(["Amigo Fiel",3]);
  if(opts.selos>=10)cands.push(["Décima grátis",14]);
  if(opts.cupom)cands.push(["Cupom Amigo Fiel",3]);
  cands.sort((a,b)=>b[1]-a[1]);return{label:cands[0][1]>0?cands[0][0]:"",valor:cands[0][1]};
}
function findCustomer(tel){const r=rows("Clientes");for(let i=0;i<r.length;i++)if(String(r[i][1]).replace(/\D/g,"")===String(tel).replace(/\D/g,""))return{row:i+2,data:r[i]};return null;}
function doPost(e){try{expireStale();const b=JSON.parse(e.postData.contents||"{}");
  const fn={shop:shop,order:order,track:track,recover:recoverOrder,customer:customer,register:register,ouvidoria:ouvidoria,
    receipt:receipt,cancel:cancelOrder,confirm_order:confirmOrder,admin_list:adminList,admin_status:adminStatus,admin_hold:adminHold,admin_stock:adminStock,admin_config:adminConfig,admin_reset_keyword:adminResetKeyword}[b.action];
  if(!fn)return out({ok:false,error:"Ação desconhecida"});
  return out(fn(b));}catch(err){return out({ok:false,error:String(err.message||err)});}}
function fmtDate(d){return Utilities.formatDate(d,TZ,"dd/MM/yyyy HH:mm:ss");}
function fmtISO(d){return Utilities.formatDate(d,TZ,"yyyy-MM-dd'T'HH:mm:ss-03:00");} // prazo com fuso: sem ambiguidade
// dd/MM/yyyy HH:mm:ss é horário de Fortaleza (UTC-3): interpretar como tal.
// Antes era lido no fuso do script (UTC) e o prazo já nascia vencido -> cancelava na hora.
function parseDate(s){if(s instanceof Date)return isNaN(s.getTime())?null:s;const m=String(s||"").match(/(\d{2})\/(\d{2})\/(\d{4}) (\d{2}):(\d{2}):(\d{2})/);if(m)return new Date(Date.UTC(+m[3],+m[2]-1,+m[1],+m[4]+3,+m[5],+m[6]));const d=new Date(s);return s&&!isNaN(d.getTime())?d:null;}
function panelActive(){const t=Number(PropertiesService.getScriptProperties().getProperty("PANEL_LAST_SEEN")||0);return t>0&&(Date.now()-t)<PANEL_ACTIVE_MIN*60000;}
function panelSeen(){PropertiesService.getScriptProperties().setProperty("PANEL_LAST_SEEN",String(Date.now()));}
// Segura os pedidos aguardando: prorroga o prazo p/ nunca vencer durante a análise.
function holdAwaiting(minExtra){ensureReceiptColumns();const r=rows("Pedidos"),s=sh("Pedidos"),minimo=Date.now()+minExtra*60000;let n=0;
 for(let i=0;i<r.length;i++){if(String(r[i][11])==="Pedido solicitado"&&String(r[i][24]||"").indexOf("Aguardando")===0){
   const prazo=parseDate(r[i][25]);
   if(!prazo||prazo.getTime()<minimo){s.getRange(i+2,26).setValue(fmtISO(new Date(minimo)));n++;}
   if(String(r[i][24]).indexOf("análise")<0)s.getRange(i+2,25).setValue("Aguardando análise da equipe (painel aberto)");}}
 return n;}
function expireStale(){const lock=LockService.getScriptLock();if(!lock.tryLock(5000))return;try{ensureReceiptColumns();
 // Painel aberto = José analisando: NÃO cancela nada, só prorroga o prazo.
 if(panelActive()){holdAwaiting(15);return;}
 const r=rows("Pedidos"),agora=new Date();
 for(let i=0;i<r.length;i++){if(String(r[i][11])==="Pedido solicitado"&&String(r[i][24]||"").indexOf("Aguardando")===0){const prazo=parseDate(r[i][25]);if(prazo&&agora>prazo)cancelRow(i,"Sem confirmação rápida (sem resposta)","Pedido cancelado");}}}finally{lock.releaseLock();}}
function adminHold(b){if(!adminOk(b.senha))return{ok:false,error:"Senha incorreta"};panelSeen();
 const r=rows("Pedidos");for(let i=0;i<r.length;i++)if(Number(r[i][0])===Number(b.numero)){
   if(String(r[i][11])!=="Pedido solicitado")return{ok:false,error:"Pedido não está aguardando confirmação"};
   ensureReceiptColumns();const novo=new Date(Date.now()+HOLD_MIN*60000);
   sh("Pedidos").getRange(i+2,25).setValue("Aguardando análise da equipe (segurado)");
   sh("Pedidos").getRange(i+2,26).setValue(fmtISO(novo));
   return{ok:true,numero:Number(b.numero),prazoConfirmacao:fmtISO(novo),seguradoMin:HOLD_MIN};}
 return{ok:false,error:"Pedido não encontrado"};}
function confirmOrder(b){const lock=LockService.getScriptLock();lock.waitLock(20000);try{ensureReceiptColumns();const r=rows("Pedidos");let idx=-1;
 for(let i=0;i<r.length;i++)if(Number(r[i][0])===Number(b.numero))idx=i;if(idx<0)return{ok:false,error:"Pedido não encontrado"};
 if(String(r[idx][3]).replace(/\D/g,"")!==String(b.telefone||"").replace(/\D/g,""))return{ok:false,error:"Telefone não confere com o pedido"};
 const cli=findCustomer(b.telefone);if(cli&&cli.data[2]!==hash(b.palavraChave))return{ok:false,error:"Palavra-chave incorreta"};
 if(/cancelado|voltou/.test(String(r[idx][11])))return{ok:false,error:"Pedido já cancelado por falta de confirmação. Faça um novo pedido."};
 sh("Pedidos").getRange(idx+2,25).setValue("Confirmado pelo cliente "+now());sh("Pedidos").getRange(idx+2,16).setValue(now());
 return{ok:true,numero:Number(b.numero),status:r[idx][11],confirmacao:"Confirmado",prazoEntrega:PRAZO_ENTREGA};}finally{lock.releaseLock();}}
function shop(){const c=config();return{ok:true,aberto:String(c.aberto),taxa:Number(c.taxaEntrega||1),pix:c.pix||"",estoque:stock(),prazoEntrega:PRAZO_ENTREGA,confirmacaoMin:CONFIRM_MIN};}
function register(b){if(findCustomer(b.telefone))return{ok:false,error:"Telefone já cadastrado. Use sua palavra-chave."};
  sh("Clientes").appendRow([b.nome,String(b.telefone),hash(b.palavraChave),0,"",b.indicadoPor||"",now()]);return{ok:true};}
function customer(b){const c=findCustomer(b.telefone);if(!c)return{ok:false,error:"Cadastro não encontrado"};
  if(c.data[2]!==hash(b.palavraChave))return{ok:false,error:"Palavra-chave incorreta"};
  return{ok:true,nome:c.data[0],selos:Number(c.data[3]||0),cupom:!!c.data[4]};}
function order(b){const lock=LockService.getScriptLock();lock.waitLock(20000);try{
  const c=config();if(String(c.aberto)==="fechado")return{ok:false,error:"Loja fechada no momento"};
  const canais=["Instagram","CH Digital","WhatsApp","Indicação de amigo","Grupo do bairro","Outro"];
  if(!b.nome||!b.telefone||!b.palavraChave||!b.formaPagamento)return{ok:false,error:"Preencha nome, telefone, palavra-chave e forma de pagamento"};
  if(!b.retirada&&!String(b.endereco||"").trim())return{ok:false,error:"Informe o endereço de entrega"};
  const itens=b.itens||{};let q=0;Object.values(itens).forEach(v=>q+=Number(v||0));
  if(q<1)return{ok:false,error:"Escolha pelo menos 1 garrafinha"};
  const est=stock();for(const s of est){if(Number(itens[s.sabor]||0)>s.qtd)return{ok:false,error:"Sem estoque: "+s.sabor};}
  let cli=findCustomer(b.telefone),selos=0,cupom=false,amigo=false;
  if(cli){if(cli.data[2]!==hash(b.palavraChave))return{ok:false,error:"Palavra-chave incorreta"};
    selos=Number(cli.data[3]||0);cupom=!!cli.data[4];
    amigo=!!b.indicadoPor&&rows("Pedidos").every(r=>String(r[3]).replace(/\D/g,"")!==String(b.telefone).replace(/\D/g,""));
  }else{sh("Clientes").appendRow([b.nome,String(b.telefone),hash(b.palavraChave),0,"",b.indicadoPor||"",now()]);cli=findCustomer(b.telefone);amigo=!!b.indicadoPor;}
  const sub=q*14,d=discount(q,{selos:selos,cupom:cupom,amigo:amigo}),taxa=b.retirada?0:Number(c.taxaEntrega||1);
  const total=sub-d.valor+taxa;
  const pedidos=rows("Pedidos");const numero=pedidos.length?Math.max.apply(null,pedidos.map(r=>Number(r[0]||0)))+1:1;
  const itensTxt=Object.keys(itens).filter(k=>itens[k]>0).map(k=>itens[k]+"x "+k).join(", ");
  ensureReceiptColumns();
  const forma=["pix_agora","entrega_dinheiro","entrega_pix"].indexOf(b.formaPagamento)>=0?b.formaPagamento:"pix_agora";
  const formaLabel={"pix_agora":"Pix agora","entrega_dinheiro":"Pagar na entrega - dinheiro","entrega_pix":"Pagar na entrega - Pix na porta"}[forma];
  const pagoInicial=forma==="pix_agora"?"Não - aguardando Pix":formaLabel;
  const obsPag=forma==="pix_agora"?"Pix agora: só liberar após confirmação no banco.":"⚠️ PAGAR NA ENTREGA ("+formaLabel+"): cobrar na porta; se não pagar, pedido volta.";
  sh("Pedidos").appendRow([numero,now(),b.nome,String(b.telefone),b.endereco||"",itensTxt,q,sub,d.valor,taxa,total,
    "Pedido solicitado",pagoInicial,b.indicadoPor||"",(d.label?d.label+". ":"")+obsPag+" "+(b.obs||""),now(),"","","","","",formaLabel,"",canais.indexOf(b.comoDescobriu)>=0?b.comoDescobriu:"","Aguardando confirmação rápida",fmtISO(new Date(Date.now()+CONFIRM_MIN*60000))]);
  // baixa estoque
  const es=sh("Estoque");est.forEach((s,i)=>{if(itens[s.sabor])es.getRange(i+2,2).setValue(s.qtd-Number(itens[s.sabor]));});
  // selos/cupom: consome só o benefício usado
  let novosSelos=selos+q;if(d.label==="Décima grátis")novosSelos-=10;
  sh("Clientes").getRange(cli.row,4).setValue(novosSelos);
  if(d.label==="Cupom Amigo Fiel")sh("Clientes").getRange(cli.row,5).setValue("");
  if(amigo)sh("Clientes").getRange(cli.row,6).setValue(b.indicadoPor);
  return{ok:true,numero:numero,total:total,desconto:d,selos:novosSelos,status:"Pedido solicitado",formaPagamento:formaLabel,prazoEntrega:PRAZO_ENTREGA,confirmacaoMin:CONFIRM_MIN,avisoConfirmacao:"Confirme seu pedido em até "+CONFIRM_MIN+" minutos (ou aguarde a equipe confirmar). Sem confirmação e sem a equipe analisando, ele é cancelado e o estoque volta."};
 }finally{lock.releaseLock();}}
function track(b){const r=rows("Pedidos").find(x=>Number(x[0])===Number(b.numero));
  if(!r)return{ok:false,error:"Pedido não encontrado"};
  return{ok:true,numero:r[0],status:r[11],itens:r[5],total:r[10],data:r[1],pagamento:(r[21]?r[21]+" • ":"")+(r[16]||r[12]||""),formaPagamento:r[21]||"Pix agora",motivoCancelamento:r[22]||"",confirmacao:r[24]||"",prazoConfirmacao:r[25]||"",prazoEntrega:PRAZO_ENTREGA};} // sem endereço/telefone/link
function recoverOrder(b){const cli=findCustomer(b.telefone);
  if(!cli||String(cli.data[0]).trim().toLowerCase()!==String(b.nome||"").trim().toLowerCase()||cli.data[2]!==hash(b.palavraChave))
    return{ok:false,error:"Não conferiu. Confira nome, telefone e palavra-chave ou peça ajuda no WhatsApp."};
  const pedidos=rows("Pedidos").filter(r=>String(r[3]).replace(/\D/g,"")===String(b.telefone).replace(/\D/g,""));
  if(!pedidos.length)return{ok:false,error:"Nenhum pedido encontrado para este telefone."};
  const r=pedidos[pedidos.length-1];
  return{ok:true,numero:r[0],status:r[11],itens:r[5],total:r[10],data:r[1],confirmacao:r[24]||"",prazoConfirmacao:r[25]||"",prazoEntrega:PRAZO_ENTREGA};}
function ouvidoria(b){sh("Ouvidoria").appendRow([now(),b.nome||"",String(b.telefone||""),b.mensagem||""]);return{ok:true};}
function adminList(b){if(!adminOk(b.senha))return{ok:false,error:"Senha incorreta"};
  panelSeen();holdAwaiting(15); // painel aberto: pedidos aguardando ficam protegidos/prorrogados
  return{ok:true,painelProtegendo:true,confirmacaoMin:CONFIRM_MIN,pedidos:rows("Pedidos").map(r=>({numero:r[0],data:r[1],nome:r[2],telefone:r[3],endereco:r[4],itens:r[5],total:r[10],status:r[11],pago:r[12],obs:r[14],comprovanteStatus:r[16]||"",comprovanteValor:r[17]||"",comprovanteNome:r[18]||"",comprovanteData:r[19]||"",comprovanteLink:r[20]||"",formaPagamento:r[21]||"Pix agora",motivoCancelamento:r[22]||"",comoDescobriu:r[23]||"",confirmacao:r[24]||"",prazoConfirmacao:r[25]||"",prazoEntrega:PRAZO_ENTREGA,alertaEntrega:String(r[21]||"").indexOf("Pagar na entrega")===0&&String(r[12]).indexOf("recebido na entrega")<0,alertaComprovante:!!r[16]&&String(r[12]).indexOf("confirmado no banco")<0})),
    estoque:stock(),config:config(),levantamento:(()=>{const o={};rows("Pedidos").forEach(r=>{const c=r[23]||"Não informado";o[c]=(o[c]||0)+1;});return o;})(),
    clientes:rows("Clientes").map(r=>({nome:r[0],telefone:r[1],selos:r[3],cupom:!!r[4],indicadoPor:r[5]})),
    ouvidoria:rows("Ouvidoria").map(r=>({data:r[0],nome:r[1],telefone:r[2],mensagem:r[3]}))};}
function adminStatus(b){if(!adminOk(b.senha))return{ok:false,error:"Senha incorreta"};panelSeen();
  const r=rows("Pedidos");for(let i=0;i<r.length;i++)if(Number(r[i][0])===Number(b.numero)){
    const forma=String(r[i][21]||"Pix agora"),pagoAtual=String(b.pago||r[i][12]||"");
    const pagoOk=pagoAtual.indexOf("confirmado no banco")>=0||pagoAtual.indexOf("recebido na entrega")>=0;
    if(b.status==="Pedido pronto indo para entrega"&&forma.indexOf("Pagar na entrega")!==0&&!pagoOk)
      return{ok:false,error:"Pix agora: só libera para entrega após confirmação no banco."};
    if(b.status==="Pedido entregue"&&!pagoOk)
      return{ok:false,error:"Confirme o pagamento recebido antes de marcar entregue. Se não pagou, marque Pedido voltou - não pagou."};
    if(b.status&&(b.status.indexOf("Pedido cancelado")===0||b.status.indexOf("Pedido voltou")===0)){
      const motivo=b.motivo||(b.status.indexOf("voltou")>=0?"Não pagou na entrega / pedido voltou":"Desistência");
      cancelRow(i,motivo,b.status);
    }else if(b.status){sh("Pedidos").getRange(i+2,12).setValue(b.status);if(b.status!=="Pedido solicitado"){ensureReceiptColumns();sh("Pedidos").getRange(i+2,25).setValue("Confirmado pela equipe "+now());}}
    if(b.pago){sh("Pedidos").getRange(i+2,13).setValue(b.pago);
      ensureReceiptColumns();
      if(String(b.pago).indexOf("confirmado no banco")>=0)sh("Pedidos").getRange(i+2,17).setValue("Confirmado no banco");
      if(String(b.pago).indexOf("não caiu")>=0)sh("Pedidos").getRange(i+2,17).setValue("Pix não caiu - conferir com cliente");}
    sh("Pedidos").getRange(i+2,16).setValue(now());return{ok:true};}
  return{ok:false,error:"Pedido não encontrado"};}
function adminStock(b){if(!adminOk(b.senha))return{ok:false,error:"Senha incorreta"};
  const r=rows("Estoque");for(let i=0;i<r.length;i++)if(r[i][0]===b.sabor){sh("Estoque").getRange(i+2,2).setValue(Number(b.qtd));return{ok:true};}
  sh("Estoque").appendRow([b.sabor,Number(b.qtd),14]);return{ok:true};}
function adminConfig(b){if(!adminOk(b.senha))return{ok:false,error:"Senha incorreta"};
  const s=sh("Config"),r=rows("Config");for(let i=0;i<r.length;i++)if(r[i][0]===b.chave){s.getRange(i+2,2).setValue(b.valor);return{ok:true};}
  s.appendRow([b.chave,b.valor]);return{ok:true};}

function adminResetKeyword(b){if(!adminOk(b.senha))return{ok:false,error:"Senha incorreta"};
 const c=findCustomer(b.telefone);if(!c)return{ok:false,error:"Cliente não encontrado"};
 if(String(c.data[0]).trim().toLowerCase()!==String(b.nome||"").trim().toLowerCase())return{ok:false,error:"Nome não confere"};
 const pedidos=rows("Pedidos").filter(r=>String(r[3]).replace(/\D/g,"")===String(b.telefone).replace(/\D/g,""));
 const ultimo=pedidos.length?pedidos[pedidos.length-1][0]:null;
 if(String(ultimo)!==String(b.ultimoPedido))return{ok:false,error:"Último pedido não confere"};
 if(!b.novaPalavraChave)return{ok:false,error:"Informe a nova palavra-chave"};
 sh("Clientes").getRange(c.row,3).setValue(hash(b.novaPalavraChave));return{ok:true};}


function ensureReceiptColumns(){const s=sh("Pedidos");
  const headers=["Comprovante status","Comprovante valor informado","Comprovante nome pagador","Comprovante data","Comprovante arquivo"];
  headers.forEach((h,i)=>{if(!s.getRange(1,17+i).getValue())s.getRange(1,17+i).setValue(h);});
  if(!s.getRange(1,22).getValue())s.getRange(1,22).setValue("Forma de pagamento");
  if(!s.getRange(1,23).getValue())s.getRange(1,23).setValue("Motivo cancelamento");
  if(!s.getRange(1,24).getValue())s.getRange(1,24).setValue("Como descobriu");
  if(!s.getRange(1,25).getValue())s.getRange(1,25).setValue("Confirmação rápida");
  if(!s.getRange(1,26).getValue())s.getRange(1,26).setValue("Prazo confirmação");}
function receipt(b){const lock=LockService.getScriptLock();lock.waitLock(20000);try{
  ensureReceiptColumns();
  const r=rows("Pedidos");let idx=-1;
  for(let i=0;i<r.length;i++)if(Number(r[i][0])===Number(b.numero))idx=i;
  if(idx<0)return{ok:false,error:"Pedido não encontrado"};
  const telPedido=String(r[idx][3]).replace(/\D/g,""),tel=String(b.telefone||"").replace(/\D/g,"");
  if(!tel||tel!==telPedido)return{ok:false,error:"Telefone não confere com o pedido"};
  const cli=findCustomer(b.telefone);
  if(cli&&cli.data[2]!==hash(b.palavraChave))return{ok:false,error:"Palavra-chave incorreta"};
  if(String(r[idx][21]||"").indexOf("Pagar na entrega")===0)return{ok:false,error:"Este pedido é pagar na entrega: pague na porta, sem comprovante agora."};
  if(!b.arquivoBase64)return{ok:false,error:"Envie a imagem do comprovante"};
  if(String(b.arquivoBase64).length>4500000)return{ok:false,error:"Imagem muito grande. Envie uma foto menor."};
  const mime=String(b.mime||"image/jpeg");
  if(mime.indexOf("image/")!==0)return{ok:false,error:"Arquivo precisa ser imagem"};
  const valor=String(b.valor||"").trim(),nomePagador=String(b.nomePagador||"").trim();
  if(!valor||!nomePagador)return{ok:false,error:"Confira valor e nome de quem pagou"};
  // Guarda a imagem privada no Drive do dono; link só aparece no monitoramento com senha.
  let link="";
  try{const folders=DriveApp.getFoldersByName("Sol Açaí - Comprovantes Pix");
    const folder=folders.hasNext()?folders.next():DriveApp.createFolder("Sol Açaí - Comprovantes Pix");
    const blob=Utilities.newBlob(Utilities.base64Decode(b.arquivoBase64),mime,
      "pedido-"+b.numero+"-"+Utilities.formatDate(new Date(),TZ,"yyyyMMdd-HHmmss")+".jpg");
    link=folder.createFile(blob).getUrl();
  }catch(e){link="";} // sem Drive, o registro/alerta ainda entra na planilha
  const s=sh("Pedidos"),row=idx+2;
  s.getRange(row,13).setValue("Aguardando confirmação no banco");
  s.getRange(row,17).setValue("Aguardando confirmação no banco");
  s.getRange(row,18).setValue(valor);
  s.getRange(row,19).setValue(nomePagador);
  s.getRange(row,20).setValue(now());
  s.getRange(row,21).setValue(link);
  const obs=String(r[idx][14]||"");
  s.getRange(row,15).setValue((obs?obs+" | ":"")+"⚠️ Comprovante Pix enviado ("+valor+", "+nomePagador+") - aguardando confirmação no banco. NÃO liberar só pelo comprovante.");
  s.getRange(row,16).setValue(now());
  return{ok:true,numero:Number(b.numero),status:"Aguardando confirmação no banco",
    aviso:"Comprovante registrado. Só libera quando o Pix cair no banco."};
 }finally{lock.releaseLock();}}

function restock(itensTxt){const est=stock(),es=sh("Estoque");
  String(itensTxt||"").split(",").forEach(part=>{const m=part.trim().match(/^(\d+)x\s+(.+)$/);if(!m)return;
    est.forEach((e,i)=>{if(e.sabor===m[2].trim())es.getRange(i+2,2).setValue(e.qtd+Number(m[1]));});});}
function cancelRow(i,motivo,status){const r=rows("Pedidos")[i];if(!r)return false;
  const atual=String(r[11]||"");
  if(atual.indexOf("Pedido cancelado")===0||atual.indexOf("Pedido voltou")===0)return false; // já cancelado: não devolve estoque de novo
  ensureReceiptColumns();const s=sh("Pedidos"),row=i+2;
  s.getRange(row,12).setValue(status||"Pedido cancelado");
  s.getRange(row,23).setValue(motivo);
  const obs=String(r[14]||"");s.getRange(row,15).setValue((obs?obs+" | ":"")+"❌ Cancelado: "+motivo+". Estoque devolvido.");
  s.getRange(row,16).setValue(now());restock(r[5]);
  const cli=findCustomer(r[3]);if(cli){const selos=Math.max(0,Number(cli.data[3]||0)-Number(r[6]||0));
    sh("Clientes").getRange(cli.row,4).setValue(selos);}
  return true;}
function cancelOrder(b){const lock=LockService.getScriptLock();lock.waitLock(20000);try{
  const motivos=["Desistência","Não pagou na entrega / pedido voltou","Demora","Sem confirmação rápida (sem resposta)"];
  const motivo=motivos.indexOf(b.motivo)>=0?b.motivo:"Desistência";
  const r=rows("Pedidos");let idx=-1;
  for(let i=0;i<r.length;i++)if(Number(r[i][0])===Number(b.numero))idx=i;
  if(idx<0)return{ok:false,error:"Pedido não encontrado"};
  if(String(r[idx][3]).replace(/\D/g,"")!==String(b.telefone||"").replace(/\D/g,""))return{ok:false,error:"Telefone não confere com o pedido"};
  const cli=findCustomer(b.telefone);
  if(cli&&cli.data[2]!==hash(b.palavraChave))return{ok:false,error:"Palavra-chave incorreta"};
  if(String(r[idx][11])==="Pedido entregue")return{ok:false,error:"Pedido já entregue, não pode cancelar. Fale na ouvidoria."};
  const status=motivo.indexOf("voltou")>=0?"Pedido voltou - não pagou":"Pedido cancelado";
  const fez=cancelRow(idx,motivo,status);
  return{ok:true,numero:Number(b.numero),status:status,motivo:motivo,estoqueDevolvido:fez};
 }finally{lock.releaseLock();}}
