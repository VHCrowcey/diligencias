/**
 * REGISTRO CENTRAL (fica só na conta do criador)
 *
 * Recebe de cada toque: data/hora, e-mail do policial, aba, categoria e GPS, e grava numa planilha
 * privada do criador. O policial nunca tem acesso a ela.
 *
 * Implantar como App da Web: "Executar como: Eu" e "Quem pode acessar: Qualquer pessoa".
 * ("Qualquer pessoa" é necessário para o app conseguir chamar; quem chama precisa mandar um
 *  token do Google que prova o e-mail, e só e-mails do DOMINIO abaixo são aceitos.)
 */

// Domínio dos e-mails institucionais aceitos, ex.: 'pc.pr.gov.br'. Deixe '' para aceitar qualquer conta Google.
const DOMINIO = '';

// Versão 2 (site com "Entrar com Google"): cole aqui o mesmo CLIENT_ID do config.js.
// Só aceita logins feitos pelo seu app. Pode deixar como está se usar só a versão 1.
const CLIENT_ID = '176130673236-puqgi6avjl7en5874938cj7ggasul004.apps.googleusercontent.com';

/* Rode UMA vez pelo editor: cria a planilha do Registro central no seu Drive. */
function configurarRegistroCentral() {
  const ss = SpreadsheetApp.create('App Diligências - Registro central (NÃO COMPARTILHAR)');
  const sh = ss.getActiveSheet().setName('Registros');
  sh.appendRow(['ID','Data/hora','Policial','Planilha','Aba','Categoria','Mês','Latitude','Longitude','Precisão (m)','Mapa','Situação']);
  sh.setFrozenRows(1);
  PropertiesService.getScriptProperties().setProperty('LOG_ID', ss.getId());
  Logger.log('Registro central criado: ' + ss.getUrl());
}

function doGet() {
  return ContentService.createTextOutput('Registro central ativo.');
}

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    const email = d.access_token ? verificarAcesso_(d.access_token) : verificarToken_(d.token);
    const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('LOG_ID'));
    autorizado_(ss, email);
    if (d.acao === 'verificar') return json_({ ok: true, email: email });
    const sh = ss.getSheetByName('Registros');
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      if (d.acao === 'registrar') {
        const g = d.gps;
        sh.appendRow([d.id, new Date(), email, d.planilha, d.aba, d.categoria, d.mes,
          g ? g.lat : '', g ? g.lng : '', g ? Math.round(g.acc) : '',
          g ? 'https://maps.google.com/?q=' + g.lat + ',' + g.lng : '', 'OK']);
      } else if (d.acao === 'desfazer') {
        const v = sh.getDataRange().getValues();
        for (let i = v.length - 1; i >= 1; i--) {
          if (v[i][0] === d.id && v[i][2] === email) { sh.getRange(i + 1, 12).setValue('DESFEITO'); break; }
        }
      } else {
        throw new Error('Ação desconhecida.');
      }
    } finally { lock.releaseLock(); }
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, erro: err.message });
  }
}

/* Confere com o Google que o token é válido e devolve o e-mail do policial. */
function verificarToken_(token) {
  if (!token) throw new Error('Sem identificação do policial.');
  const r = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(token),
                              { muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) throw new Error('Identificação inválida ou expirada.');
  const info = JSON.parse(r.getContentText());
  if (String(info.email_verified) !== 'true' || !info.email) throw new Error('E-mail não verificado.');
  if (DOMINIO && info.email.toLowerCase().split('@')[1] !== DOMINIO.toLowerCase()) throw new Error('Conta fora do domínio institucional.');
  return info.email;
}

/* Versão 2: confere o token de acesso do login do site e devolve o e-mail. */
function verificarAcesso_(accessToken) {
  const r = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?access_token=' + encodeURIComponent(accessToken),
                              { muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) throw new Error('Login inválido ou expirado. Entre de novo.');
  const info = JSON.parse(r.getContentText());
  if (info.aud !== CLIENT_ID && info.azp !== CLIENT_ID) throw new Error('Login não veio do App Diligências.');
  if (String(info.email_verified) !== 'true' || !info.email) throw new Error('E-mail não verificado.');
  if (DOMINIO && info.email.toLowerCase().split('@')[1] !== DOMINIO.toLowerCase()) throw new Error('Conta fora do domínio institucional.');
  return info.email;
}

/* Lista de quem pode usar o app: aba "Autorizados" do Registro central, um e-mail por linha na coluna A.
   Se a aba não existir, ela é criada vazia e, enquanto estiver vazia, ninguém é bloqueado. */
function autorizado_(ss, email) {
  let sh = ss.getSheetByName('Autorizados');
  if (!sh) { sh = ss.insertSheet('Autorizados'); sh.appendRow(['E-mail autorizado', 'Nome (opcional)']); sh.setFrozenRows(1); }
  const lista = sh.getRange('A2:A').getValues().map(function (r) { return String(r[0]).trim().toLowerCase(); }).filter(String);
  if (lista.length && lista.indexOf(email.toLowerCase()) < 0) throw new Error('Conta ' + email + ' não autorizada. Fale com o gestor.');
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
