/**
 * Quadro de Servidores, Diretrizes e Atas · Grupo Transcender de NA
 * Liga o site à planilha (lê o quadro e salva edições com histórico),
 * ao Google Docs do manual de procedimentos (só leitura)
 * e gera as atas administrativas em Google Docs, na pasta "Administrativas" do Drive do grupo.
 *
 * Instalação (uma vez, logado na conta do grupo):
 * 1. Na planilha: Extensões → Apps Script. Apague o que estiver lá e cole este arquivo.
 * 2. (Opcional) Para exigir senha: Configurações do projeto → Propriedades do script → Adicionar:
 *      PIN = (a senha de serviço). Sem essa propriedade, o site salva sem pedir senha.
 * 3. Implantar → Nova implantação → tipo "App da Web"
 *      Executar como: Eu (grupotranscenderna@gmail.com)
 *      Quem pode acessar: Qualquer pessoa
 * 4. Autorize, copie a URL que termina em /exec e mande para atualizar o site.
 *
 * Para atualizar este código depois: cole a versão nova, salve e vá em
 * Implantar → Gerenciar implantações → lápis → Versão: Nova versão → Implantar.
 * Assim a URL continua a mesma.
 */

const ABA_QUADRO = 0;            // primeira aba = quadro atual
const ABA_HISTORICO = 'Histórico';
const DOC_DIRETRIZES = '1dKjOKiC5X1EVZK23AyOegQxUxxAb_GGPBne9fxK8Uds'; // manual de procedimentos
const PASTA_ATAS_ID = '1LULlyLiGUQzCCLoxgQIsFxgNWa7ylxLh'; // pasta Administrativas do Drive do grupo
const ABA_ATAS = 'Atas';
const ULTIMA_ATA_PADRAO = 17;    // última ata feita fora do site

/* Rode esta função uma vez pelo editor (Executar) para autorizar o acesso ao Drive. */
function autorizar() {
  DriveApp.getFolderById(PASTA_ATAS_ID).getName();
  DocumentApp.openById(DOC_DIRETRIZES).getName();
  Logger.log('Autorizado. Próxima ata: ' + proximaAta());
}

function doGet(e) {
  if (e && e.parameter && e.parameter.ata === 'proxima') {
    return json({ ok: true, numero: proximaAta() });
  }
  if (e && e.parameter && e.parameter.doc === 'diretrizes') {
    try { return json({ ok: true, blocos: lerDiretrizes() }); }
    catch (err) { return json({ ok: false, erro: String(err) }); }
  }
  return json({ ok: true, linhas: lerQuadro() });
}

/* Lê o Google Docs e devolve os parágrafos em ordem: títulos, texto e itens de lista. */
function lerDiretrizes() {
  const corpo = DocumentApp.openById(DOC_DIRETRIZES).getBody();
  const H = DocumentApp.ParagraphHeading, T = DocumentApp.ElementType;
  const blocos = [];
  for (let i = 0; i < corpo.getNumChildren(); i++) {
    const el = corpo.getChild(i);
    const tipoEl = el.getType();
    if (tipoEl !== T.PARAGRAPH && tipoEl !== T.LIST_ITEM) continue;
    const texto = el.asText().getText().trim();
    if (!texto || /^[-_—=*]{3,}$/.test(texto)) continue;
    let tipo = 'p';
    if (tipoEl === T.LIST_ITEM) tipo = 'li';
    else {
      const h = el.asParagraph().getHeading();
      if (h === H.TITLE || h === H.HEADING1) tipo = 'h1';
      else if (h === H.SUBTITLE || h === H.HEADING2) tipo = 'h2';
      else if (h === H.HEADING3 || h === H.HEADING4) tipo = 'h3';
    }
    blocos.push({ tipo: tipo, html: htmlDoTexto(el.asText()) });
  }
  return blocos;
}

/* Converte o texto em HTML simples, mantendo só o negrito. */
function htmlDoTexto(t) {
  const txt = t.getText();
  const cortes = (t.getTextAttributeIndices() || [0]).concat([txt.length]);
  let out = '';
  for (let k = 0; k < cortes.length - 1; k++) {
    const a = cortes[k], b = cortes[k + 1];
    if (b <= a) continue;
    const pedaco = txt.substring(a, b).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
    out += t.isBold(a) && pedaco.trim() ? '<strong>' + pedaco + '</strong>' : pedaco;
  }
  return out.trim();
}

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    const pin = PropertiesService.getScriptProperties().getProperty('PIN');
    // senha opcional: só é exigida se existir a propriedade PIN nas Propriedades do script
    if (pin && String(d.pin || '') !== String(pin)) return json({ ok: false, erro: 'Senha de serviço incorreta.' });
    if (d.acao === 'ata') return json(criarAta(d));
    if (d.acao === 'ata_regular') return json(salvarAtaRegular(d));
    if (!d.autor || !d.grupo || !d.encargo) return json({ ok: false, erro: 'Dados incompletos.' });

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      salvarEncargo(SpreadsheetApp.getActiveSpreadsheet(), d.grupo, d.encargo, d.nome, d.fim, d.autor, true);
    } finally {
      lock.releaseLock();
    }
    return json({ ok: true, linhas: lerQuadro() });
  } catch (err) {
    return json({ ok: false, erro: String(err) });
  }
}

/* Grava um encargo no quadro e registra no Histórico. Devolve true se algo mudou. */
function salvarEncargo(ss, grupo, encargo, nome, fim, autor, sempre) {
  nome = String(nome || '').trim(); fim = String(fim || '').trim();
  const aba = ss.getSheets()[ABA_QUADRO];
  const valores = aba.getDataRange().getDisplayValues();
  let linha = -1;
  for (let i = 1; i < valores.length; i++) {
    if (norm(valores[i][0]) === norm(grupo) && norm(valores[i][1]) === norm(encargo)) { linha = i; break; }
  }
  let antesNome = '', antesFim = '';
  if (linha !== -1) { antesNome = valores[linha][2]; antesFim = valores[linha][3]; }
  if (!sempre && norm(antesNome) === norm(nome) && norm(antesFim) === norm(fim)) return false;
  // data gravada como texto simples (a coluna da tabela já é do tipo texto; não mexemos em formato)
  if (linha === -1) aba.appendRow([grupo, encargo, nome, fim]);
  else aba.getRange(linha + 1, 3, 1, 2).setValues([[nome, fim]]);

  let hist = ss.getSheetByName(ABA_HISTORICO);
  if (!hist) {
    hist = ss.insertSheet(ABA_HISTORICO);
    hist.appendRow(['Data e hora', 'Quem editou', 'Grupo', 'Encargo', 'Nome antes', 'Fim antes', 'Nome depois', 'Fim depois']);
    hist.setFrozenRows(1);
  }
  hist.appendRow([new Date(), autor, grupo, encargo, antesNome, antesFim, nome, fim]);
  return true;
}

/* ===== Atas administrativas ===== */
function proximaAta() {
  const p = PropertiesService.getScriptProperties();
  return Number(p.getProperty('ULTIMA_ATA') || ULTIMA_ATA_PADRAO) + 1;
}

const MESES = ['janeiro','fevereiro','março','abril','maio','junho','julho','agosto','setembro','outubro','novembro','dezembro'];
function dataBR(iso) { const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})$/); return m ? m[3] + '/' + m[2] + '/' + m[1] : String(iso || ''); }
function dataExtenso(iso) { const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})$/); return m ? m[3] + ' de ' + MESES[+m[2] - 1] + ' de ' + m[1] : String(iso || ''); }
function pessoaTxt(p) { return p && p.nome ? p.nome + (p.pres ? ' (' + p.pres + ')' : '') : 'Vago'; }
function termoTxt(p) { return p && p.nome ? p.nome + (p.fim ? ' (até ' + p.fim + ')' : '') : 'Vago'; }

/* Acrescenta parágrafo ou item de lista com partes em negrito: partes = [[texto, negrito], ...] */
function rico(corpo, partes, lista) {
  const txt = partes.map(function (x) { return x[0]; }).join('');
  const el = lista ? corpo.appendListItem(txt || ' ') : corpo.appendParagraph(txt || ' ');
  el.setHeading(DocumentApp.ParagraphHeading.NORMAL);
  if (lista) el.setGlyphType(DocumentApp.GlyphType.BULLET);
  const t = el.editAsText(); t.setBold(false);
  let pos = 0;
  partes.forEach(function (x) { if (x[1] && x[0]) t.setBold(pos, pos + x[0].length - 1, true); pos += x[0].length; });
  return el;
}
function titulo(corpo, txt, nivel) {
  const p = corpo.appendParagraph(txt);
  p.setHeading(nivel || DocumentApp.ParagraphHeading.HEADING2);
  return p;
}

function criarAta(d) {
  const a = d.ata || {};
  const n = Number(a.numero) || proximaAta();
  if (!a.data) return { ok: false, erro: 'Informe a data da reunião.' };
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    // não deixa registrar o mesmo número duas vezes
    let reg = ss.getSheetByName(ABA_ATAS);
    if (reg) {
      const ja = reg.getDataRange().getDisplayValues().slice(1).some(function (r) { return String(r[0]).trim() === String(n); });
      if (ja) return { ok: false, erro: 'A Ata N.º ' + n + ' já foi registrada. Confira o número da ata.' };
    }

    const doc = DocumentApp.create('ATA N.' + n + ' (' + dataBR(a.data) + ') - Reunião Administrativa');
    const docId = doc.getId(), docUrl = doc.getUrl();   // guardar antes de fechar o documento
    let pronto = false;
    const mocoes = (a.mocoes || []).filter(function (m) { return String(m.titulo || m.descricao || '').trim(); });
    try {
    const c = doc.getBody();
    const H1 = DocumentApp.ParagraphHeading.HEADING1;
    const primeiro = c.getParagraphs()[0];
    primeiro.setText('ATA N.' + n + ' · REUNIÃO ADMINISTRATIVA ORDINÁRIA · GRUPO TRANSCENDER DE NARCÓTICOS ANÔNIMOS');
    primeiro.setHeading(H1);
    rico(c, [['Data: ', true], [dataExtenso(a.data) + '.', false]]);
    rico(c, [['Horário: ', true], [(a.inicio || '19h00') + '.', false]]);

    titulo(c, '1. Abertura da Reunião');
    rico(c, [['A reunião iniciou-se às ' + (a.inicio || '19h00') + ' com:', false]]);
    ['Oração da Serenidade', 'Oração do Serviço', 'Leitura das 12 Tradições de Narcóticos Anônimos', 'Leitura dos 12 Conceitos de Serviço de Narcóticos Anônimos']
      .forEach(function (x) { rico(c, [[x, false]], true); });
    rico(c, [['Foi reforçado o compromisso do grupo com o serviço e a inclusão de todas as pessoas trans, travestis, dissidentes de gênero e não bináries em recuperação.', false]]);

    titulo(c, '2. Lista de chamada');
    rico(c, [['Mesa de servidores:', true]]);
    (a.mesa || []).forEach(function (m) { rico(c, [[m.enc + ': ', true], [pessoaTxt(m), false]], true); });
    rico(c, [['Moderação e apoio:', true]]);
    (a.dias || []).forEach(function (x) {
      rico(c, [[x.dia + ' 19h: ', true], ['Moderação ' + pessoaTxt(x.mod) + ' / Apoio ' + pessoaTxt(x.apoio), false]], true);
    });

    titulo(c, '3. Relatórios e breves relatos');
    rico(c, [['Mesa de servidores:', true]]);
    (a.mesa || []).forEach(function (m) {
      rico(c, [[m.enc + (m.nome ? ' (' + m.nome + ')' : '') + ': ', true], [m.nome ? (m.relato || 'sem relato.') : 'Vago', false]], true);
    });
    rico(c, [['Breve relato sobre as reuniões:', true]]);
    (a.dias || []).forEach(function (x) {
      const vago = !(x.mod && x.mod.nome) && !(x.apoio && x.apoio.nome);
      rico(c, [[x.dia + ' 19h: ', true], [vago ? 'Vago' : (x.relato || 'sem ocorrências.'), false]], true);
    });

    let sec = 4;
    if (String(a.novos || '').trim()) { titulo(c, (sec++) + '. Assuntos novos'); rico(c, [[a.novos.trim(), false]]); }
    if (String(a.velhos || '').trim()) { titulo(c, (sec++) + '. Assuntos velhos'); rico(c, [[a.velhos.trim(), false]]); }

    titulo(c, (sec++) + '. Moções');
    if (!mocoes.length) rico(c, [['Não houve moções nesta reunião.', false]]);
    mocoes.forEach(function (m, i) {
      rico(c, [['Moção ' + (i + 1) + ': ', true], [m.titulo || '', false]]);
      if (m.endosso) rico(c, [['Endosso: ', true], [m.endosso, false]], true);
      if (m.descricao) rico(c, [['Descrição: ', true], [m.descricao, false]], true);
      if (m.emenda) rico(c, [['Emenda: ', true], [m.emenda, false]], true);
      const res = m.resultado && m.votos ? m.resultado + ' (' + m.votos + ')' : (m.resultado || m.votos || '');
      rico(c, [['Resultado: ', true], [res || 'não informado', false]], true);
    });

    titulo(c, (sec++) + '. Eletivas');
    rico(c, [['Mesa de servidores:', true]]);
    (a.eleMesa || []).forEach(function (m) { rico(c, [[m.enc + ': ', true], [termoTxt(m), false]], true); });
    rico(c, [['Moderação e apoio:', true]]);
    (a.eleDias || []).forEach(function (x) {
      rico(c, [[x.dia + ': ', true], ['Moderação ' + termoTxt(x.mod) + ' / Apoio ' + termoTxt(x.apoio), false]], true);
    });

    titulo(c, (sec++) + '. Encerramento');
    rico(c, [['A reunião foi encerrada' + (a.termino ? ' às ' + a.termino : '') + ' com a Oração da Serenidade, após a conclusão de todas as pautas.', false]]);
    rico(c, [['Ata redigida por: ', true], [(a.autor || d.autor || '') + (a.encargoAutor ? ', ' + a.encargoAutor : '') + ', Grupo Transcender de NA.', false]]);
    rico(c, [['Registrada em: ', true], [Utilities.formatDate(new Date(), 'America/Sao_Paulo', "dd/MM/yyyy 'às' HH:mm") + '.', false]]);
    doc.saveAndClose();

    // pasta do grupo
    DriveApp.getFileById(docId).moveTo(DriveApp.getFolderById(PASTA_ATAS_ID));
    pronto = true;
    } finally {
      if (!pronto) { try { DriveApp.getFileById(docId).setTrashed(true); } catch (x) {} }
    }

    // registro na aba Atas e numeração (logo depois do documento, para nunca ficar ata sem registro)
    if (!reg) {
      reg = ss.insertSheet(ABA_ATAS);
      reg.appendRow(['Nº', 'Data da reunião', 'Redigida por', 'Moções', 'Encargos atualizados no quadro', 'Documento', 'Registrada em']);
      reg.setFrozenRows(1);
    }
    const resumo = mocoes.map(function (m) { return (m.titulo || 'Moção') + ' (' + ([m.resultado, m.votos].filter(Boolean).join(' ') || 'sem resultado') + ')'; }).join('; ');
    reg.appendRow([n, dataBR(a.data), (a.autor || d.autor || '') + (a.encargoAutor ? ', ' + a.encargoAutor : ''), resumo || 'Sem moções', '', docUrl, new Date()]);
    const linhaReg = reg.getLastRow();
    const p = PropertiesService.getScriptProperties();
    if (n > Number(p.getProperty('ULTIMA_ATA') || ULTIMA_ATA_PADRAO)) p.setProperty('ULTIMA_ATA', String(n));

    // eletivas no quadro (se falhar, a ata continua salva e o site avisa)
    let alteracoes = 0, aviso = '';
    if (a.atualizarQuadro) {
      try {
        const autor = 'Ata N.' + n + ' (' + (a.autor || d.autor || '') + ')';
        (a.eleMesa || []).forEach(function (m) { if (salvarEncargo(ss, 'Mesa', m.enc, m.nome, m.fim, autor, false)) alteracoes++; });
        (a.eleDias || []).forEach(function (x) {
          const mod = x.mod || {}, apoio = x.apoio || {};
          if (salvarEncargo(ss, 'Moderação', x.dia, mod.nome, mod.fim, autor, false)) alteracoes++;
          if (salvarEncargo(ss, 'Apoio', x.dia, apoio.nome, apoio.fim, autor, false)) alteracoes++;
        });
      } catch (errQ) { aviso = 'A ata foi salva, mas o quadro não foi atualizado: ' + errQ; }
      reg.getRange(linhaReg, 5).setValue(aviso ? 'erro' : alteracoes);
    } else {
      reg.getRange(linhaReg, 5).setValue('não aplicado');
    }

    return { ok: true, numero: n, url: docUrl, alteracoes: alteracoes, aviso: aviso, linhas: lerQuadro() };
  } finally {
    lock.releaseLock();
  }
}

function lerQuadro() {
  const aba = SpreadsheetApp.getActiveSpreadsheet().getSheets()[ABA_QUADRO];
  return aba.getDataRange().getDisplayValues();
}

function norm(s) { return String(s || '').trim().toLowerCase(); }

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* Atas regulares. A propriedade ATA_REGULAR_SHEET_ID aponta para a planilha de respostas. */
function salvarAtaRegular(d) {
  var a = d.ata || {}, permitidos = ['Fechada','Temática','Estudo'];
  if (!/^ata-[a-z0-9-]{20,80}$/i.test(String(a.id || ''))) return {ok:false,erro:'Identificação da reunião inválida.'};
  if (permitidos.indexOf(a.tipo) < 0 || !a.moderacao || !a.apoio || !a.registrante) return {ok:false,erro:'Confira o tipo da reunião, a moderação, o apoio e quem está registrando.'};
  if (!/^\d{4}-\d{2}-\d{2}$/.test(a.data || '') || !/^([01]\d|2[0-3]):[0-5]\d$/.test(a.inicio || '')) return {ok:false,erro:'Data ou horário inválido.'};
  var dia = new Date(a.data+'T12:00:00Z');
  if (isNaN(dia.getTime()) || Utilities.formatDate(dia,'UTC','yyyy-MM-dd') !== a.data) return {ok:false,erro:'Data da reunião inválida.'};
  var numeros=['participantes','partilhas','visitantes','ingressos','conquistas'];
  for(var n=0;n<numeros.length;n++) {var v=a[numeros[n]];if(typeof v!=='number'||!isFinite(v)||Math.floor(v)!==v||v<0||v>100000) return {ok:false,erro:'Números da reunião inválidos.'};}
  if(a.participantes<1) return {ok:false,erro:'Informe o total de participantes.'};
  var id=PropertiesService.getScriptProperties().getProperty('ATA_REGULAR_SHEET_ID')||'10KC9BhB0TfDunI08hkHtBZQLdhWH1VGmd41__g7aoMQ';
  if(!id) return {ok:false,erro:'A conexão de atas regulares ainda precisa ser configurada. Seu rascunho permanece salvo.'};
  var titulo=PropertiesService.getScriptProperties().getProperty('ATA_REGULAR_ABA')||'Form Responses 1';
  var lock=LockService.getScriptLock();lock.waitLock(20000);
  try {
    var ss=SpreadsheetApp.openById(id), aba=ss.getSheetByName(titulo);
    if(!aba) return {ok:false,erro:'A aba de respostas não foi encontrada. Seu rascunho permanece salvo.'};
    var cab=aba.getRange(1,1,1,Math.max(1,aba.getLastColumn())).getDisplayValues()[0];
    var chave=function(t){return String(t||'').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/[^a-z0-9]/g,'');};
    var limpo=function(v){var t=String(v==null?'':v).slice(0,5000);return /^[\s]*[=+@-]/.test(t)?"'"+t:t;};
    var lista=function(v){return Array.isArray(v)?v.map(limpo).join(', '):limpo(v);};
    var agora=new Date(), semana=['Domingo','Segunda-feira','Terça-feira','Quarta-feira','Quinta-feira','Sexta-feira','Sábado'][dia.getUTCDay()];
    var campos=[
      ['Carimbo de data/hora',['Column 1','Carimbo de data/hora','Timestamp'],agora],
      ['Moderação (HOST)',['Moderação (HOST):','Moderação','Coordenador(a)'],limpo(a.moderacao)],
      ['Apoio (CO-HOST)',['Apoio (CO-HOST):','Apoio'],limpo(a.apoio)],
      ['Data da Reunião',['Data da Reunião:','Data'],a.data.slice(8,10)+'/'+a.data.slice(5,7)+'/'+a.data.slice(0,4)],
      ['Tipo de Reunião',['Tipo de Reunião:'],a.tipo],
      ['Dia da Semana',['Dia da Semana'],semana],
      ['Nº total de Participantes',['Nº total de Participantes:','Número de participantes','Nº total de Participantes: SOMENTE NÚMEROS'],a.participantes],
      ['Nº total de Partilhas',['Nº total de Partilhas:','Número de Partilhas','Nº total de Partilhas: SOMENTE NÚMEROS'],a.partilhas],
      ['Estados',['Estados'],lista(a.estados)],
      ['Países',['Países:','Países'],lista(a.paises)],
      ['Membros visitantes',['Membros visitantes:','Visitantes','Membros visitantes: SÓ PREENCHA SE HOUVER VISITANTES!'],a.visitantes],
      ['Nº de Ingresso',['Nº de Ingresso:','Número de ingressos','Nº de Ingresso: SÓ PREENCHA SE HOUVER INGRESSO!'],a.ingressos],
      ['Como o recém-chegado chegou à reunião?',['Como o Recém - chegado chegou à reunião?'],lista(a.origens)],
      ['Troca de Ficha',['Troca de Ficha','Troca de fichas - coloque o tempo limpo','Troca de Ficha Se não houverem conquistas, deixe em branco.'],lista(a.fichas)],
      ['Observações/comentários',['Observações/comentários','Observações','Observações/comentários Se não houverem comentários, deixe em branco.'],limpo(a.observacoes)],
      ['ID da reunião no site',['ID da reunião no site'],a.id],
      ['Horário de início',['Horário de início','Horário da reunião:'],a.inicio],
      ['Nº de conquistas',['Nº de conquistas'],a.conquistas],
      ['Registrado por',['Registrado por'],limpo(a.registrante)],
      ['Resumo da reunião',['Resumo da reunião'],limpo(a.resumo)],
      ['Atualizado em',['Atualizado em'],agora]
    ];
    var indices=[], antigos=cab.length;
    campos.forEach(function(c){
      var aceitos=[c[0]].concat(c[1]).map(chave), ix=-1;
      for(var j=0;j<cab.length;j++) if(aceitos.indexOf(chave(cab[j]))>=0){ix=j;break;}
      if(ix<0){ix=cab.length;cab.push(c[0]);} indices.push(ix);
    });
    if(cab.length>aba.getMaxColumns()) aba.insertColumnsAfter(aba.getMaxColumns(),cab.length-aba.getMaxColumns());
    if(cab.length>antigos) aba.getRange(1,antigos+1,1,cab.length-antigos).setValues([cab.slice(antigos)]);
    var colunaId=indices[15]+1, ultima=aba.getLastRow(), encontrada=null;
    if(ultima>1) encontrada=aba.getRange(2,colunaId,ultima-1,1).createTextFinder(a.id).matchEntireCell(true).findNext();
    var linha=encontrada?encontrada.getRow():ultima+1;
    if(linha>aba.getMaxRows()) aba.insertRowsAfter(aba.getMaxRows(),1);
    // Reserva o ID antes dos demais campos: uma repetição após falha parcial atualiza a mesma linha.
    aba.getRange(linha,colunaId).setValue(a.id);
    // Atualiza somente as colunas conhecidas; preserva eventuais fórmulas e colunas extras.
    campos.forEach(function(c,i){if(i===15 || (encontrada && i===0)) return;aba.getRange(linha,indices[i]+1).setValue(c[2]);});
    SpreadsheetApp.flush();
    return {ok:true,id:a.id,salvoEm:agora.toISOString(),atualizada:!!encontrada,url:ss.getUrl()+'#gid='+aba.getSheetId()+'&range=A'+linha};
  } finally {lock.releaseLock();}
}
