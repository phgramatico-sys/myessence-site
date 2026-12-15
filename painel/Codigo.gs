const ABA = { produtos: 'Produtos', pedidos: 'Pedidos', usuarios: 'Usuarios', log: 'Log' };
const STATUS = ['Aguardando Pix', 'Pago', 'Em separação', 'Enviado', 'Entregue', 'Cancelado'];
const FAMILIAS = ['Floral', 'Frutado', 'Oriental/Âmbar', 'Gourmand', 'Amadeirado', 'Aromático/Fougère', 'Aquático', 'Cítrico'];
const CARGOS = ['dono', 'expedicao', 'atendimento'];
const COL_PROD = ['id', 'linha', 'nome', 'familia', 'preco', 'estoque', 'destaque', 'ativo', 'foto', 'custo', 'estoque_min'];
const PUBLICOS = ['id', 'linha', 'nome', 'familia', 'preco', 'estoque', 'destaque', 'ativo', 'foto'];
const CAB_PEDIDOS = ['Data', 'Código', 'Itens', 'Qtd. itens', 'Subtotal', 'Frete', 'Entrega', 'CEP', 'Presente', 'Mensagem do cartão', 'Total', 'Status', 'Estoque baixado', 'ids (não editar)'];
const SESSAO_HORAS = 12;
const PLANILHA_ID = 'COLE_AQUI_O_ID_DA_PLANILHA';
const CODIGO_ATIVACAO = 'DEFINA_UM_CODIGO';
const PASTA_FOTOS = 'COLE_AQUI_O_ID_DA_PASTA_DO_DRIVE';

function ss_() { return SpreadsheetApp.openById(PLANILHA_ID); }
function prepara_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('SETUP') === '5') return;
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (props.getProperty('SETUP') === '5') return;
    configurar();
    props.setProperty('SETUP', '5');
  } finally { lock.releaseLock(); }
}

function configurar() {
  const ss = ss_();
  const sn = SpreadsheetApp.newDataValidation().requireValueInList(['sim', 'não'], true).build();

  let prod = ss.getSheetByName(ABA.produtos);
  if (!prod) { prod = ss.getSheets()[0]; prod.setName(ABA.produtos); }
  const cab = prod.getRange(1, 1, 1, Math.max(prod.getLastColumn(), 1)).getValues()[0].map(c => String(c).trim().toLowerCase());
  COL_PROD.forEach(c => { if (cab.indexOf(c) < 0) { prod.getRange(1, cab.length + 1).setValue(c); cab.push(c); } });
  prod.setFrozenRows(1);
  prod.getRange(1, 1, 1, cab.length).setFontWeight('bold').setBackground('#5E6B52').setFontColor('#ffffff');
  const col = c => cab.indexOf(c) + 1;
  prod.getRange(2, col('linha'), 1000, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['masculino', 'feminino'], true).build());
  prod.getRange(2, col('familia'), 1000, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(FAMILIAS, true).build());
  prod.getRange(2, col('preco'), 1000, 1).setNumberFormat('R$ #,##0.00');
  prod.getRange(2, col('custo'), 1000, 1).setNumberFormat('R$ #,##0.00');
  prod.getRange(2, col('destaque'), 1000, 1).setDataValidation(sn);
  prod.getRange(2, col('ativo'), 1000, 1).setDataValidation(sn);

  let ped = ss.getSheetByName(ABA.pedidos) || ss.insertSheet(ABA.pedidos);
  ped.getRange(1, 1, 1, CAB_PEDIDOS.length).setValues([CAB_PEDIDOS]).setFontWeight('bold').setBackground('#7C4A30').setFontColor('#ffffff');
  ped.setFrozenRows(1);
  ped.getRange(2, 1, 5000, 1).setNumberFormat('dd/mm/yyyy hh:mm');
  ped.getRange(2, 5, 5000, 2).setNumberFormat('R$ #,##0.00');
  ped.getRange(2, 11, 5000, 1).setNumberFormat('R$ #,##0.00');
  ped.getRange(2, 12, 5000, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(STATUS, true).build());
  ped.hideColumns(14);

  let us = ss.getSheetByName(ABA.usuarios) || ss.insertSheet(ABA.usuarios);
  if (us.getLastRow() === 0) us.appendRow(['usuario', 'nome', 'cargo', 'senha_hash', 'sal', 'ativo', 'criado_em']);
  us.getRange(1, 1, 1, 7).setFontWeight('bold');
  us.hideColumns(4, 2);
  us.protect().setDescription('Usuários do painel').setWarningOnly(true);
  let lg = ss.getSheetByName(ABA.log) || ss.insertSheet(ABA.log);
  if (lg.getLastRow() === 0) lg.appendRow(['Data', 'Usuário', 'Ação', 'Detalhe']);
  lg.getRange(1, 1, 1, 4).setFontWeight('bold');

  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('SEGREDO')) props.setProperty('SEGREDO', Utilities.getUuid() + Utilities.getUuid());

  return 'Planilha configurada.';
}

function doGet() {

  prepara_();
  return json(lerProdutos_(true));
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json({ ok: false, erro: 'Dados inválidos.' }); }
  try {
    prepara_();
    if (!d.acao && d.codigo) return json(novoPedido_(d));
    if (d.acao === 'primeiroAcesso') return json(primeiroAcesso_(d));
    if (d.acao === 'login') return json(login_(d.usuario, d.senha));
    const s = sessao_(d.token);
    if (!s) return json({ ok: false, erro: 'Sessão expirada. Entre de novo.', sair: true });
    const pode = (...cargos) => { if (cargos.indexOf(s.cargo) < 0) throw new Error('Seu cargo não tem acesso a isso.'); };
    switch (d.acao) {
      case 'eu': return json({ ok: true, usuario: s.usuario, nome: s.nome, cargo: s.cargo });
      case 'produtos': return json(lerProdutos_(false, s.cargo));
      case 'salvarProduto': pode('dono'); return json(salvarProduto_(d.produto, s));
      case 'foto': pode('dono'); return json(salvarFoto_(d, s));
      case 'estoque': pode('dono', 'expedicao'); return json(ajustarEstoque_(d.id, d.valor, d.modo, s));
      case 'pedidos': return json(lerPedidos_(s.cargo));
      case 'statusPedido': pode('dono', 'expedicao'); return json(mudarStatus_(d.codigo, d.status, s));
      case 'usuarios': pode('dono'); return json(listarUsuarios_());
      case 'salvarUsuario': pode('dono'); return json(salvarUsuarioPainel_(d, s));
      case 'log': pode('dono'); return json(lerLog_());
      default: return json({ ok: false, erro: 'Ação desconhecida.' });
    }
  } catch (err) {
    return json({ ok: false, erro: err.message || String(err) });
  }
}

function hash_(senha, sal) {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, sal + '|' + senha, Utilities.Charset.UTF_8);
  return Utilities.base64Encode(b);
}
function assinatura_(txt) {
  const b = Utilities.computeHmacSha256Signature(txt, PropertiesService.getScriptProperties().getProperty('SEGREDO'));
  return Utilities.base64EncodeWebSafe(b);
}
function primeiroAcesso_(d) {
  if (usuarios_().length) return { ok: false, erro: 'O login do dono já foi criado. Use a tela de entrada normal.' };
  if (String(d.codigo || '').trim().toUpperCase() !== CODIGO_ATIVACAO) return { ok: false, erro: 'Código de ativação incorreto.' };
  const usuario = String(d.usuario || '').trim().toLowerCase();
  if (!/^[a-z0-9._-]{3,30}$/.test(usuario)) return { ok: false, erro: 'Usuário inválido (use letras, números, ponto ou traço, sem espaços).' };
  if (String(d.senha || '').length < 8) return { ok: false, erro: 'A senha precisa ter pelo menos 8 caracteres.' };
  salvarUsuario_(usuario, limpa_(d.nome || 'Dono', 60), 'dono', String(d.senha), true);
  registrar_(usuario, 'Criou o login de dono', '');
  return login_(usuario, d.senha);
}
function login_(usuario, senha) {
  usuario = String(usuario || '').trim().toLowerCase();
  const cache = CacheService.getScriptCache(), k = 'falhas_' + usuario;
  const falhas = Number(cache.get(k) || 0);
  if (falhas >= 5) return { ok: false, erro: 'Muitas tentativas. Espere 15 minutos.' };
  const u = usuarios_().find(x => x.usuario === usuario && x.ativo);
  if (!u || hash_(String(senha || ''), u.sal) !== u.senha_hash) {
    cache.put(k, String(falhas + 1), 900);
    Utilities.sleep(600);
    return { ok: false, erro: 'Usuário ou senha incorretos.' };
  }
  cache.remove(k);
  const exp = Date.now() + SESSAO_HORAS * 3600e3;
  const corpo = [u.usuario, u.cargo, exp].join('|');
  registrar_(u.usuario, 'Login', '');
  return { ok: true, token: corpo + '|' + assinatura_(corpo), usuario: u.usuario, nome: u.nome, cargo: u.cargo };
}
function sessao_(token) {
  const p = String(token || '').split('|');
  if (p.length !== 4) return null;
  const corpo = p.slice(0, 3).join('|');
  if (assinatura_(corpo) !== p[3] || Number(p[2]) < Date.now()) return null;
  const u = usuarios_().find(x => x.usuario === p[0] && x.ativo);
  if (!u) return null;
  return { usuario: u.usuario, nome: u.nome, cargo: u.cargo };
}
function usuarios_() {
  const sh = ss_().getSheetByName(ABA.usuarios);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues().map(l => ({
    usuario: String(l[0]).trim().toLowerCase(), nome: l[1], cargo: l[2], senha_hash: l[3], sal: l[4], ativo: String(l[5]) !== 'não', linha: 0
  }));
}
function salvarUsuario_(usuario, nome, cargo, senha, ativo) {
  const sh = ss_().getSheetByName(ABA.usuarios);
  const lista = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(l => String(l[0]).trim().toLowerCase()) : [];
  const i = lista.indexOf(usuario);
  if (i < 0) {
    const sal = Utilities.getUuid();
    sh.appendRow([usuario, nome, cargo, hash_(senha, sal), sal, ativo ? 'sim' : 'não', new Date()]);
  } else {
    const r = i + 2;
    sh.getRange(r, 2, 1, 2).setValues([[nome, cargo]]);
    sh.getRange(r, 6).setValue(ativo ? 'sim' : 'não');
    if (senha) { const sal = Utilities.getUuid(); sh.getRange(r, 4, 1, 2).setValues([[hash_(senha, sal), sal]]); }
  }
}
function listarUsuarios_() {
  return { ok: true, usuarios: usuarios_().map(u => ({ usuario: u.usuario, nome: u.nome, cargo: u.cargo, ativo: u.ativo })) };
}
function salvarUsuarioPainel_(d, s) {
  const usuario = String(d.usuario || '').trim().toLowerCase();
  if (!/^[a-z0-9._-]{3,30}$/.test(usuario)) throw new Error('Usuário inválido (use letras, números, ponto ou traço).');
  if (CARGOS.indexOf(d.cargo) < 0) throw new Error('Cargo inválido.');
  const existe = usuarios_().some(u => u.usuario === usuario);
  if (!existe && String(d.senha || '').length < 8) throw new Error('A senha precisa ter pelo menos 8 caracteres.');
  if (d.senha && String(d.senha).length < 8) throw new Error('A senha precisa ter pelo menos 8 caracteres.');
  if (usuario === s.usuario && (d.cargo !== 'dono' || d.ativo === false)) throw new Error('Você não pode tirar o seu próprio acesso de dono.');
  salvarUsuario_(usuario, limpa_(d.nome, 60), d.cargo, d.senha || '', d.ativo !== false);
  registrar_(s.usuario, existe ? 'Editou usuário' : 'Criou usuário', usuario + ' (' + d.cargo + ')');
  return listarUsuarios_();
}

function lerProdutos_(publico, cargo) {
  const sh = ss_().getSheetByName(ABA.produtos);
  const v = sh.getDataRange().getValues();
  const cab = v.shift().map(c => String(c).trim().toLowerCase());
  const campos = publico ? PUBLICOS : (cargo === 'dono' ? COL_PROD : COL_PROD.filter(c => c !== 'custo'));
  const produtos = v.filter(l => String(l[0]).trim() && String(l[cab.indexOf('nome')]).trim()).map(l => {
    const o = {}; campos.forEach(c => { const i = cab.indexOf(c); o[c] = i < 0 ? '' : l[i]; }); return o;
  });
  return { ok: true, produtos, atualizado: new Date().toISOString() };
}
function salvarProduto_(p, s) {
  const sh = ss_().getSheetByName(ABA.produtos);
  const v = sh.getDataRange().getValues();
  const cab = v[0].map(c => String(c).trim().toLowerCase());
  const nome = limpa_(p.nome, 80);
  if (!nome) throw new Error('Informe o nome do perfume.');
  const linha = p.linha === 'masculino' ? 'masculino' : 'feminino';
  let id = limpa_(p.id, 60);
  if (!id) id = (linha === 'masculino' ? 'm-' : 'f-') + nome.normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
  const reg = {
    id, linha, nome, familia: FAMILIAS.indexOf(p.familia) >= 0 ? p.familia : 'Floral',
    preco: numero_(p.preco), estoque: p.estoque === '' || p.estoque === null || p.estoque === undefined ? '' : Math.max(0, Math.round(numero_(p.estoque))),
    destaque: p.destaque ? 'sim' : 'não', ativo: p.ativo === false ? 'não' : 'sim', foto: limpa_(p.foto, 400),
    custo: p.custo === '' || p.custo === undefined ? '' : numero_(p.custo),
    estoque_min: p.estoque_min === '' || p.estoque_min === undefined ? '' : Math.max(0, Math.round(numero_(p.estoque_min)))
  };
  const linhaArr = cab.map(c => reg[c] !== undefined ? reg[c] : '');
  const idx = v.findIndex((l, i) => i > 0 && String(l[0]).trim() === id);
  if (idx > 0) {
    const antigo = v[idx];
    const mud = cab.filter((c, i) => reg[c] !== undefined && String(antigo[i]) !== String(reg[c])).map(c => `${c}: ${antigo[cab.indexOf(c)]} → ${reg[c]}`);
    sh.getRange(idx + 1, 1, 1, cab.length).setValues([linhaArr]);
    registrar_(s.usuario, 'Editou produto', nome + (mud.length ? ' · ' + mud.join('; ') : ''));
  } else {
    if (!p.novo) throw new Error('Produto não encontrado.');
    sh.appendRow(linhaArr);
    registrar_(s.usuario, 'Criou produto', nome);
  }
  return lerProdutos_(false, s.cargo);
}
function ajustarEstoque_(id, valor, modo, s) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = ss_().getSheetByName(ABA.produtos);
    const v = sh.getDataRange().getValues();
    const cab = v[0].map(c => String(c).trim().toLowerCase());
    const ci = cab.indexOf('estoque');
    const idx = v.findIndex((l, i) => i > 0 && String(l[0]).trim() === String(id));
    if (idx < 0) throw new Error('Produto não encontrado.');
    const atual = v[idx][ci] === '' ? 0 : Number(v[idx][ci]);
    const novo = modo === 'definir' ? Math.max(0, Math.round(numero_(valor))) : Math.max(0, atual + Math.round(numero_(valor)));
    sh.getRange(idx + 1, ci + 1).setValue(novo);
    registrar_(s.usuario, 'Estoque', v[idx][cab.indexOf('nome')] + ': ' + atual + ' → ' + novo);
  } finally { lock.releaseLock(); }
  return lerProdutos_(false, s.cargo);
}

function pastaFotos_() {
  try { return DriveApp.getFolderById(PASTA_FOTOS); } catch (e) {}
  const it = DriveApp.getFoldersByName('MyEssence — Fotos dos perfumes');
  return it.hasNext() ? it.next() : DriveApp.createFolder('MyEssence — Fotos dos perfumes');
}
function salvarFoto_(d, s) {
  const tipos = { 'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp' };
  const tipo = String(d.tipo || '');
  if (!tipos[tipo]) throw new Error('Envie uma imagem JPG, PNG ou WEBP.');
  const bytes = Utilities.base64Decode(String(d.base64 || ''));
  if (!bytes.length || bytes.length > 6 * 1024 * 1024) throw new Error('A foto precisa ter até 6 MB.');
  const nome = limpa_(d.nome || 'perfume', 60).replace(/[^\w\- ]+/g, '').trim() || 'perfume';
  const arq = pastaFotos_().createFile(Utilities.newBlob(bytes, tipo, nome + '-' + Date.now() + '.' + tipos[tipo]));
  arq.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  registrar_(s.usuario, 'Enviou foto', nome);
  return { ok: true, id: arq.getId(), url: 'https://drive.google.com/file/d/' + arq.getId() + '/view' };
}

function novoPedido_(d) {
  const num = numero_;
  const itens = Array.isArray(d.itens) ? d.itens.slice(0, 50) : [];
  const linhaItens = itens.map(i => `${num(i.qtd)}x ${limpa_(i.nome, 80)} (${limpa_(i.linha, 12)})`).join('\n');
  const qtd = itens.reduce((a, i) => a + num(i.qtd), 0);
  const ids = JSON.stringify(itens.map(i => ({ id: limpa_(i.id, 60), qtd: num(i.qtd) })));
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    ss_().getSheetByName(ABA.pedidos).appendRow([new Date(), limpa_(d.codigo, 20), linhaItens, qtd, num(d.subtotal), num(d.frete),
      limpa_(d.entrega, 40), limpa_(d.cep, 10), d.presente ? 'Sim' : 'Não', limpa_(d.mensagem, 240), num(d.total), 'Aguardando Pix', '', ids]);
  } finally { lock.releaseLock(); }
  return { ok: true };
}
function lerPedidos_(cargo) {
  const sh = ss_().getSheetByName(ABA.pedidos);
  if (sh.getLastRow() < 2) return { ok: true, pedidos: [] };
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, 14).getValues();
  const dinheiro = cargo === 'dono';
  const pedidos = v.filter(l => l[1]).map(l => {
    let ids = []; try { ids = JSON.parse(l[13] || '[]'); } catch (e) {}
    const o = { data: l[0] instanceof Date ? l[0].toISOString() : String(l[0]), codigo: l[1], descricao: String(l[2]), qtd: l[3], entrega: l[6], cep: String(l[7]), presente: l[8] === 'Sim', mensagem: String(l[9] || ''), status: l[11], estoqueBaixado: !!l[12], itens: ids };
    if (dinheiro) { o.subtotal = l[4]; o.frete = l[5]; o.total = l[10]; }
    return o;
  });
  return { ok: true, pedidos, dinheiro };
}

function mudarStatus_(codigo, status, s) {
  if (STATUS.indexOf(status) < 0) throw new Error('Status inválido.');
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = ss_().getSheetByName(ABA.pedidos);
    const n = sh.getLastRow();
    if (n < 2) throw new Error('Pedido não encontrado.');
    const cods = sh.getRange(2, 2, n - 1, 1).getValues().map(l => String(l[0]));
    const i = cods.indexOf(String(codigo));
    if (i < 0) throw new Error('Pedido não encontrado.');
    const row = i + 2, antes = sh.getRange(row, 12).getValue();
    sh.getRange(row, 12).setValue(status);
    const pagoAgora = ['Pago', 'Em separação', 'Enviado', 'Entregue'].indexOf(status) >= 0;
    if (pagoAgora && !sh.getRange(row, 13).getValue()) {
      let ids = []; try { ids = JSON.parse(sh.getRange(row, 14).getValue() || '[]'); } catch (e) {}
      const prod = ss_().getSheetByName(ABA.produtos);
      const v = prod.getDataRange().getValues();
      const ci = v[0].map(c => String(c).trim().toLowerCase()).indexOf('estoque');
      ids.forEach(({ id, qtd }) => {
        const k = v.findIndex((l, j) => j > 0 && l[0] === id);
        if (k < 0 || v[k][ci] === '' || v[k][ci] === null) return;
        prod.getRange(k + 1, ci + 1).setValue(Math.max(0, Number(v[k][ci]) - Number(qtd)));
      });
      sh.getRange(row, 13).setValue('✓ ' + Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM HH:mm'));
    }
    registrar_(s.usuario, 'Status do pedido', codigo + ': ' + antes + ' → ' + status);
  } finally { lock.releaseLock(); }
  return lerPedidos_(s.cargo);
}

function registrar_(usuario, acao, detalhe) {
  try { ss_().getSheetByName(ABA.log).appendRow([new Date(), usuario, acao, limpa_(detalhe, 500)]); } catch (e) {}
}
function lerLog_() {
  const sh = ss_().getSheetByName(ABA.log);
  const n = sh.getLastRow();
  if (n < 2) return { ok: true, log: [] };
  const ini = Math.max(2, n - 199);
  const v = sh.getRange(ini, 1, n - ini + 1, 4).getValues().reverse();
  return { ok: true, log: v.map(l => ({ data: l[0] instanceof Date ? l[0].toISOString() : String(l[0]), usuario: l[1], acao: l[2], detalhe: l[3] })) };
}

function limpa_(v, max) {
  let s = String(v == null ? '' : v).trim().slice(0, max || 500);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}
function numero_(v) {
  if (typeof v === 'number') return Math.round(v * 100) / 100;
  let t = String(v || '').replace(/[^\d,.-]/g, '');
  if (t.indexOf(',') >= 0) t = t.replace(/\./g, '').replace(',', '.');
  const n = Number(t);
  return isFinite(n) ? Math.round(n * 100) / 100 : 0;
}
function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
