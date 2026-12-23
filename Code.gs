const TZ = 'America/Sao_Paulo';
const CAB_ITEM = 'id codigo nome categoria descricao unidade qtd minimo marca serie situacao';
const TAB = {
  USUARIOS: 'id login nome salt hash',
  FUNCIONARIOS: 'id nome matricula cargo setor situacao',
  CLIENTES: 'id nome cnpj endereco contrato situacao',
  MATERIAIS: CAB_ITEM,
  FERRAMENTAS: CAB_ITEM,
  CAIXAS_INSTALADORES: 'id nome funcionarioId situacao',
  ITENS_CAIXAS: 'id caixaId itemId nome padrao atual',
  ENTREGAS: 'id protocolo data funcionarioId funcionario responsavel finalidade destino os tipo obs pdf opId',
  ITENS_ENTREGAS: 'id entregaId itemId codigo nome qtd unidade obs',
  ASSINATURAS: 'id entregaId arquivo data',
  MOVIMENTACOES_ESTOQUE: 'id data itemId nome tipo qtd saldo entregaId usuario',
  LOG_SISTEMA: 'id data usuario acao detalhe'
};
const DECLARACAO = 'Declaro que recebi os materiais, equipamentos e/ou ferramentas relacionados neste documento, conferi os itens e as respectivas quantidades e confirmo o recebimento nesta data, assumindo a responsabilidade pela guarda e utilização adequada dos itens recebidos, conforme as normas e procedimentos internos da empresa.';

function doGet() { return ContentService.createTextOutput('API Vegas no ar.'); }
function doPost(e) {
  let saida;
  try { const p = JSON.parse(e.postData.contents); saida = { ok: true, r: api(p.acao, p.token, p.d) }; }
  catch (err) { saida = { ok: false, erro: err.message }; }
  return ContentService.createTextOutput(JSON.stringify(saida)).setMimeType(ContentService.MimeType.JSON);
}

/** Execute UMA vez pelo editor. As senhas iniciais aparecem no registro de execução. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(TAB).forEach(n => {
    if (ss.getSheetByName(n)) return;
    const s = ss.insertSheet(n), h = TAB[n].split(' ');
    s.getRange(1, 1, s.getMaxRows(), h.length).setNumberFormat('@');
    s.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold');
    s.setFrozenRows(1);
  });
  if (ler_('USUARIOS').length) return;
  ['Juliana', 'Tiago'].forEach(nome => {
    const senha = Utilities.getUuid().slice(0, 10), salt = Utilities.getUuid();
    gravar_('USUARIOS', { login: nome.toLowerCase(), nome: nome, salt: salt, hash: hash_(senha, salt) });
    Logger.log(nome.toLowerCase() + ' -> senha: ' + senha);
  });
}

function hash_(senha, salt) {
  let v = salt + senha;
  for (let i = 0; i < 500; i++) v = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, v + salt, Utilities.Charset.UTF_8));
  return v;
}
function agora_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function aba_(n) { return SpreadsheetApp.getActive().getSheetByName(n); }
function ler_(n) {
  const v = aba_(n).getDataRange().getDisplayValues(), h = v.shift();
  return v.map((r, i) => h.reduce((o, k, j) => (o[k] = r[j], o), { _l: i + 2 })).filter(o => o.id);
}
function limpo_(v) { v = String(v == null ? '' : v); return /^[=+\-@]/.test(v) ? "'" + v : v; }
function gravar_(n, o) {
  const h = TAB[n].split(' '), s = aba_(n);
  o.id = o.id || Utilities.getUuid();
  const linha = o._l || s.getLastRow() + 1;
  s.getRange(linha, 1, 1, h.length).setNumberFormat('@').setValues([h.map(k => limpo_(o[k]))]);
  return o;
}
function log_(u, acao, detalhe) { gravar_('LOG_SISTEMA', { data: agora_(), usuario: u, acao: acao, detalhe: detalhe }); }
function exigir_(cond, msg) { if (!cond) throw new Error(msg); }

/** Única porta de entrada usada pelo navegador. */
function api(acao, token, d) {
  if (acao === 'login') return login_(d);
  const cache = CacheService.getScriptCache(), user = cache.get('t_' + token);
  exigir_(user, 'Sessão expirada. Entre novamente.');
  if (acao === 'sair') { cache.remove('t_' + token); return true; }
  if (acao === 'dados') return dados_();
  if (acao === 'pdf') {
    const e = ler_('ENTREGAS').find(x => x.id === d.id);
    exigir_(e, 'Entrega não encontrada.');
    return { nome: e.protocolo + '.pdf', b64: Utilities.base64Encode(DriveApp.getFileById(e.pdf).getBlob().getBytes()) };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    let r;
    if (acao === 'salvar') r = salvar_(d, user);
    else if (acao === 'itemCaixa') r = itemCaixa_(d, user);
    else if (acao === 'entregar') r = entregar_(d, user);
    else throw new Error('Ação inválida.');
    SpreadsheetApp.flush();
    return r;
  } finally { lock.releaseLock(); }
}

function login_(d) {
  const cache = CacheService.getScriptCache(), login = String(d.login).trim().toLowerCase();
  const erros = Number(cache.get('e_' + login) || 0);
  exigir_(erros < 5, 'Muitas tentativas. Aguarde 15 minutos.');
  const u = ler_('USUARIOS').find(x => x.login === login);
  if (!u || hash_(d.senha, u.salt) !== u.hash) {
    cache.put('e_' + login, String(erros + 1), 900);
    throw new Error('Usuário ou senha incorretos.');
  }
  const token = Utilities.getUuid();
  cache.put('t_' + token, u.nome, 21600);
  log_(u.nome, 'LOGIN', '');
  return { token: token, nome: u.nome };
}

function dados_() {
  const r = {};
  ['FUNCIONARIOS', 'CLIENTES', 'MATERIAIS', 'FERRAMENTAS', 'CAIXAS_INSTALADORES', 'ITENS_CAIXAS', 'ENTREGAS', 'ITENS_ENTREGAS'].forEach(n => r[n] = ler_(n));
  return r;
}

function salvar_(d, user) {
  const n = d.tabela, o = d.registro;
  exigir_(['FUNCIONARIOS', 'CLIENTES', 'MATERIAIS', 'FERRAMENTAS', 'CAIXAS_INSTALADORES'].includes(n), 'Cadastro inválido.');
  exigir_(String(o.nome || '').trim(), 'Informe o nome.');
  const lista = ler_(n);
  const chave = { FUNCIONARIOS: 'matricula', CLIENTES: 'nome', MATERIAIS: 'codigo', FERRAMENTAS: 'codigo', CAIXAS_INSTALADORES: 'funcionarioId' }[n];
  exigir_(String(o[chave] || '').trim(), 'Preencha o campo ' + chave + '.');
  exigir_(!lista.some(x => x.id !== o.id && x[chave].toLowerCase() === String(o[chave]).toLowerCase()), 'Já existe um registro com este(a) ' + chave + '.');
  const antigo = lista.find(x => x.id === o.id);
  o._l = antigo ? antigo._l : null;
  if (!antigo) o.id = '';
  const novo = gravar_(n, o);
  if (/MATERIAIS|FERRAMENTAS/.test(n) && (!antigo || antigo.qtd !== String(o.qtd)))
    gravar_('MOVIMENTACOES_ESTOQUE', { data: agora_(), itemId: novo.id, nome: o.nome, tipo: antigo ? 'AJUSTE' : 'CADASTRO', qtd: Number(o.qtd) - Number(antigo ? antigo.qtd : 0), saldo: o.qtd, usuario: user });
  log_(user, antigo ? 'EDITAR ' + n : 'CRIAR ' + n, antigo ? JSON.stringify(antigo) : o.nome);
  return true;
}

function itens_() {
  return ['MATERIAIS', 'FERRAMENTAS'].reduce((a, t) => a.concat(ler_(t).map(x => (x._t = t, x))), []);
}

function itemCaixa_(d, user) {
  const item = itens_().find(x => x.id === d.itemId);
  exigir_(item, 'Selecione um item.');
  const c = ler_('ITENS_CAIXAS').find(x => x.caixaId === d.caixaId && x.itemId === d.itemId) || { caixaId: d.caixaId, itemId: item.id, nome: item.nome };
  c.padrao = Number(d.padrao); c.atual = Number(d.atual);
  gravar_('ITENS_CAIXAS', c);
  log_(user, 'COMPOSIÇÃO CAIXA', d.caixaId + ' | ' + item.nome + ' padrão ' + c.padrao + ' atual ' + c.atual);
  return true;
}

function entregar_(d, user) {
  const repetida = ler_('ENTREGAS').find(x => x.opId === d.opId);
  if (repetida) return { id: repetida.id, protocolo: repetida.protocolo };
  const f = ler_('FUNCIONARIOS').find(x => x.id === d.funcionarioId && x.situacao === 'ativo');
  exigir_(f, 'Selecione um funcionário ativo.');
  exigir_(/^data:image\/png;base64,/.test(d.assinatura), 'A assinatura é obrigatória.');
  exigir_(d.itens && d.itens.length, 'Adicione ao menos um item.');
  let destino = 'Uso interno', caixa;
  if (d.finalidade === 'Cliente') {
    const c = ler_('CLIENTES').find(x => x.id === d.clienteId && x.situacao === 'ativo');
    exigir_(c, 'Selecione o cliente.'); destino = c.nome;
  }
  if (d.finalidade === 'Caixa') {
    caixa = ler_('CAIXAS_INSTALADORES').find(x => x.funcionarioId === f.id && x.situacao === 'ativo');
    exigir_(caixa, 'Este funcionário não tem caixa ativa.'); destino = caixa.nome;
  }
  const todos = itens_(), usados = {};
  const itens = d.itens.map(i => {
    const x = todos.find(t => t.id === i.itemId), q = Number(i.qtd);
    exigir_(x && q > 0, 'Item ou quantidade inválida.');
    exigir_(!usados[x.id], x.nome + ' está repetido na lista.'); usados[x.id] = 1;
    exigir_(x.situacao === 'disponivel', x.nome + ' não está disponível.');
    exigir_(!x.serie || q === 1, x.nome + ' tem patrimônio/série: entregue 1 unidade.');
    exigir_(q <= Number(x.qtd), 'Estoque insuficiente de ' + x.nome + ' (saldo ' + x.qtd + ').');
    return { x: x, q: q, obs: i.obs };
  });

  const data = agora_(), id = Utilities.getUuid();
  const protocolo = 'VG-' + data.replace(/\D/g, '') + '-' + id.slice(0, 4).toUpperCase();
  const e = { id: id, protocolo: protocolo, data: data, funcionarioId: f.id, funcionario: f.nome, responsavel: user, finalidade: d.finalidade, destino: destino, os: d.os, tipo: d.finalidade === 'Caixa' ? d.tipo : 'entrega', obs: d.obs, opId: d.opId };

  // Arquivos primeiro: se o Drive falhar, nada é lançado na planilha.
  const pasta = pasta_();
  const assinatura = pasta.createFile(Utilities.newBlob(Utilities.base64Decode(d.assinatura.split(',')[1]), 'image/png', protocolo + '-assinatura.png'));
  e.pdf = pasta.createFile(comprovante_(e, itens, d.assinatura)).getId();

  gravar_('ENTREGAS', e);
  gravar_('ASSINATURAS', { entregaId: id, arquivo: assinatura.getUrl(), data: data });
  itens.forEach(({ x, q, obs }) => {
    x.qtd = Number(x.qtd) - q;
    if (x.serie) x.situacao = 'entregue';
    gravar_(x._t, x);
    gravar_('ITENS_ENTREGAS', { entregaId: id, itemId: x.id, codigo: x.codigo, nome: x.nome, qtd: q, unidade: x.unidade, obs: obs });
    gravar_('MOVIMENTACOES_ESTOQUE', { data: data, itemId: x.id, nome: x.nome, tipo: 'SAIDA', qtd: -q, saldo: x.qtd, entregaId: id, usuario: user });
    if (caixa) {
      const c = ler_('ITENS_CAIXAS').find(y => y.caixaId === caixa.id && y.itemId === x.id) || { caixaId: caixa.id, itemId: x.id, nome: x.nome, padrao: q, atual: 0 };
      c.atual = Number(c.atual) + (e.tipo === 'substituição' ? 0 : q);
      if (e.tipo === 'substituição' && !c.id) c.atual = q;
      gravar_('ITENS_CAIXAS', c);
    }
  });
  log_(user, 'ENTREGA', protocolo);
  return { id: id, protocolo: protocolo };
}

function pasta_() {
  const p = PropertiesService.getScriptProperties(), id = p.getProperty('PASTA');
  if (id) return DriveApp.getFolderById(id);
  const nova = DriveApp.createFolder('Vegas - Comprovantes');
  p.setProperty('PASTA', nova.getId());
  return nova;
}

function comprovante_(e, itens, assinatura) {
  const s = v => String(v || '').replace(/[&<>"]/g, c => '&#' + c.charCodeAt(0) + ';');
  const linhas = itens.map(i => `<tr><td>${s(i.x.codigo)}</td><td>${s(i.x.nome)} ${s(i.x.serie)}</td><td>${i.q} ${s(i.x.unidade)}</td><td>${s(i.obs)}</td></tr>`).join('');
  const html = `<body style="font-family:Arial;font-size:12px"><h2>VEGAS SEGURANÇA E TECNOLOGIA PREVENTIVA LTDA</h2>
  <h3>Termo de recebimento ${e.protocolo}</h3>
  <p>Data: ${e.data}<br>Funcionário: ${s(e.funcionario)}<br>Entregue por: ${s(e.responsavel)}<br>
  Finalidade: ${s(e.finalidade)} (${s(e.tipo)}) - ${s(e.destino)}<br>OS/serviço: ${s(e.os)}<br>Observações: ${s(e.obs)}</p>
  <table border="1" cellpadding="5" style="border-collapse:collapse;width:100%"><tr><th>Código</th><th>Item</th><th>Qtd.</th><th>Obs.</th></tr>${linhas}</table>
  <p>${DECLARACAO}</p><img src="${assinatura}" width="300"><br>_______________________________<br>${s(e.funcionario)}</body>`;
  return Utilities.newBlob(html, 'text/html').getAs('application/pdf').setName(e.protocolo + '.pdf');
}
