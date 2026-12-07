'use strict';

const cfg = window.ENVIAR_CONFIG;
const GRAPH = 'https://graph.microsoft.com/v1.0';
const SCOPES = ['Files.ReadWrite'];
const LIMITE_SIMPLES = 4 * 1024 * 1024;     // acima disso usa sessão de upload
const PEDACO = 320 * 1024 * 16;             // 5 MiB; a Graph exige múltiplos de 320 KiB

const $ = (s) => document.querySelector(s);

let pca = null;
let conta = null;
let regras = null;
let arquivo = null;
let modoManual = false;
let pastaManual = '';
let destinoAtual = null;     // { pasta, nome } calculado a partir do formulário
let verificacao = 0;         // descarta respostas antigas da checagem de nome

// ---------- utilidades ----------

function slug(texto) {
  return (texto || '').normalize('NFD').replace(/[̀-ͯ]/g, '')
    .toLowerCase().trim().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '');
}

function nomeLivre(texto) {
  return (texto || '').trim().replace(/[\\/:*?"<>|#%]+/g, '-').replace(/\s+/g, ' ');
}

function extensao(nome) {
  const i = nome.lastIndexOf('.');
  return i > 0 ? nome.slice(i).toLowerCase() : '';
}

function juntar(...partes) {
  return partes.join('/').split('/').filter(Boolean).join('/');
}

// "a/b c" -> "/me/drive/root:/a/b%20c:" ; "" -> "/me/drive/root"
function rota(caminho) {
  const p = caminho.split('/').filter(Boolean).map(encodeURIComponent).join('/');
  return p ? `/me/drive/root:/${p}:` : '/me/drive/root';
}

function tamanho(bytes) {
  if (bytes < 1024) return bytes + ' B';
  if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(0) + ' KB';
  return (bytes / 1024 / 1024).toFixed(1) + ' MB';
}

function mostrarTela(qual) {
  $('#tela-login').classList.toggle('hidden', qual !== 'login');
  $('#tela-app').classList.toggle('hidden', qual !== 'app');
}

function status(html, tipo) {
  $('#status').innerHTML = html ? `<div class="msg ${tipo}">${html}</div>` : '';
}

function aviso(html, tipo) {
  $('#aviso').innerHTML = html ? `<div class="msg ${tipo}">${html}</div>` : '';
}

function escapar(s) {
  return String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
}

// ---------- login e Graph ----------

async function token() {
  try {
    const r = await pca.acquireTokenSilent({ scopes: SCOPES, account: conta });
    return r.accessToken;
  } catch (e) {
    if (e instanceof msal.InteractionRequiredAuthError) {
      await pca.acquireTokenRedirect({ scopes: SCOPES });
    }
    throw e;
  }
}

async function graph(caminho, opcoes = {}) {
  const t = await token();
  return fetch(GRAPH + caminho, {
    ...opcoes,
    headers: { Authorization: 'Bearer ' + t, ...(opcoes.headers || {}) },
  });
}

async function erroGraph(r) {
  let detalhe = '';
  try { detalhe = (await r.json()).error?.message || ''; } catch { /* corpo vazio */ }
  return new Error(`Erro ${r.status}${detalhe ? ': ' + detalhe : ''}`);
}

async function existe(caminho) {
  const r = await graph(rota(caminho) + '?$select=id');
  if (r.status === 404) return false;
  if (!r.ok) throw await erroGraph(r);
  return true;
}

async function garantirPasta(caminho) {
  if (!caminho || await existe(caminho)) return;
  const partes = caminho.split('/').filter(Boolean);
  let atual = '';
  for (const nome of partes) {
    const proximo = juntar(atual, nome);
    if (!(await existe(proximo))) {
      const r = await graph(rota(atual) + '/children', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ name: nome, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' }),
      });
      if (!r.ok && r.status !== 409) throw await erroGraph(r);
    }
    atual = proximo;
  }
}

async function carregarRegras() {
  const r = await graph(rota(cfg.regrasPath) + '?$select=id,@microsoft.graph.downloadUrl');
  if (r.status === 404) throw new Error(`Não achei ${cfg.regrasPath} no seu OneDrive.`);
  if (!r.ok) throw await erroGraph(r);
  const url = (await r.json())['@microsoft.graph.downloadUrl'];
  const conteudo = await fetch(url);
  if (!conteudo.ok) throw new Error('Não consegui baixar o arquivo de regras.');
  return conteudo.json();
}

async function enviarArquivo(file, pasta, nome, aoProgredir) {
  await garantirPasta(pasta);
  const alvo = juntar(pasta, nome);

  if (file.size <= LIMITE_SIMPLES) {
    const r = await graph(rota(alvo) + '/content?@microsoft.graph.conflictBehavior=fail', {
      method: 'PUT',
      headers: { 'Content-Type': file.type || 'application/octet-stream' },
      body: file,
    });
    if (!r.ok) throw await erroGraph(r);
    aoProgredir(1);
    return r.json();
  }

  const s = await graph(rota(alvo) + '/createUploadSession', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ item: { '@microsoft.graph.conflictBehavior': 'fail' } }),
  });
  if (!s.ok) throw await erroGraph(s);
  const { uploadUrl } = await s.json();

  for (let inicio = 0; inicio < file.size; inicio += PEDACO) {
    const fim = Math.min(inicio + PEDACO, file.size);
    const r = await fetch(uploadUrl, {
      method: 'PUT',
      headers: { 'Content-Range': `bytes ${inicio}-${fim - 1}/${file.size}` },
      body: file.slice(inicio, fim),
    });
    if (!r.ok) throw await erroGraph(r);
    aoProgredir(fim / file.size);
    if (fim === file.size) return r.json();
  }
}

// ---------- regras ----------

function tiposDaPessoa(pessoaId) {
  return regras.tipos.filter((t) => !t.pessoas || t.pessoas.includes('*') || t.pessoas.includes(pessoaId));
}

function pastaDoTipo(tipo, pessoaId) {
  let rel = tipo.pasta;
  if (rel && typeof rel === 'object') rel = rel[pessoaId] ?? rel['*'] ?? '';
  rel = rel || '';
  return rel.startsWith('/') ? juntar(rel) : juntar(regras.pessoas[pessoaId].base, rel);
}

// {campo} insere o valor; {-campo} insere "-valor" só se houver valor
function expandir(modelo, vars) {
  return modelo.replace(/\{(-?)(\w+)\}/g, (_, hifen, k) => {
    const v = vars[k] || '';
    return v ? (hifen ? '-' : '') + v : '';
  });
}

function obrigatorios(tipo, pessoaId) {
  const texto = pastaDoTipo(tipo, pessoaId) + ' ' + tipo.arquivo;
  return [...texto.matchAll(/\{(\w+)\}/g)].map((m) => m[1]);
}

function montarPessoas() {
  const sel = $('#pessoa');
  sel.innerHTML = Object.entries(regras.pessoas)
    .map(([id, p]) => `<option value="${escapar(id)}">${escapar(p.nome)}</option>`).join('');
  montarTipos();
}

function montarTipos() {
  const anterior = $('#tipo').value;
  const tipos = tiposDaPessoa($('#pessoa').value);
  $('#tipo').innerHTML = tipos.map((t) => `<option value="${escapar(t.id)}">${escapar(t.nome)}</option>`).join('');
  if (tipos.some((t) => t.id === anterior)) $('#tipo').value = anterior;
  montarCampos();
}

function tipoAtual() {
  return regras.tipos.find((t) => t.id === $('#tipo').value);
}

function montarCampos() {
  const tipo = tipoAtual();
  const valores = {};
  document.querySelectorAll('#campos [data-campo]').forEach((el) => { valores[el.dataset.campo] = el.value; });
  const hoje = new Date();
  const mesAtual = `${hoje.getFullYear()}-${String(hoje.getMonth() + 1).padStart(2, '0')}`;

  $('#campos').innerHTML = (tipo?.campos || []).map((c) => {
    if (c === 'mes') {
      return `<label for="c-mes">Mês de referência</label>
        <input type="month" id="c-mes" data-campo="mes" value="${escapar(valores.mes || mesAtual)}">`;
    }
    if (c === 'ano') {
      return `<label for="c-ano">Ano</label>
        <input type="number" id="c-ano" data-campo="ano" min="1990" max="2100" value="${escapar(valores.ano || hoje.getFullYear())}">`;
    }
    const rotulo = tipo.rotulos?.[c] || 'Descrição';
    return `<label for="c-${c}">${escapar(rotulo)}</label>
      <input type="text" id="c-${c}" data-campo="${c}" autocomplete="off" value="${escapar(valores[c] || '')}">`;
  }).join('');
  atualizarDestino();
}

function calcularDestino() {
  if (!arquivo) return { erro: 'Escolha um arquivo.' };
  const ext = extensao(arquivo.name);

  if (modoManual) {
    const nome = nomeLivre($('#nome-manual').value);
    if (!nome) return { pasta: pastaManual, erro: 'Digite o nome do arquivo.' };
    return { pasta: pastaManual, nome: nome + ext };
  }

  const tipo = tipoAtual();
  const pessoaId = $('#pessoa').value;
  const vars = { pessoa: pessoaId };
  document.querySelectorAll('#campos [data-campo]').forEach((el) => {
    const c = el.dataset.campo;
    if (c === 'mes') {
      const [ano, mes] = (el.value || '').split('-');
      vars.ano = ano || ''; vars.mes = mes || '';
    } else if (c === 'ano') {
      vars.ano = String(el.value || '');
    } else {
      vars[c] = slug(el.value);
    }
  });
  const faltando = obrigatorios(tipo, pessoaId).filter((k) => !vars[k]);
  const pasta = expandir(pastaDoTipo(tipo, pessoaId), vars);
  if (faltando.length) {
    const nomes = faltando.map((k) => tipo.rotulos?.[k] || k).join(', ');
    return { pasta, erro: `Preencha: ${nomes}.` };
  }
  return { pasta, nome: expandir(tipo.arquivo, vars) + ext };
}

async function nomeLivreNaPasta(pasta, nome) {
  if (!(await existe(juntar(pasta, nome)))) return nome;
  const ext = extensao(nome);
  const base = ext ? nome.slice(0, -ext.length) : nome;
  for (let i = 2; i < 50; i++) {
    const candidato = `${base}-${i}${ext}`;
    if (!(await existe(juntar(pasta, candidato)))) return candidato;
  }
  throw new Error('Muitos arquivos com o mesmo nome nessa pasta.');
}

async function atualizarDestino() {
  const d = calcularDestino();
  const minha = ++verificacao;
  destinoAtual = null;
  $('#destino .pasta').textContent = (d.pasta || '(raiz do OneDrive)').replace(/\/?$/, '/');
  $('#destino .nome').textContent = d.nome || '';
  $('#enviar').disabled = true;
  if (d.erro) { aviso(d.erro, 'warn'); return; }
  aviso('', '');

  try {
    const livre = await nomeLivreNaPasta(d.pasta, d.nome);
    if (minha !== verificacao) return;
    if (livre !== d.nome) {
      aviso(`Já existe <b>${escapar(d.nome)}</b> nessa pasta. O novo arquivo será salvo como <b>${escapar(livre)}</b>.`, 'warn');
      $('#destino .nome').textContent = livre;
    }
    destinoAtual = { pasta: d.pasta, nome: livre };
    $('#enviar').disabled = false;
  } catch (e) {
    if (minha === verificacao) aviso(escapar(e.message), 'error');
  }
}

// ---------- navegação manual ----------

async function abrirPasta(caminho) {
  pastaManual = caminho;
  const partes = caminho.split('/').filter(Boolean);
  $('#trilha').innerHTML = [`<button data-ir="">OneDrive</button>`]
    .concat(partes.map((p, i) => `<button data-ir="${escapar(partes.slice(0, i + 1).join('/'))}">${escapar(p)}</button>`))
    .join(' / ');
  $('#pastas').innerHTML = '<div class="vazio">Carregando…</div>';
  atualizarDestino();
  try {
    const r = await graph(rota(caminho) + '/children?$select=name,folder&$top=500&$orderby=name');
    if (!r.ok) throw await erroGraph(r);
    const itens = (await r.json()).value.filter((i) => i.folder);
    if (pastaManual !== caminho) return;
    $('#pastas').innerHTML = itens.length
      ? itens.map((i) => `<button data-ir="${escapar(juntar(caminho, i.name))}">📁 ${escapar(i.name)}</button>`).join('')
      : '<div class="vazio">Sem subpastas</div>';
  } catch (e) {
    $('#pastas').innerHTML = `<div class="vazio">${escapar(e.message)}</div>`;
  }
}

function alternarModo() {
  modoManual = !modoManual;
  $('#modo-regras').classList.toggle('hidden', modoManual);
  $('#modo-manual').classList.toggle('hidden', !modoManual);
  $('#alternar').textContent = modoManual ? 'Usar tipos de documento' : 'Escolher pasta manualmente';
  if (modoManual) {
    const d = calcularDestino();
    abrirPasta(d.pasta || '');
  } else {
    atualizarDestino();
  }
}

// ---------- arquivo e envio ----------

function escolherArquivo(file) {
  if (!file) return;
  arquivo = file;
  $('#drop-nome').textContent = file.name;
  $('#drop-info').textContent = tamanho(file.size);
  if (modoManual && !$('#nome-manual').value) {
    const ext = extensao(file.name);
    $('#nome-manual').value = ext ? file.name.slice(0, -ext.length) : file.name;
  }
  status('', '');
  atualizarDestino();
}

async function enviar() {
  if (!destinoAtual || !arquivo) return;
  const { pasta, nome } = destinoAtual;
  $('#enviar').disabled = true;
  $('#progresso').classList.remove('hidden');
  $('#progresso').value = 0;
  try {
    const item = await enviarArquivo(arquivo, pasta, nome, (p) => { $('#progresso').value = p; });
    status(`Enviado: <a href="${escapar(item.webUrl)}" target="_blank" rel="noopener">${escapar(juntar(pasta, nome))}</a>`, 'ok');
    arquivo = null;
    $('#arquivo').value = '';
    $('#drop-nome').textContent = 'Toque para escolher ou arraste o próximo arquivo';
    $('#drop-info').textContent = 'PDF, foto ou qualquer outro arquivo';
    document.querySelectorAll('#campos input[type=text]').forEach((el) => { el.value = ''; });
    if (modoManual) $('#nome-manual').value = '';
  } catch (e) {
    status('Falhou: ' + escapar(e.message), 'error');
  } finally {
    $('#progresso').classList.add('hidden');
    atualizarDestino();
  }
}

// ---------- início ----------

function ligarEventos() {
  $('#entrar').onclick = () => pca.loginRedirect({ scopes: SCOPES });
  $('#arquivo').onchange = (e) => escolherArquivo(e.target.files[0]);
  const drop = $('#drop');
  drop.ondragover = (e) => { e.preventDefault(); drop.classList.add('over'); };
  drop.ondragleave = () => drop.classList.remove('over');
  drop.ondrop = (e) => { e.preventDefault(); drop.classList.remove('over'); escolherArquivo(e.dataTransfer.files[0]); };
  $('#pessoa').onchange = montarTipos;
  $('#tipo').onchange = montarCampos;
  $('#campos').oninput = atualizarDestino;
  $('#nome-manual').oninput = atualizarDestino;
  $('#alternar').onclick = alternarModo;
  $('#trilha').onclick = (e) => { if (e.target.dataset.ir !== undefined) abrirPasta(e.target.dataset.ir); };
  $('#pastas').onclick = (e) => {
    const b = e.target.closest('button');
    if (b) abrirPasta(b.dataset.ir);
  };
  $('#enviar').onclick = enviar;
}

async function iniciar() {
  if (!cfg.clientId || cfg.clientId.startsWith('COLE')) {
    status('Falta o <code>clientId</code> em <code>config.js</code>. Veja o README.', 'error');
    return;
  }
  pca = new msal.PublicClientApplication({
    auth: {
      clientId: cfg.clientId,
      authority: 'https://login.microsoftonline.com/consumers',
      redirectUri: location.origin + location.pathname,
    },
    cache: { cacheLocation: 'localStorage' },
  });
  await pca.initialize();
  ligarEventos();

  const resposta = await pca.handleRedirectPromise();
  conta = resposta?.account || pca.getAllAccounts()[0] || null;
  if (!conta) { mostrarTela('login'); return; }
  pca.setActiveAccount(conta);
  $('#conta').textContent = conta.username;
  mostrarTela('app');

  try {
    regras = await carregarRegras();
  } catch (e) {
    status(escapar(e.message), 'error');
    return;
  }
  montarPessoas();
}

iniciar().catch((e) => status('Erro ao iniciar: ' + escapar(e.message), 'error'));
