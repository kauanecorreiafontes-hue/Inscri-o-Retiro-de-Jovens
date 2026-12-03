// Planilha: "Inscrições – Retiro de Jovens 2027 · Venha o Teu Reino"
// Planilha de controle: https://docs.google.com/spreadsheets/d/1n-t12VKwjlaRVgAY2p1Yo0L54HuC5pnRCd9XD4GobDg
const PLANILHA_ID = '1n-t12VKwjlaRVgAY2p1Yo0L54HuC5pnRCd9XD4GobDg';
const ABA = 'Inscricoes';
const ABA_IGREJAS = 'Igrejas';
const ABA_PIX = 'Pix';
const ABA_DUVIDAS = 'Duvidas';
const ABA_EXCLUIDAS = 'Excluídas';
// Pasta do Drive onde ficam os comprovantes Pix
const PASTA_COMPROVANTES = '1TcjHiQtNRPy7XYvPbEnKpuvJp0RyFpl6';  // Drive › Retiro Venha o Teu Reino 2027 › Comprovantes Pix

// ── Configurações do retiro ──────────────────────────────
// Lotes: o valor depende da DATA DA INSCRIÇÃO (fuso de São Paulo).
// "ate" = último dia do lote. Depois do último lote, as inscrições fecham.
const LOTES = [
  { nome: 'Dezembro', ate: '2026-12-31', preco: 260 },
  { nome: 'Janeiro',  ate: '2027-01-31', preco: 280 },
  { nome: 'Fevereiro', ate: '2027-02-05', preco: 300 }
];
// Vagas no ALOJAMENTO por sexo (não aparecem na página). Barraca não tem limite.
// Os limites são lidos da aba Resumo (células azuis); estes valores só valem se a leitura falhar.
const ALOJAMENTO = { Feminino: 108, Masculino: 60 };

function limitesAlojamento() {
  const ss = SpreadsheetApp.openById(PLANILHA_ID);
  const ler = (nome, padrao) => {
    try { const v = Number(ss.getRangeByName(nome).getValue()); return v >= 0 && v !== '' ? v : padrao; }
    catch (e) { return padrao; }
  };
  return { Feminino: ler('LIMITE_ALOJAMENTO_FEMININO', ALOJAMENTO.Feminino),
           Masculino: ler('LIMITE_ALOJAMENTO_MASCULINO', ALOJAMENTO.Masculino) };
}
const IDADE_MIN = 12;        // quem faz a inscrição; crianças de até 11 vão junto com um adulto
const IDADE_MAX = 120;       // sem limite de idade máxima

// Crianças (até 11 anos, inscritas junto com o responsável; dividem a cama e não ocupam vaga no alojamento)
//   até 5 anos: grátis · 6 a 9 anos: meia · 10 e 11 anos: inteira
const CRIANCA_IDADE_MAX = 11;

// Ônibus: adicional por pessoa (quem se inscreve + cada criança). Com ônibus, só Pix.
const ONIBUS_PRECO = 40;
const IMAGEM_OPCOES = ['Autorizo', 'Não autorizo'];
function precoCrianca(idade, preco) {
  if (idade <= 5) return { tipo: 'Grátis', valor: 0 };
  if (idade <= 9) return { tipo: 'Meia', valor: Math.round(preco / 2) };
  return { tipo: 'Inteira', valor: preco };
}
const DATA_RETIRO = new Date(2027, 1, 5);  // 05/02/2027 (mês começa em 0): idade calculada nesta data
const HOSPEDAGENS = ['Alojamento', 'Barraca'];
const FORMAS = ['Pix'];   // por enquanto só Pix (para voltar o cartão: ['Pix', 'Cartão de crédito'])
// Igrejas padrão (usadas se a aba "Igrejas" estiver vazia)
const IGREJAS_PADRAO = [
  'Igreja do Nazareno - Colônia dos Castelhanos',
  'Igreja do Nazareno - Colombo',
  'Igreja do Nazareno - Xaxim',
  'Igreja do Nazareno - Jd Itiberê',
  'Igreja do Nazareno - Capão Raso',
  'Igreja do Nazareno - Ágape',
  'Igreja do Nazareno - Boqueirão',
  'Igreja do Nazareno - Bairro Novo',
  'Igreja do Nazareno - São José dos Pinhais (PIN)',
  'Igreja do Nazareno - Piraquara',
  'Igreja do Nazareno - Itapoá',
  'Igreja do Nazareno - Solitude',
  'Igreja do Nazareno - Quatro Barras',
  'Igreja do Nazareno - Conect Church',
  'Igreja do Nazareno - Jd das Américas',
  'Igreja do Nazareno - Arena'
];

// Chave Pix padrão (usada se a aba "Pix" estiver vazia)
const PIX_PADRAO = [{ tipo: 'E-mail', chave: 'jnicuritiba@gmail.com', recebedor: 'JNI Curitiba' }];

const CABECALHO = ['Data inscrição', 'Nome', 'Nascimento', 'Idade', 'Sexo', 'WhatsApp', 'E-mail',
  'Igreja', 'Hospedagem', 'Crianças', 'Qtd crianças', 'Ônibus', 'Alergias / restrições', 'Medicamentos',
  'Responsável', 'WhatsApp responsável', 'Autorização', 'LGPD', 'Uso de imagem', 'Lote', 'Valor',
  'Pagamento', 'Chave Pix', 'Comprovante', 'E-mail de confirmação'];

// Abre a página de inscrição (link do App da Web).
// ?acao=igrejas | pix | vagas devolvem JSON (para HTML hospedado fora).
function doGet(e) {
  const acao = e && e.parameter && e.parameter.acao;
  const json = obj => ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
  if (acao === 'igrejas') return json(listarIgrejas());
  if (acao === 'pix') return json(listarPix());
  if (acao === 'config') return json(configuracao());
  // Painel de controle da organização: .../exec?painel=1
  if (e && e.parameter && e.parameter.painel !== undefined) {
    return HtmlService.createHtmlOutputFromFile('Painel')
      .setTitle('Painel · Retiro Venha o Teu Reino')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Inscrição · Retiro de Jovens 2027 · Venha o Teu Reino')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// Recebe envios quando o HTML está hospedado em outro site
function doPost(e) {
  try {
    const r = e.parameter.acao === 'duvida' ? enviarDuvida(e.parameter) : registrar(e.parameter);
    return ContentService.createTextOutput(JSON.stringify(r))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, erro: String(err.message || err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// Configurações que a página precisa mostrar (preço, lotes, vagas…)
function configuracao() {
  const lote = loteAtual();
  return {
    preco: lote ? lote.preco : null, lote: lote ? lote.nome : null, encerrado: !lote,
    lotes: LOTES, onibus: ONIBUS_PRECO, hospedagens: HOSPEDAGENS, formas: FORMAS,
    idadeMin: IDADE_MIN, idadeMax: IDADE_MAX,
    dataRetiro: Utilities.formatDate(DATA_RETIRO, 'America/Sao_Paulo', 'yyyy-MM-dd'),
    igrejas: listarIgrejas(), pix: listarPix(), alojamento: alojamentoLivre()
  };
}

// Lote válido hoje (ou null se as inscrições já encerraram)
function loteAtual() {
  const hoje = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy-MM-dd');
  for (let i = 0; i < LOTES.length; i++) {
    if (hoje <= LOTES[i].ate) return LOTES[i];
  }
  return null;
}

// Lê os nomes da aba "Igrejas" (coluna A, a partir da linha 2)
function listarIgrejas() {
  const aba = SpreadsheetApp.openById(PLANILHA_ID).getSheetByName(ABA_IGREJAS);
  if (!aba || aba.getLastRow() < 2) return IGREJAS_PADRAO;
  const lista = aba.getRange(2, 1, aba.getLastRow() - 1, 1).getValues()
    .map(l => String(l[0]).trim())
    .filter(n => n && !/^outr[oa]/i.test(n));   // "Outra" já existe na página
  return lista.length ? lista : IGREJAS_PADRAO;
}

// Lê as chaves da aba "Pix" (A: tipo, B: chave, C: recebedor; a partir da linha 2)
function listarPix() {
  const aba = SpreadsheetApp.openById(PLANILHA_ID).getSheetByName(ABA_PIX);
  if (!aba || aba.getLastRow() < 2) return PIX_PADRAO;
  const lista = aba.getRange(2, 1, aba.getLastRow() - 1, 3).getDisplayValues()
    .map(l => ({ tipo: l[0].trim(), chave: l[1].trim(), recebedor: l[2].trim() }))
    .filter(p => p.chave);
  return lista.length ? lista : PIX_PADRAO;
}

// Próxima linha livre olhando a coluna B (Nome). Não usa getLastRow(), porque
// as caixinhas de seleção contam como "preenchidas" e empurrariam a gravação para o fim da aba.
function proximaLinha(aba, colNome) {
  const n = aba.getLastRow();
  if (n < 2) return 2;
  const nomes = aba.getRange(2, colNome || 2, n - 1, 1).getValues();
  for (let i = nomes.length - 1; i >= 0; i--) {
    if (String(nomes[i][0]).trim() !== '') return i + 3;
  }
  return 2;
}

// Conta quantos de cada sexo já estão no alojamento
function contarAlojamento(aba) {
  const n = aba.getLastRow() - 1;
  const cont = { Feminino: 0, Masculino: 0 };
  if (n < 1) return cont;
  const cSexo = CABECALHO.indexOf('Sexo') + 1, cHosp = CABECALHO.indexOf('Hospedagem') + 1;
  const sexo = aba.getRange(2, cSexo, n, 1).getValues();
  const hosp = aba.getRange(2, cHosp, n, 1).getValues();
  for (let i = 0; i < n; i++) {
    if (hosp[i][0] === 'Alojamento' && cont.hasOwnProperty(sexo[i][0])) cont[sexo[i][0]]++;
  }
  return cont;
}

// Só diz se ainda há vaga (true/false) – a quantidade não vai para a página
function alojamentoLivre() {
  const aba = SpreadsheetApp.openById(PLANILHA_ID).getSheetByName(ABA);
  const cont = aba ? contarAlojamento(aba) : { Feminino: 0, Masculino: 0 };
  const lim = limitesAlojamento();
  return { Feminino: cont.Feminino < lim.Feminino, Masculino: cont.Masculino < lim.Masculino };
}

// Idade na data do retiro
function calcularIdade(nasc) {
  let idade = DATA_RETIRO.getFullYear() - nasc.getFullYear();
  const m = DATA_RETIRO.getMonth() - nasc.getMonth();
  if (m < 0 || (m === 0 && DATA_RETIRO.getDate() < nasc.getDate())) idade--;
  return idade;
}

// Formata WhatsApp: só números, com DDD (10 ou 11 dígitos)
function formatarZap(valor, rotulo) {
  const zap = String(valor || '').replace(/\D/g, '');
  if (zap.length < 10 || zap.length > 11) throw new Error(rotulo + ' inválido');
  return '(' + zap.slice(0, 2) + ') ' + zap.slice(2, zap.length - 4) + '-' + zap.slice(-4);
}

// Salva o comprovante no Drive e devolve o link
function salvarComprovante(arq, nome) {
  if (!arq || !arq.dados) throw new Error('Envie o comprovante do Pix');
  const porExt = { jpg: 'image/jpeg', jpeg: 'image/jpeg', png: 'image/png', webp: 'image/webp',
                   heic: 'image/heic', heif: 'image/heif', pdf: 'application/pdf' };
  const ext = (String(arq.nome || '').match(/\.([a-z0-9]{2,5})$/i) || ['', ''])[1].toLowerCase();
  let tipo = String(arq.tipo || '').toLowerCase();
  // Celulares às vezes mandam o arquivo sem tipo: descobre pela extensão
  if (!tipo || tipo === 'application/octet-stream') tipo = porExt[ext] || 'image/jpeg';
  if (!/^image\//.test(tipo) && tipo !== 'application/pdf') throw new Error('Comprovante deve ser imagem ou PDF');
  const bytes = Utilities.base64Decode(arq.dados);
  if (bytes.length > 10 * 1024 * 1024) throw new Error('Comprovante maior que 10 MB');
  const data = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy-MM-dd HH.mm');
  const blob = Utilities.newBlob(bytes, tipo, data + ' - ' + nome.replace(/[\\/:*?"<>|]/g, '') + (ext ? '.' + ext : ''));
  return DriveApp.getFolderById(PASTA_COMPROVANTES).createFile(blob).getUrl();
}

// Grava uma linha na planilha
function registrar(dados) {
  const lote = loteAtual();
  if (!lote) throw new Error('As inscrições estão encerradas');
  const txt = (v, max) => String(v || '').trim().slice(0, max);

  const nome = txt(dados.nome, 120);
  const igreja = txt(dados.igreja, 120);
  if (nome.length < 2 || igreja.length < 2) throw new Error('Dados incompletos');

  // Data de nascimento (aaaa-mm-dd, vem do <input type="date">)
  const partes = String(dados.nascimento || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!partes) throw new Error('Data de nascimento inválida');
  const nasc = new Date(+partes[1], +partes[2] - 1, +partes[3]);
  const idade = calcularIdade(nasc);
  if (idade < IDADE_MIN)
    throw new Error('Crianças de até ' + CRIANCA_IDADE_MAX + ' anos são inscritas junto com o responsável');
  if (idade > IDADE_MAX) throw new Error('Data de nascimento inválida');

  const sexo = txt(dados.sexo, 20);
  if (['Masculino', 'Feminino'].indexOf(sexo) < 0) throw new Error('Informe o sexo');

  const zapFmt = formatarZap(dados.whatsapp, 'WhatsApp');

  const email = txt(dados.email, 120).toLowerCase();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email)) throw new Error('E-mail inválido');

  const hospedagem = txt(dados.hospedagem, 20);
  if (HOSPEDAGENS.indexOf(hospedagem) < 0) throw new Error('Escolha alojamento ou barraca');

  // Crianças que vão com o responsável: lista [{nome, nascimento: 'aaaa-mm-dd'}]
  let criancas = dados.criancas || [];
  if (typeof criancas === 'string') { try { criancas = JSON.parse(criancas); } catch (err) { criancas = []; } }
  criancas = (Array.isArray(criancas) ? criancas : []).slice(0, 8).map(c => {
    const n = txt(c.nome, 100);
    const p = String(c.nascimento || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (n.length < 2) throw new Error('Informe o nome de cada criança');
    if (!p) throw new Error('Data de nascimento inválida para ' + n);
    const id = calcularIdade(new Date(+p[1], +p[2] - 1, +p[3]));
    if (id < 0) throw new Error('Data de nascimento inválida para ' + n);
    if (id > CRIANCA_IDADE_MAX) throw new Error(n + ' terá ' + id + ' anos: a partir de 12 anos é preciso fazer uma inscrição própria');
    const pc = precoCrianca(id, lote.preco);
    return { nome: n, idade: id, tipo: pc.tipo, valor: pc.valor };
  });
  if (criancas.length && idade < 18) throw new Error('Só maiores de 18 anos podem inscrever crianças');
  // Ônibus
  const onibus = txt(dados.onibus, 5);
  if (['Sim', 'Não'].indexOf(onibus) < 0) throw new Error('Responda se vai de ônibus');
  const pessoasOnibus = onibus === 'Sim' ? 1 + criancas.length : 0;
  const valorOnibus = pessoasOnibus * ONIBUS_PRECO;
  const textoOnibus = onibus === 'Sim'
    ? 'Sim – ' + pessoasOnibus + (pessoasOnibus === 1 ? ' pessoa' : ' pessoas') + ' – R$ ' + valorOnibus : 'Não';

  // Termos
  const lgpdOk = dados.lgpd === true || dados.lgpd === 'true';
  if (!lgpdOk) throw new Error('É preciso concordar com o termo de proteção de dados (LGPD)');
  const imagem = txt(dados.imagem, 20);
  if (IMAGEM_OPCOES.indexOf(imagem) < 0) throw new Error('Responda sobre o uso de imagem');

  const valorTotal = lote.preco + criancas.reduce((s, c) => s + c.valor, 0) + valorOnibus;
  const textoCriancas = criancas.map(c => c.nome + ' – ' + c.idade + (c.idade === 1 ? ' ano' : ' anos') + ' – ' +
    c.tipo + (c.valor ? ' R$ ' + c.valor : '')).join('\n');

  const alergias = txt(dados.alergias, 300);
  const medicamentos = txt(dados.medicamentos, 300);

  // Menores de 18: responsável + autorização obrigatórios
  let responsavel = '', zapResp = '', autorizacao = '';
  if (idade < 18) {
    responsavel = txt(dados.responsavel, 120);
    if (responsavel.length < 2) throw new Error('Informe o nome do responsável');
    zapResp = formatarZap(dados.whatsappResponsavel, 'WhatsApp do responsável');
    const ok = dados.autorizacao === true || dados.autorizacao === 'true' || dados.autorizacao === 'on';
    if (!ok) throw new Error('É preciso a autorização do responsável');
    autorizacao = 'Sim';
  }

  const pagamento = txt(dados.pagamento, 40);
  if (FORMAS.indexOf(pagamento) < 0) throw new Error('Forma de pagamento inválida');
  if (dados.onibus === 'Sim' && pagamento !== 'Pix') throw new Error('Com ônibus, o pagamento é somente por Pix');

  // Pix: chave escolhida + comprovante (obrigatório)
  let chavePix = '', linkComprovante = '', comprovanteFalhou = false;
  if (pagamento === 'Pix') {
    const chaves = listarPix().map(p => p.chave);
    chavePix = txt(dados.chavePix, 200);
    if (chaves.length && chaves.indexOf(chavePix) < 0) throw new Error('Selecione a chave Pix');
    let arq = dados.comprovante;
    if (typeof arq === 'string') { try { arq = JSON.parse(arq); } catch (err) { arq = null; } }
    if (!arq || !arq.dados) throw new Error('Anexe o comprovante do Pix');
    // Se o Drive falhar, a inscrição NÃO se perde: grava o motivo no lugar do link
    try {
      linkComprovante = salvarComprovante(arq, nome);
    } catch (err) {
      console.error('Falha ao salvar comprovante de ' + nome + ': ' + err);
      linkComprovante = 'NÃO SALVO – pedir pelo WhatsApp (' + String(err.message || err).slice(0, 150) + ')';
      comprovanteFalhou = true;
    }
  }

  let aba, linha;
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    aba = SpreadsheetApp.openById(PLANILHA_ID).getSheetByName(ABA);
    // Confere a vaga no alojamento dentro do lock, para não passar do limite
    if (hospedagem === 'Alojamento' && contarAlojamento(aba)[sexo] >= limitesAlojamento()[sexo])
      throw new Error('As vagas do alojamento ' + (sexo === 'Feminino' ? 'feminino' : 'masculino') +
                      ' acabaram. Escolha a opção barraca.');
    // Evita que um texto começando com "=" vire fórmula
    const limpo = s => /^[=+\-@]/.test(s) ? "'" + s : s;
    linha = proximaLinha(aba);
    const novaLinha = [new Date(), limpo(nome), nasc, idade, sexo, zapFmt, email, limpo(igreja),
                   hospedagem, limpo(textoCriancas), criancas.length, textoOnibus, limpo(alergias), limpo(medicamentos),
                   limpo(responsavel), zapResp, autorizacao, 'Aceito', imagem, lote.nome, valorTotal,
                   pagamento, limpo(chavePix), linkComprovante, 'enviando…'];
    aba.getRange(linha, 1, 1, novaLinha.length).setValues([novaLinha]);
  } finally {
    lock.releaseLock();
  }

  // E-mail automático (se falhar, a inscrição continua valendo)
  let emailEnviado = false;
  try {
    enviarEmailConfirmacao({ nome: nome, email: email, igreja: igreja, hospedagem: hospedagem,
      lote: lote, pagamento: pagamento, comprovanteFalhou: comprovanteFalhou, menor: idade < 18,
      criancas: criancas, valorTotal: valorTotal, onibus: onibus, valorOnibus: valorOnibus, imagem: imagem });
    emailEnviado = true;
    aba.getRange(linha, CABECALHO.length).setValue('Enviado');
  } catch (err) {
    console.error('Falha ao enviar e-mail para ' + email + ': ' + err);
    aba.getRange(linha, CABECALHO.length).setValue('ERRO – ' + String(err.message || err).slice(0, 120));
  }
  return { ok: true, comprovanteFalhou: comprovanteFalhou, idade: idade, preco: valorTotal, lote: lote.nome,
           criancas: criancas.length,
           emailEnviado: emailEnviado };
}

// ── E-mail de confirmação ────────────────────────────────
const EMAIL_RESPOSTA = 'jnicuritiba@gmail.com';   // respostas do participante vão para cá
const LINK_MAPA = 'https://maps.app.goo.gl/1wvcChhbgks6TPSj8';
const TITULO_EMAIL_B64 = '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x17zzzzzzzzzzzzzzzzzzzzzzzzz3cUsrP3zjvzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzziOm13zzzxS+5zLPf/8A7zz285zzw8/z38888897z0888885864x8888888883MN88i88+AsY18f3y99dc1y8sy/08v2428888sfte888oHd8d9OZ98888887M8884S8/wCF/PufKlg/PPPLH9PKe1vPLP8ArTzzzyx7zzyy3zzzzzvzzzzzzz7HzzzzQTTk3zzMnzxYPzzzzy7zymtbzyti9Xzzzzyjzzkrzzzzzzz3fr3zzyvbzzztr52zzztVfzxYPzzzzzzzymtbzyuxP7nzzzyrzz2vzzzzzzzxX/vzzy/zzzmh/wCn985Mu988WD8888g888prW88r89090888q84/o88888888s3N888Y/wAICFlfv/8ANbn3zzxYMwxzV3zzymVfzyvzwnw/3zyrzleHzzzzzzzyzz3zzzwyy727qQobH7zzzzxYPzzw/rzzy8T/AM8r8889/a88q8oVP8888888882r8888888wek889/c84f8APFg/PPPLfPPOX4dPK/PPLHrlPKvKdedPPPPPPPPF6PPPPPPPF6nPKfZ/PK9vPFg/NPPPPPPPokX/ACvzzzrL3/yrzzP/AF88888888/2888885mne8/Ws+84a888WDr1R88800TYw33u888/Zl16o88Y/J18888888LV1P8APOPe/vPOq/8Az1BzzzlYOy0Hzyrd9l/GVsbzy+1ZWjKjzzzf8zTzzzzyD/yjXzi6VzzzzmvzBd7zy2BU3vMbjjeQRNL1PRLjzxCZzyxvTzzz7Cznzz+M3zzwr6f3zzzzy18/7zzzy62R46OaWxqz9lcjqCbT4vknXx+Bzzzzw2of5437zzzzzzzzzzzzzzzzzzzzyyz/AM9+zMb5Hr0k+XtT8REuLP6MJ8888888888888888888888888888888888QdU92Mj5oH0Ikx84bOOBS8bXNk88888888888888888888888888888888885CniuSrFUqzyoKZ/qvxZfRCFte8888888888888888888888888888888888FD1aCL2Hl/p4tIMd34JnLavHFf8888888888888888888888888888888888cUEd1dHAyWqFyfFCnIji5nVjgH88888888888888888888888888888888887j4QppcfAHTNgLU0jQ9HHIpIHV8888888888888888888888888888888yWW/qOIeaQ2fQvqk28jrkLTQHm1CP8888888888888888888888888888888NHby/fco0xuujbMuf6mW0F+3GToCq888888888888888888888888888888sS9b090AKU616YoXm1JEGsDVfcvgtWJ1/888888888888888888888888888iECS8fyM2R01U1dP8zTv523xhN5kOubpQ088888888888888888888888888ogBZOuCe9EBt4CJNiTE6fU2czOlYJGRrUt88888888888888888888888888RPSASPhB7GSNjAxDmSvTar4Bdxrd8z7JJu88888888888888888888888888/tv8AaZEEVwKFDl5SQ2fs3owQge0+TqjPePPPPPPPPPPPPPPPPPPPPPPPPPPPPPOVYB3WW4jv0jqLcLHa2KwuGpvtHjmSuvPPPPPPPPPPPPPPPPPPPPPPPPPPPPPL6feoTJr0lTV50hjUNEzywmBh4+7NNvPPPPPPPPPPPPPPPPPPPPPPPPPPPPPPL/D9uZXjArDfH1xQClpdMnhfDDL/ADzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzseNXh6lBdyy8IL102WrTzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzxzL74zzzzzzzywlST0xzzzzzzzzzzzzzzzzzzzz/xAAqEQEAAgACCQUAAwEAAAAAAAABABEhMRBBUWFxscHR8CCBkaHhMEBQ8f/aAAgBAwEBPxD+pargQsnBilAGLFlNG+DK6dkvMVQ1xrvNSFuvqTGS6aj5KlaoSeSzzDtByoOi0ihHUv6mfgM9DCpTU1F++0HVYBt+53mJOBqziFMO8qV/hqAoalyalIQo2nOKCxrk/wCStkETXr95hfDrLrbdanibH8jw+HWCuJMY4cycA3yY4PG+wl62g/VdNAx9/SDqdbnMHCOZoS8JxNUY6FXpOMugh/CCmW/jM1Kl5S/ZOphGGdv3+R2n/CpXrL+P+ywdx89yZnEi98Ptgpqe1DrN0L2OcxR4Yx4nh1imEwyHYQLZnRzJdfYPQlHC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';
const LOGO_JNI_B64 = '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';

function enviarEmailConfirmacao(d) {
  const esc = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const primeiro = esc(d.nome.split(' ')[0]);
  const reais = v => 'R$ ' + Number(v).toLocaleString('pt-BR') + ',00';
  const criancas = d.criancas || [];
  const total = d.valorTotal != null ? d.valorTotal : d.lote.preco;
  const VINHO = '#8D192B', CEU = '#A8CAD6', CEU_CLARO = '#EAF3F7', TEXTO = '#2A1D21', SUAVE = '#5E6B72', LINHA = '#E1EBF0';
  const FONTE = "font-family:Arial,Helvetica,sans-serif;";
  // Fundo "travado": apps em modo escuro costumam não inverter background-image
  const bg = c => 'background-color:' + c + ';background-image:linear-gradient(' + c + ',' + c + ');';
  // Evita que o iPhone transforme datas/horários em links azuis
  const semLink = s => s.replace(/(\d)/g, '$1&#8203;');

  // Linha da tabela de dados (rótulo | valor)
  const linha = (k, v, destaque) =>
    '<tr>' +
      '<td class="lbl ts" width="170" valign="top" style="' + FONTE + 'padding:11px 0;border-bottom:1px solid ' + LINHA +
        ';color:' + SUAVE + ';font-size:14px;width:170px">' + k + '</td>' +
      '<td class="' + (destaque ? 'tv' : 'tt') + '" valign="top" style="' + FONTE + 'padding:11px 0;border-bottom:1px solid ' + LINHA + ';color:' +
        (destaque ? VINHO : TEXTO) + ';font-size:' + (destaque ? '18px' : '15px') + ';font-weight:bold">' + v + '</td>' +
    '</tr>';

  const pagto = d.comprovanteFalhou
    ? '⚠️ Recebemos sua inscrição, mas <b>o comprovante do Pix não foi salvo</b>. Por favor, responda este e-mail com o comprovante.'
    : '✅ Recebemos o seu <b>comprovante do Pix</b>. Obrigado!';

  const itens = ['Bíblia, caderno e caneta', 'Roupa de cama, travesseiro e toalha', 'Itens de higiene e repelente',
                 'Roupa de banho e roupa para esporte'].concat(d.hospedagem === 'Barraca' ? ['<b>Sua barraca</b>'] : []);

  const caixa = (conteudo, fundo) =>
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="margin:0 0 22px">' +
    '<tr><td class="bl tt" bgcolor="' + fundo + '" style="' + FONTE + bg(fundo) + 'border-radius:12px;padding:14px 18px;' +
    'font-size:15px;line-height:22px;color:' + TEXTO + '">' + conteudo + '</td></tr></table>';

  const html =
  '<!DOCTYPE html><html lang="pt-BR"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">' +
  '<meta name="color-scheme" content="light only"><meta name="supported-color-schemes" content="light only">' +
  '<style>:root{color-scheme:light only;supported-color-schemes:light only}' +
  'a[x-apple-data-detectors]{color:inherit!important;text-decoration:none!important;font-size:inherit!important;font-family:inherit!important;font-weight:inherit!important;line-height:inherit!important}' +
  '[data-ogsc] .tv{color:#8D192B!important}[data-ogsc] .tt{color:#2A1D21!important}[data-ogsc] .ts{color:#5E6B72!important}[data-ogsc] .tw{color:#FFFFFF!important}' +
  '[data-ogsb] .bw{background-color:#FFFFFF!important}[data-ogsb] .bc{background-color:#A8CAD6!important}[data-ogsb] .bv{background-color:#8D192B!important}[data-ogsb] .bl{background-color:#EAF3F7!important}' +
  '@media (prefers-color-scheme:dark){.tv{color:#8D192B!important}.tt{color:#2A1D21!important}.ts{color:#5E6B72!important}.tw{color:#FFFFFF!important}' +
  '.bw{background-color:#FFFFFF!important}.bc{background-color:#A8CAD6!important}.bv{background-color:#8D192B!important}.bl{background-color:#EAF3F7!important}}' +
  '@media only screen and (max-width:620px){.container{width:100%!important}.pad{padding:26px 20px!important}' +
  '.lbl{width:112px!important}.titulo{width:100%!important;height:auto!important}.evento td{display:block!important;width:auto!important;text-align:left!important}' +
  '.evento .ev1{border-radius:14px 14px 0 0!important;padding-bottom:6px!important}' +
  '.evento .btn-td{border-radius:0 0 14px 14px!important;padding-top:10px!important}.sup{font-size:11px!important;letter-spacing:1px!important}}</style></head>' +
  '<body class="bc" style="margin:0;padding:0;' + bg(CEU) + '">' +
  '<table role="presentation" class="bc" width="100%" cellpadding="0" cellspacing="0" border="0" bgcolor="' + CEU + '" style="' + bg(CEU) + '">' +
  '<tr><td class="bc" align="center" bgcolor="' + CEU + '" style="' + bg(CEU) + 'padding:28px 12px 36px">' +

    '<table role="presentation" class="container" width="600" cellpadding="0" cellspacing="0" border="0" style="width:600px">' +

      // Topo: logo, faixa e título da arte
      '<tr><td align="center" style="padding:0 0 6px"><img src="cid:logo" width="58" alt="JNI Curitiba" style="display:block;border:0"></td></tr>' +
      '<tr><td class="tv sup" align="center" style="' + FONTE + 'color:' + VINHO + ';font-size:12px;font-weight:bold;letter-spacing:2px;padding:6px 0 0">' +
        'RETIRO DE JOVENS ' + semLink('2027') + ' &nbsp;·&nbsp; ' + semLink('5 A 9') + ' DE FEVEREIRO</td></tr>' +
      '<tr><td align="center" style="padding:4px 0 18px"><img class="titulo" src="cid:titulo" width="440" alt="Venha o Teu Reino" ' +
        'style="display:block;border:0;width:440px;max-width:100%;height:auto"></td></tr>' +

      // Cartão branco
      '<tr><td class="pad bw" bgcolor="#FFFFFF" style="' + bg('#FFFFFF') + 'border-radius:20px;padding:36px 40px">' +

        '<h1 class="tv" style="' + FONTE + 'margin:0 0 8px;font-size:26px;line-height:32px;color:' + VINHO + '">Inscrição feita, ' + primeiro + '! 🙌</h1>' +
        '<p class="tt" style="' + FONTE + 'margin:0 0 24px;font-size:16px;line-height:24px;color:' + TEXTO + '">Sua vaga no retiro <b>Venha o Teu Reino</b> ' +
          (criancas.length ? 'e a das crianças estão garantidas' : 'está garantida') + '. Confira os dados da sua inscrição:</p>' +

        '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="border-top:1px solid ' + LINHA + ';margin:0 0 24px">' +
          linha('Nome', esc(d.nome)) + linha('Igreja', esc(d.igreja)) + linha('Hospedagem', esc(d.hospedagem)) +
          (criancas.length ? linha('Crianças', criancas.map(c => esc(c.nome) + ' <span style="color:' + SUAVE + ';font-weight:normal">(' +
            c.idade + ' anos · ' + c.tipo + (c.valor ? ' ' + reais(c.valor) : '') + ')</span>').join('<br>')) : '') +
          (d.onibus ? linha('Ônibus', d.onibus === 'Sim' ? 'Sim <span style="color:' + SUAVE + ';font-weight:normal">(' + reais(d.valorOnibus || 0) + ')</span>'
                                                         : 'Não, vou por conta') : '') +
          linha('Lote', esc(d.lote.nome) + ' <span style="color:' + SUAVE + ';font-weight:normal">(' + reais(d.lote.preco) + ' por pessoa)</span>') +
          linha('Pagamento', esc(d.pagamento)) +
          (d.imagem ? linha('Uso de imagem', esc(d.imagem)) : '') +
          linha('Valor total', reais(total), true) +
        '</table>' +

        caixa(pagto, d.comprovanteFalhou ? '#FBEFF1' : CEU_CLARO) +
        (d.menor ? caixa('👨‍👩‍👧 Como você é menor de 18 anos, a liderança também pode entrar em contato com o responsável informado na inscrição.', CEU_CLARO) : '') +

        // Faixa vinho com data, local e botão
        '<table role="presentation" class="evento" width="100%" cellpadding="0" cellspacing="0" border="0" style="margin:0 0 26px">' +
        '<tr><td class="ev1 bv tw" bgcolor="' + VINHO + '" style="' + FONTE + bg(VINHO) + 'border-radius:14px 0 0 14px;padding:18px 20px;color:#FFFFFF">' +
          '<div class="tw" style="font-size:17px;font-weight:bold;line-height:24px;color:#FFFFFF">📅 ' + semLink('5 a 9') + ' de fevereiro de ' + semLink('2027') + '</div>' +
          '<div class="tw" style="font-size:15px;line-height:22px;color:#FFFFFF">📍 Nazacamp · Mandirituba/PR</div></td>' +
        '<td class="btn-td bv" bgcolor="' + VINHO + '" align="right" valign="middle" style="' + bg(VINHO) + 'border-radius:0 14px 14px 0;padding:18px 20px">' +
          '<a class="bw tv" href="' + LINK_MAPA + '" style="' + FONTE + 'display:inline-block;' + bg('#FFFFFF') + 'color:' + VINHO + ';text-decoration:none;' +
          'font-weight:bold;font-size:14px;border-radius:999px;padding:10px 20px;white-space:nowrap">Como chegar →</a></td></tr></table>' +

        '<p class="tv" style="' + FONTE + 'margin:0 0 8px;font-size:16px;font-weight:bold;color:' + VINHO + '">🎒 Não esqueça</p>' +
        '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="margin:0 0 24px">' +
          itens.map(i => '<tr><td class="tv" width="22" valign="top" style="' + FONTE + 'color:' + VINHO + ';font-size:15px;line-height:24px">•</td>' +
            '<td class="tt" style="' + FONTE + 'color:' + TEXTO + ';font-size:15px;line-height:24px">' + i + '</td></tr>').join('') +
        '</table>' +

        '<p class="ts" style="' + FONTE + 'margin:0;padding-top:18px;border-top:1px solid ' + LINHA + ';font-size:14px;line-height:21px;color:' + SUAVE + '">' +
          'Dúvidas? Fale com o seu líder local ou responda este e-mail.</p>' +
      '</td></tr>' +

      // Versículo e rodapé
      '<tr><td class="tv" align="center" style="' + FONTE + 'padding:26px 20px 0;color:' + VINHO + ';font-size:15px;line-height:23px">' +
        '“<b>Venha o teu reino;</b> seja feita a tua vontade, na terra como no céu.”<br>' +
        '<span class="tv" style="font-size:12px;font-weight:bold;letter-spacing:1.5px">MATEUS ' + semLink('6:10') + '</span></td></tr>' +
      '<tr><td class="ts" align="center" style="' + FONTE + 'padding:14px 20px 0;color:' + SUAVE + ';font-size:12px">JNI Curitiba · jnicuritiba@gmail.com</td></tr>' +

    '</table>' +
  '</td></tr></table></body></html>';

  const texto = 'Inscrição feita, ' + d.nome.split(' ')[0] + '!\n\n' +
    'Sua vaga no Retiro de Jovens 2027 · Venha o Teu Reino está garantida.\n' +
    'Lote: ' + d.lote.nome + ' · Valor total: ' + reais(total) + ' · Pagamento: ' + d.pagamento + '\n' +
    '5 a 9 de fevereiro de 2027 · Nazacamp, Mandirituba/PR · ' + LINK_MAPA + '\n\nJNI Curitiba';

  MailApp.sendEmail({
    to: d.email,
    subject: '✅ Inscrição confirmada · Retiro Venha o Teu Reino',
    body: texto,
    htmlBody: html,
    name: 'JNI Curitiba',
    replyTo: EMAIL_RESPOSTA,
    inlineImages: {
      logo: Utilities.newBlob(Utilities.base64Decode(LOGO_JNI_B64), 'image/png', 'logo.png'),
      titulo: Utilities.newBlob(Utilities.base64Decode(TITULO_EMAIL_B64), 'image/jpeg', 'titulo.jpg')
    }
  });
}

// ▶ Teste: rode no editor para receber um e-mail de exemplo no SEU e-mail
function testarEmail() {
  enviarEmailConfirmacao({ nome: 'Teste da Silva', email: Session.getActiveUser().getEmail(),
    igreja: 'Igreja do Nazareno - Boqueirão', hospedagem: 'Barraca', lote: LOTES[0],
    pagamento: 'Pix', comprovanteFalhou: false, menor: false,
    criancas: [{ nome: 'Joãozinho', idade: 7, tipo: 'Meia', valor: 130 }], valorTotal: 470,
    onibus: 'Sim', valorOnibus: 80, imagem: 'Autorizo' });
  Logger.log('E-mail de teste enviado. Restam hoje: ' + MailApp.getRemainingDailyQuota());
}

// Grava uma dúvida na aba "Duvidas"
function enviarDuvida(dados) {
  const nome = String(dados.nome || '').trim().slice(0, 120);
  const duvida = String(dados.duvida || '').trim().slice(0, 1000);
  if (nome.length < 2) throw new Error('Informe seu nome');
  if (duvida.length < 5) throw new Error('Escreva sua dúvida');
  const zapFmt = formatarZap(dados.whatsapp, 'WhatsApp');
  const limpo = s => /^[=+\-@]/.test(s) ? "'" + s : s;
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.openById(PLANILHA_ID);
    let aba = ss.getSheetByName(ABA_DUVIDAS);
    if (!aba) {
      aba = ss.insertSheet(ABA_DUVIDAS);
      aba.appendRow(['Data', 'Nome', 'WhatsApp', 'Dúvida', 'Respondida?']);
      aba.getRange(1, 1, 1, 5).setFontWeight('bold'); aba.setFrozenRows(1);
    }
    const lin = proximaLinha(aba);
    aba.getRange(lin, 1, 1, 4).setValues([[new Date(), limpo(nome), zapFmt, limpo(duvida)]]);
    aba.getRange(lin, 5).insertCheckboxes();
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

// ══════════════════════════════════════════════════════════
//  PAINEL DE CONTROLE (página Painel.html, aberta com ?painel=1)
// ══════════════════════════════════════════════════════════
// A senha fica na planilha, aba "Configurações" (intervalo nomeado SENHA_PAINEL).
// Este valor só é usado se a célula estiver vazia ou não for encontrada.
const SENHA_PAINEL_PADRAO = 'w369rzag';

function senhaPainel() {
  try {
    const v = String(SpreadsheetApp.openById(PLANILHA_ID).getRangeByName('SENHA_PAINEL').getDisplayValue()).trim();
    if (v) return v;
  } catch (e) {}
  return SENHA_PAINEL_PADRAO;
}

function checarSenha(senha) {
  if (String(senha || '').trim() !== senhaPainel()) {
    Utilities.sleep(800);                 // atrasa tentativas de adivinhar
    throw new Error('Senha incorreta');
  }
}

// Mapa "nome da coluna" → número da coluna, lido do cabeçalho da planilha
function colunas(aba) {
  const cab = aba.getRange(1, 1, 1, aba.getLastColumn()).getValues()[0];
  const m = {};
  cab.forEach((h, i) => { if (h) m[String(h).trim()] = i + 1; });
  return m;
}

function painelDados(senha) {
  checarSenha(senha);
  const aba = SpreadsheetApp.openById(PLANILHA_ID).getSheetByName(ABA);
  const C = colunas(aba);
  const ultima = proximaLinha(aba) - 1;
  const n = Math.max(0, ultima - 1);
  const ncol = aba.getLastColumn();
  const val = n ? aba.getRange(2, 1, n, ncol).getValues() : [];
  const txt = n ? aba.getRange(2, 1, n, ncol).getDisplayValues() : [];
  const g = (r, nome) => C[nome] ? r[C[nome] - 1] : '';

  const lista = [];
  for (let i = 0; i < n; i++) {
    const v = val[i], d = txt[i];
    if (!String(g(v, 'Nome')).trim()) continue;
    lista.push({
      linha: i + 2,
      data: g(d, 'Data inscrição'), nome: g(d, 'Nome'), idade: g(d, 'Idade'), sexo: g(d, 'Sexo'),
      whatsapp: g(d, 'WhatsApp'), email: g(d, 'E-mail'), igreja: g(d, 'Igreja'),
      hospedagem: g(d, 'Hospedagem'), criancas: g(d, 'Crianças'), qtdCriancas: Number(g(v, 'Qtd crianças')) || 0,
      onibus: g(d, 'Ônibus'), alergias: g(d, 'Alergias / restrições'), medicamentos: g(d, 'Medicamentos'),
      responsavel: g(d, 'Responsável'), zapResp: g(d, 'WhatsApp responsável'),
      imagem: g(d, 'Uso de imagem'), lote: g(d, 'Lote'), valor: Number(g(v, 'Valor')) || 0,
      comprovante: g(d, 'Comprovante'), emailStatus: g(d, 'E-mail de confirmação'),
      aprovado: g(v, 'Pagamento confirmado') === true, obs: g(d, 'Observações'),
      reprovacao: g(d, 'Reprovação')
    });
    const x = lista[lista.length - 1];
    x.status = x.aprovado ? 'aprovada' : (String(x.reprovacao).trim() ? 'reprovada' : 'pendente');
  }

  const lim = limitesAlojamento();
  const conta = f => lista.filter(f).length;
  const aloj = s => conta(x => x.sexo === s && x.hospedagem === 'Alojamento');
  const soma = arr => arr.reduce((s, x) => s + x.valor, 0);
  return {
    atualizado: Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm'),
    totais: {
      inscricoes: lista.length,
      criancas: lista.reduce((s, x) => s + x.qtdCriancas, 0),
      aprovadas: conta(x => x.status === 'aprovada'),
      pendentes: conta(x => x.status === 'pendente'),
      reprovadas: conta(x => x.status === 'reprovada'),
      valorPrevisto: soma(lista),
      valorAprovado: soma(lista.filter(x => x.aprovado)),
      onibus: lista.filter(x => /^Sim/.test(x.onibus)).reduce((s, x) => s + 1 + x.qtdCriancas, 0),
      barracaF: conta(x => x.sexo === 'Feminino' && x.hospedagem === 'Barraca'),
      barracaM: conta(x => x.sexo === 'Masculino' && x.hospedagem === 'Barraca')
    },
    alojamento: {
      Feminino: { ocupadas: aloj('Feminino'), limite: lim.Feminino },
      Masculino: { ocupadas: aloj('Masculino'), limite: lim.Masculino }
    },
    lista: lista.reverse(),               // mais recentes primeiro
    excluidas: listarExcluidas()
  };
}

// Confere se a linha ainda é da mesma pessoa (alguém pode ter mexido na planilha)
function linhaDaPessoa(aba, C, linha, nome) {
  const atual = String(aba.getRange(linha, C['Nome']).getDisplayValue()).trim();
  if (atual !== String(nome).trim()) throw new Error('A planilha mudou. Atualize o painel e tente de novo.');
}

function painelAprovar(senha, linha, nome, aprovado) {
  checarSenha(senha);
  const aba = SpreadsheetApp.openById(PLANILHA_ID).getSheetByName(ABA);
  const C = colunas(aba);
  linhaDaPessoa(aba, C, linha, nome);
  aba.getRange(linha, C['Pagamento confirmado']).setValue(aprovado === true);
  if (aprovado === true && C['Reprovação']) aba.getRange(linha, C['Reprovação']).clearContent();
  return { ok: true };
}

// ── Excluir inscrição: move a linha para a aba "Excluídas" ──
const MOTIVOS_EXCLUSAO = {
  desistencia: 'Desistência',
  duplicada: 'Inscrição duplicada',
  teste: 'Inscrição de teste',
  outro: 'Outro motivo'
};

function abaExcluidas(ss, cabInscricoes) {
  let ex = ss.getSheetByName(ABA_EXCLUIDAS);
  if (!ex) ex = ss.insertSheet(ABA_EXCLUIDAS);
  if (ex.getLastRow() === 0) {
    const cab = ['Excluída em', 'Motivo da exclusão'].concat(cabInscricoes);
    ex.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold');
    ex.setFrozenRows(1);
  }
  return ex;
}

function painelExcluir(senha, linha, nome, motivo, detalhe) {
  checarSenha(senha);
  const textoMotivo = MOTIVOS_EXCLUSAO[motivo];
  if (!textoMotivo) throw new Error('Escolha o motivo da exclusão');
  const det = String(detalhe || '').trim().slice(0, 300);
  if (motivo === 'outro' && det.length < 3) throw new Error('Escreva por que a inscrição está sendo excluída');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.openById(PLANILHA_ID);
    const aba = ss.getSheetByName(ABA);
    const C = colunas(aba);
    linhaDaPessoa(aba, C, linha, nome);
    const ncol = aba.getLastColumn();
    const cab = aba.getRange(1, 1, 1, ncol).getValues()[0];
    const dados = aba.getRange(linha, 1, 1, ncol).getValues()[0];
    const ex = abaExcluidas(ss, cab);
    const registro = textoMotivo + (det ? ' – ' + det : '');
    const destino = proximaLinha(ex, 4);          // coluna D = Nome
    ex.getRange(destino, 1, 1, ncol + 2).setValues([[new Date(), /^[=+\-@]/.test(registro) ? "'" + registro : registro].concat(dados)]);
    ex.getRange(destino, 1).setNumberFormat('dd/mm/yyyy hh:mm');
    aba.deleteRow(linha);
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

function listarExcluidas() {
  const ex = SpreadsheetApp.openById(PLANILHA_ID).getSheetByName(ABA_EXCLUIDAS);
  if (!ex || ex.getLastRow() < 2) return [];
  const cab = ex.getRange(1, 1, 1, ex.getLastColumn()).getValues()[0].map(h => String(h).trim());
  const c = nome => cab.indexOf(nome);
  return ex.getRange(2, 1, ex.getLastRow() - 1, cab.length).getDisplayValues()
    .filter(r => String(r[c('Nome')] || '').trim())
    .map(r => ({
      excluidaEm: r[c('Excluída em')], motivo: r[c('Motivo da exclusão')],
      nome: r[c('Nome')], igreja: r[c('Igreja')], sexo: r[c('Sexo')], idade: r[c('Idade')],
      data: r[c('Data inscrição')], valor: r[c('Valor')], hospedagem: r[c('Hospedagem')],
      whatsapp: r[c('WhatsApp')], comprovante: r[c('Comprovante')],
      aprovado: r[c('Pagamento confirmado')] === 'TRUE'
    }))
    .reverse();
}

// Reprova o pagamento: grava o motivo e (se pedido) avisa a pessoa por e-mail
const MOTIVOS_REPROVACAO = {
  valor: 'O valor pago é diferente do valor da inscrição',
  foto: 'O comprovante enviado está ilegível ou não é um comprovante de pagamento',
  naoEncontrado: 'Não encontramos esse Pix na conta da JNI Curitiba',
  outro: 'Outro motivo'
};

function painelReprovar(senha, linha, nome, motivo, detalhe, avisar) {
  checarSenha(senha);
  const aba = SpreadsheetApp.openById(PLANILHA_ID).getSheetByName(ABA);
  const C = colunas(aba);
  if (!C['Reprovação']) throw new Error('Falta a coluna "Reprovação" na planilha');
  linhaDaPessoa(aba, C, linha, nome);
  const textoMotivo = MOTIVOS_REPROVACAO[motivo];
  if (!textoMotivo) throw new Error('Escolha o motivo');
  const det = String(detalhe || '').trim().slice(0, 300);
  if (motivo === 'outro' && det.length < 3) throw new Error('Descreva o motivo');
  const quando = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM HH:mm');
  const registro = textoMotivo + (det ? ' – ' + det : '') + ' (' + quando + ')';
  aba.getRange(linha, C['Pagamento confirmado']).setValue(false);
  aba.getRange(linha, C['Reprovação']).setValue(/^[=+\-@]/.test(registro) ? "'" + registro : registro);

  let emailEnviado = false, emailErro = '';
  if (avisar) {
    try {
      const v = aba.getRange(linha, 1, 1, aba.getLastColumn()).getValues()[0];
      enviarEmailReprovacao({
        nome: String(v[C['Nome'] - 1]), email: String(v[C['E-mail'] - 1]),
        valor: Number(v[C['Valor'] - 1]) || 0, motivo: textoMotivo, detalhe: det
      });
      emailEnviado = true;
    } catch (err) { emailErro = String(err.message || err); }
  }
  return { ok: true, reprovacao: registro, emailEnviado: emailEnviado, emailErro: emailErro };
}

// Tira da lista de reprovadas e volta para "Para validar"
function painelVoltarPendente(senha, linha, nome) {
  checarSenha(senha);
  const aba = SpreadsheetApp.openById(PLANILHA_ID).getSheetByName(ABA);
  const C = colunas(aba);
  linhaDaPessoa(aba, C, linha, nome);
  aba.getRange(linha, C['Pagamento confirmado']).setValue(false);
  if (C['Reprovação']) aba.getRange(linha, C['Reprovação']).clearContent();
  return { ok: true };
}

function enviarEmailReprovacao(d) {
  if (!/@/.test(d.email)) throw new Error('Inscrição sem e-mail');
  const esc = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const VINHO = '#8D192B', CEU = '#A8CAD6', TEXTO = '#2A1D21', SUAVE = '#5E6B72';
  const F = 'font-family:Arial,Helvetica,sans-serif;';
  const bg = c => 'background-color:' + c + ';background-image:linear-gradient(' + c + ',' + c + ');';
  const reais = v => 'R$ ' + Number(v).toLocaleString('pt-BR') + ',00';
  const html =
    '<!DOCTYPE html><html><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">' +
    '<meta name="color-scheme" content="light only"><meta name="supported-color-schemes" content="light only">' +
    '<style>:root{color-scheme:light only}@media only screen and (max-width:620px){.container{width:100%!important}.pad{padding:24px 18px!important}}</style></head>' +
    '<body style="margin:0;' + bg(CEU) + '"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" bgcolor="' + CEU + '" style="' + bg(CEU) + '">' +
    '<tr><td align="center" style="padding:28px 12px">' +
    '<table role="presentation" class="container" width="560" cellpadding="0" cellspacing="0" border="0" style="width:560px">' +
    '<tr><td align="center" style="padding:0 0 14px"><img src="cid:logo" width="54" alt="JNI Curitiba" style="display:block;border:0"></td></tr>' +
    '<tr><td class="pad" bgcolor="#FFFFFF" style="' + bg('#FFFFFF') + 'border-radius:18px;padding:32px 36px">' +
      '<h1 style="' + F + 'margin:0 0 10px;font-size:22px;color:' + VINHO + '">Olá, ' + esc(d.nome.split(' ')[0]) + '! Precisamos de uma correção no seu pagamento</h1>' +
      '<p style="' + F + 'margin:0 0 16px;font-size:15px;line-height:23px;color:' + TEXTO + '">Ao conferir a sua inscrição no retiro <b>Venha o Teu Reino</b>, encontramos o seguinte:</p>' +
      '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="margin:0 0 18px"><tr><td bgcolor="#FBEFF1" style="' + F + bg('#FBEFF1') +
        'border-left:4px solid ' + VINHO + ';border-radius:8px;padding:14px 16px;font-size:15px;line-height:22px;color:' + TEXTO + '">' +
        '<b>' + esc(d.motivo) + '</b>' + (d.detalhe ? '<br>' + esc(d.detalhe) : '') + '</td></tr></table>' +
      '<p style="' + F + 'margin:0 0 6px;font-size:15px;line-height:23px;color:' + TEXTO + '">Valor da sua inscrição: <b style="color:' + VINHO + '">' + reais(d.valor) + '</b></p>' +
      '<p style="' + F + 'margin:0 0 18px;font-size:15px;line-height:23px;color:' + TEXTO + '">Chave Pix: <b>jnicuritiba@gmail.com</b> (JNI Curitiba)</p>' +
      '<p style="' + F + 'margin:0 0 18px;font-size:15px;line-height:23px;color:' + TEXTO + '">Para resolver, é só <b>responder este e-mail com o comprovante correto</b>. ' +
        'Sua inscrição continua registrada; assim que conferirmos, ela será confirmada.</p>' +
      '<p style="' + F + 'margin:0;font-size:14px;line-height:21px;color:' + SUAVE + '">Dúvidas? Fale com o seu líder local ou responda este e-mail.</p>' +
    '</td></tr>' +
    '<tr><td align="center" style="' + F + 'padding:18px 10px 0;color:' + VINHO + ';font-size:13px">Retiro de Jovens 2027 · JNI Curitiba</td></tr>' +
    '</table></td></tr></table></body></html>';
  MailApp.sendEmail({
    to: d.email,
    subject: '⚠️ Correção no pagamento · Retiro Venha o Teu Reino',
    body: 'Olá, ' + d.nome.split(' ')[0] + '! Ao conferir sua inscrição no retiro Venha o Teu Reino, encontramos: ' + d.motivo +
      (d.detalhe ? ' (' + d.detalhe + ')' : '') + '. Valor da inscrição: ' + reais(d.valor) +
      '. Chave Pix: jnicuritiba@gmail.com. Responda este e-mail com o comprovante correto.\n\nJNI Curitiba',
    htmlBody: html,
    name: 'JNI Curitiba',
    replyTo: EMAIL_RESPOSTA,
    inlineImages: { logo: Utilities.newBlob(Utilities.base64Decode(LOGO_JNI_B64), 'image/png', 'logo.png') }
  });
}

function painelObservacao(senha, linha, nome, texto) {
  checarSenha(senha);
  const aba = SpreadsheetApp.openById(PLANILHA_ID).getSheetByName(ABA);
  const C = colunas(aba);
  linhaDaPessoa(aba, C, linha, nome);
  const s = String(texto || '').slice(0, 500);
  aba.getRange(linha, C['Observações']).setValue(/^[=+\-@]/.test(s) ? "'" + s : s);
  return { ok: true };
}

// ▶ Rode UMA VEZ: cria as abas e o cabeçalho na planilha nova
function prepararPlanilha() {
  const ss = SpreadsheetApp.openById(PLANILHA_ID);
  const aba = ss.getSheetByName(ABA) || ss.insertSheet(ABA);
  if (aba.getLastRow() === 0) {
    aba.appendRow(CABECALHO);
    aba.getRange(1, 1, 1, CABECALHO.length).setFontWeight('bold');
    aba.setFrozenRows(1);
    aba.getRange('C:C').setNumberFormat('dd/mm/yyyy');
    aba.getRange(1, CABECALHO.indexOf('Valor') + 1, aba.getMaxRows(), 1).setNumberFormat('"R$" #,##0.00');
  }
  if (!ss.getSheetByName(ABA_IGREJAS)) {
    const ig = ss.insertSheet(ABA_IGREJAS);
    ig.getRange(1, 1, IGREJAS_PADRAO.length + 1, 1)
      .setValues([['Nome da igreja (uma por linha)']].concat(IGREJAS_PADRAO.map(n => [n])));
  }
  if (!ss.getSheetByName(ABA_PIX)) { const p = ss.insertSheet(ABA_PIX); p.appendRow(['Tipo', 'Chave', 'Recebedor']); p.appendRow(['E-mail', 'jnicuritiba@gmail.com', 'JNI Curitiba']); }
  Logger.log('Planilha pronta!');
}

// ▶ Rode esta função UMA VEZ no editor (botão Executar) para autorizar
//   o script a SALVAR comprovantes no Drive. Na tela do Google, marque
//   TODAS as permissões. Depois publique uma nova versão.
function autorizarDrive() {
  try { ScriptApp.requireAllScopes(ScriptApp.AuthMode.FULL); } catch (e) {}
  const pasta = DriveApp.getFolderById(PASTA_COMPROVANTES);
  const teste = pasta.createFile('teste-permissao.txt', 'ok');
  teste.setTrashed(true);
  Logger.log('Tudo certo! O script já consegue salvar em: ' + pasta.getName());
}
