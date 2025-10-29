const SHEET_NAME = 'Respostas ao formulário 1';
const ALLOWED_ORIGINS = [];

const HEADER_MAP = {
  timestamp: 'Carimbo de data/hora',
  email: 'Endereço de e-mail',
  nome: 'Seu nome',
  idade: 'Sua idade',
  cuida: 'Você cuida de alguém com Alzheimer ou outra demência?',
  plano: 'A pessoa idosa que você cuida que tem Alzheimer ou outra demência, tem plano de saúde?',
  renda: 'Por favor, me diga sua renda mensal (aproximada)',
  cartao_credito: 'Você tem cartão de crédito?',
  escolaridade: 'Qual sua escolaridade?',
  origem: 'Como você conheceu a Cláudia?',
  tempo_conhecimento: 'Há quanto tempo você conhece a Cláudia?',
  mentoria_interesse: 'Se você tivesse a oportunidade de participar de uma mentoria + curso online que te dê todo apoio, acolhimento e suporte, além de te apresentar a jornada completa e prática para desenvolver a paciência, e criar uma relação mais respeitosa com seu familiar, você participaria?',
  reclamacoes: 'Marque abaixo suas maiores reclamações em relação aos cuidados com um paciente com\n demência',
  maior_desejo: 'Qual seu maior desejo em relação  a quem você cuida?',
  desejo_superlive: 'Qual é o seu principal desejo ao participar da Super Live?'
};

function normalizeHeader(s) {
  s = String(s || '').trim();
  if ((s.startsWith('"') && s.endsWith('"')) || (s.startsWith("'") && s.endsWith("'"))) {
    s = s.slice(1, -1);
  }
  s = s.replace(/\s+/g, ' ').trim();
  s = s.normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  return s.toLowerCase();
}

function getSheetAndHeaders() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) throw new Error('Aba não encontrada: ' + SHEET_NAME);
  const headerRange = sh.getRange(1, 1, 1, sh.getLastColumn());
  const headers = headerRange.getValues()[0].map(h => String(h));
  return { sh, headers };
}

function buildHeaderIndex(headers) {
  const idx = {};
  headers.forEach((h, i) => { idx[normalizeHeader(h)] = i; });
  return idx;
}

function buildReverseMap() {
  const rev = {};
  Object.keys(HEADER_MAP).forEach(key => { rev[key] = normalizeHeader(HEADER_MAP[key]); });
  return rev;
}

function buildRowFromPayload(headers, payload) {
  const norm = Object.assign({}, payload);
  if (Array.isArray(norm.reclamacoes)) {
    norm.reclamacoes = norm.reclamacoes.join(', ');
  }
  norm.timestamp = new Date();
  const headerIndex = buildHeaderIndex(headers);
  const revMap = buildReverseMap();
  const row = new Array(headers.length).fill('');
  Object.keys(norm).forEach(key => {
    if (!(key in revMap)) return;
    const normalizedTitle = revMap[key];
    const targetCol = headerIndex[normalizedTitle];
    if (targetCol != null) row[targetCol] = norm[key];
  });
  return row;
}

function text(body) {
  const out = ContentService.createTextOutput(String(body));
  out.setMimeType(ContentService.MimeType.TEXT);
  return out;
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return text('payload vazio');
    }
    const origin = (e.headers && (e.headers.origin || e.headers.Origin)) || '';
    if (ALLOWED_ORIGINS.length && !ALLOWED_ORIGINS.includes(origin)) {
      return text('origin não permitida');
    }
    const data = JSON.parse(e.postData.contents);
    const required = [
      'email',
      'nome',
      'idade',
      'cuida',
      'plano',
      'renda',
      'cartao_credito',
      'escolaridade',
      'origem',
      'tempo_conhecimento',
      'mentoria_interesse',
      'maior_desejo',
      'desejo_superlive'
    ];
    const missing = required.filter(k => !String(data[k] || '').trim());
    if (missing.length) {
      return text('campos obrigatórios ausentes: ' + missing.join(', '));
    }
    const { sh, headers } = getSheetAndHeaders();
    const row = buildRowFromPayload(headers, data);
    sh.appendRow(row);
    return text('ok');
  } catch (err) {
    return text('erro: ' + err);
  }
}

