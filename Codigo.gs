/**
 * FAUS OS - Google Apps Script Backend
 * Versao 2.0.0-pro (Blindada & Completa)
 */


const FAUS = {
  nome: 'FAUS OS',
  versao: '2.1-cache',
  timezone: 'America/Sao_Paulo',
  abas: {
    config: 'CONFIG',
    clientes: 'CLIENTES',
    oportunidades: 'OPORTUNIDADES',
    interacoes: 'INTERACOES',
    pontos: 'PONTOS_MAPA',
    tarefas: 'AFAZERES',
    projetos: 'PROJETOS',
    financeiro: 'FINANCEIRO',
    maquinas: 'MAQUINAS',
    historico: 'HISTORICO'
  },
  etapasFinais: ['Fechado', 'Perdido'],
  etapas: [
    'Novo lead',
    'Contato iniciado',
    'Qualificado',
    'Orçamento necessário',
    'Proposta enviada',
    'Negociação',
    'Fechado',
    'Perdido',
    'Reativacao futura'
  ],
  canais: [
    'Google Ads',
    'Google Meu Negócio',
    'Site',
    'Instagram/Facebook',
    'WhatsApp',
    'Prospecção ativa',
    'Cliente antigo',
    'Indicação de operador',
    'Indicação do pai',
    'Presença em obra',
    'Parceiro',
    'Outros'
  ]
};


const FAUS_OBSIDIAN = {
  vault: 'Faus engenharia',
  vaultFolderId: '1Bf3JFTYlJQSNQrBA9FQw9joo9rwZKFlj',
  direcaoFolderId: '1Y6WiRthD2z4s0xkZR8plex6d5whP8yiF',
  nomePastaDirecao: '0. Direção e Metas',
  arquivos: {
    visao: '00 - FAUS em 3 anos.md',
    planejamento: '01 - Planejamento Anual.md',
    projetos: '02 - Projetos.md',
    metas: '03 - Metas.md',
    afazeres: '04 - Afazeres da semana.md'
  }
};


const FAUS_FINANCEIRO = {
  spreadsheetId: '1HTebCifRICOL1CamLWBoiNHaWmKIn9h7VkbP-eHqOtY',
  abas: {
    lancamentos: 'Financeiro_Lancamentos',
    contas: 'Financeiro_Contas_a_Pagar'
  },
  gids: {
    lancamentos: 1754933729
  }
};

const FAUS_FINANCEIRO_STATUS = {
  erros: [],
  planilha: null,
  abas: []
};

const FAUS_DASHBOARD_CACHE = {
  aba: 'DASHBOARD_CACHE',
  cacheKey: 'FAUS_DASHBOARD_PAYLOAD_V1',
  ttlSegundos: 300,
  chunkSize: 45000
};


const ESQUEMAS = {
  CONFIG: ['Chave', 'Valor', 'Descricao', 'AtualizadoEm'],
  CLIENTES: ['ID', 'Nome', 'Empresa', 'Documento', 'Telefone', 'Email', 'Cidade', 'UF', 'Tipo', 'Status', 'Observacoes', 'Ativo', 'CriadoEm', 'AtualizadoEm', 'CanalOrigem'],
  OPORTUNIDADES: ['ID', 'ClienteID', 'Titulo', 'Servico', 'Maquina', 'Canal', 'Etapa', 'ValorEstimado', 'Responsavel', 'ProximaAcao', 'DataProximaAcao', 'Probabilidade', 'MotivoPerda', 'PontoMapaID', 'Ativo', 'CriadoEm', 'AtualizadoEm', 'StatusOrcamento', 'ValorOrcamento', 'ValorVendido', 'DataSolicitacaoOrcamento', 'DataEnvioOrcamento', 'DataAprovacaoOrcamento', 'DataPerdaOrcamento'],
  INTERACOES: ['ID', 'OportunidadeID', 'ClienteID', 'Tipo', 'Descricao', 'DataInteracao', 'ProximaAcao', 'DataProximaAcao', 'Responsavel', 'CriadoEm'],
  PONTOS_MAPA: ['ID', 'ClienteID', 'ClienteNome', 'OportunidadeID', 'Nome', 'Tipo', 'Latitude', 'Longitude', 'Endereco', 'Telefone', 'Status', 'ValorEstimado', 'Observacoes', 'FotoUrl', 'ProximaAcao', 'DataProximaAcao', 'CoordenadasArea', 'TipoRegistro', 'Ativo', 'CriadoEm', 'AtualizadoEm'],
  AFAZERES: ['ID', 'Titulo', 'Descricao', 'Area', 'Prioridade', 'Responsavel', 'Prazo', 'Status', 'ClienteID', 'OportunidadeID', 'TipoAfazer', 'MetaSemanalQtd', 'MetaSemanalJson', 'RecorrenciaTipo', 'RecorrenciaDiasMes', 'RecorrenciaDiasSemana', 'RecorrenciaInicio', 'RecorrenciaFim', 'ConclusoesJson', 'ConcluidoEm', 'Ativo', 'CriadoEm', 'AtualizadoEm'],
  FINANCEIRO: ['ID', 'Tipo', 'Descricao', 'Categoria', 'CentroCusto', 'ClienteID', 'OportunidadeID', 'Maquina', 'Valor', 'Competencia', 'Vencimento', 'Situacao', 'DataPagamento', 'FormaPagamento', 'DocumentoUrl', 'Observacoes', 'Ativo', 'CriadoEm', 'AtualizadoEm'],
  MAQUINAS: ['ID', 'Nome', 'Modelo', 'PlacaSerie', 'Status', 'Horimetro', 'ProximaManutencao', 'Observacoes', 'Ativo', 'CriadoEm', 'AtualizadoEm'],
  HISTORICO: ['ID', 'DataHora', 'Usuario', 'Origem', 'Acao', 'Entidade', 'RegistroID', 'Resumo', 'DadosJson']
};


function ss_() {
  try {
    const ativa = SpreadsheetApp.getActiveSpreadsheet();
    if (ativa) return ativa;
  } catch (e) {}
  try {
    if (FAUS_FINANCEIRO.spreadsheetId) {
      return SpreadsheetApp.openById(FAUS_FINANCEIRO.spreadsheetId);
    }
  } catch (e) {}
  throw new Error('Não foi possível abrir a planilha do FAUS OS. Confira se o script está vinculado à planilha correta.');
}


function aba_(n) {
  const ss = ss_();
  let s = ss.getSheetByName(n);
  if (!s) {
    s = ss.insertSheet(n);
    const esp = ESQUEMAS[n] || ['ID', 'CriadoEm'];
    s.getRange(1, 1, 1, esp.length).setValues([esp]);
  }
  return s;
}


function agora_() {
  return new Date();
}


function id_() {
  return Utilities.getUuid();
}


function hoje_() {
  return Utilities.formatDate(new Date(), FAUS.timezone, 'yyyy-MM-dd');
}


function seguro_(v) {
  if (v === null || v === undefined) return '';
  const s = String(v).trim();
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}


function numero_(v) {
  if (typeof v === 'number') return v;
  const n = Number(String(v || '').replace(/\s/g, '').replace(/\./g, '').replace(',', '.'));
  return Number.isFinite(n) ? n : 0;
}


function data_(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, FAUS.timezone, 'yyyy-MM-dd');
  }
  return String(v).slice(0, 10);
}


function headers_(s) {
  if (!s || s.getLastColumn() === 0) return [];
  return s.getRange(1, 1, 1, s.getLastColumn()).getDisplayValues()[0];
}


function objetos_(n) {
  try {
    const s = aba_(n);
    if (!s || s.getLastRow() < 2) return [];
    const h = headers_(s);
    if (!h.length) return [];
    const r = s.getRange(2, 1, s.getLastRow() - 1, h.length).getValues();
    return r.map((x, i) => {
      const o = { _linha: i + 2 };
      h.forEach((k, j) => {
        o[k] = Object.prototype.toString.call(x[j]) === '[object Date]' ? data_(x[j]) : x[j];
      });
      return o;
    }).filter(o => {
      if (!Object.prototype.hasOwnProperty.call(o, 'Ativo')) return true;
      const ativo = String(o.Ativo).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
      return ativo !== 'nao';
    });
  } catch (e) {
    return [];
  }
}


function objetosLimite_(n, limite) {
  try {
    const s = aba_(n);
    if (!s || s.getLastRow() < 2) return [];
    const h = headers_(s);
    if (!h.length) return [];
    const total = s.getLastRow() - 1;
    const qtd = Math.min(total, Math.max(1, Number(limite || total)));
    const inicio = 2 + (total - qtd);
    const r = s.getRange(inicio, 1, qtd, h.length).getValues();
    return r.map((x, i) => {
      const o = { _linha: inicio + i };
      h.forEach((k, j) => {
        o[k] = Object.prototype.toString.call(x[j]) === '[object Date]' ? data_(x[j]) : x[j];
      });
      return o;
    }).filter(o => {
      if (!Object.prototype.hasOwnProperty.call(o, 'Ativo')) return true;
      const ativo = String(o.Ativo).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
      return ativo !== 'nao';
    });
  } catch (e) {
    fausLog_('objetosLimite falhou', { aba: n, erro: e.message });
    return [];
  }
}


function objetosExistentes_(n, limite) {
  try {
    const s = ss_().getSheetByName(n);
    if (!s || s.getLastRow() < 2) return [];
    const h = headers_(s);
    if (!h.length) return [];
    const total = s.getLastRow() - 1;
    const qtd = limite ? Math.min(total, Math.max(1, Number(limite))) : total;
    const inicio = 2 + (total - qtd);
    const r = s.getRange(inicio, 1, qtd, h.length).getValues();
    return r.map((x, i) => {
      const o = { _linha: inicio + i };
      h.forEach((k, j) => {
        o[k] = Object.prototype.toString.call(x[j]) === '[object Date]' ? data_(x[j]) : x[j];
      });
      return o;
    }).filter(o => {
      if (!Object.prototype.hasOwnProperty.call(o, 'Ativo')) return true;
      const ativo = String(o.Ativo).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
      return ativo !== 'nao';
    });
  } catch (e) {
    fausLog_('objetosExistentes falhou', { aba: n, erro: e.message });
    return [];
  }
}


function serial_(v) {
  return JSON.parse(JSON.stringify(v, (k, x) => {
    return Object.prototype.toString.call(x) === '[object Date]' ? Utilities.formatDate(x, FAUS.timezone, "yyyy-MM-dd'T'HH:mm:ss") : x;
  }));
}


function fausLog_(etapa, dados) {
  try {
    console.log('[FAUS DEBUG] ' + etapa + ' ' + JSON.stringify(serial_(dados || {})).slice(0, 5000));
  } catch (e) {
    try {
      Logger.log('[FAUS DEBUG] ' + etapa);
    } catch (x) {}
  }
}


function obrig_(d, campos) {
  const a = campos.filter(c => !String(d[c] || '').trim());
  if (a.length) throw new Error('Preencha ' + a.join(', ') + '.');
}


function lock_(fn) {
  const l = LockService.getScriptLock();
  try {
    l.waitLock(10000);
  } catch (e) {}
  try {
    return fn();
  } finally {
    try {
      l.releaseLock();
    } catch (e) {}
  }
}


function auditar_(origem, acao, ent, id, resumo, dados) {
  try {
    if (ent === FAUS.abas.historico) return;
    aba_(FAUS.abas.historico).appendRow([
      id_(),
      agora_(),
      Session.getActiveUser().getEmail() || 'proprietario',
      origem,
      acao,
      ent,
      id,
      seguro_(resumo || ''),
      JSON.stringify(serial_(dados || {})).slice(0, 45000)
    ]);
  } catch (e) {}
}


function inserir_(nome, dados, origem) {
  return lock_(() => {
    const s = aba_(nome);
    const h = headers_(s);
    const r = Object.assign({}, dados);
    const a = agora_();
    if (h.includes('ID') && !r.ID) r.ID = id_();
    if (h.includes('Ativo') && !r.Ativo) r.Ativo = 'Sim';
    if (h.includes('CriadoEm') && !r.CriadoEm) r.CriadoEm = a;
    if (h.includes('AtualizadoEm')) r.AtualizadoEm = a;
    s.appendRow(h.map(k => typeof r[k] === 'string' ? seguro_(r[k]) : (r[k] === undefined ? '' : r[k])));
    auditar_(origem || 'APP', 'CRIAR', nome, r.ID || '', r.Titulo || r.Nome || r.Descricao || '', r);
    return serial_(r);
  });
}


function atualizar_(nome, id, alt) {
  return lock_(() => {
    const s = aba_(nome);
    const h = headers_(s);
    const c = h.indexOf('ID');
    if (c < 0) return { ok: false };
    const ids = s.getRange(2, c + 1, Math.max(s.getLastRow() - 1, 1), 1).getDisplayValues();
    let lin = -1;
    ids.some((x, i) => {
      if (String(x[0]) === String(id)) {
        lin = i + 2;
        return true;
      }
      return false;
    });
    if (lin < 0) throw new Error('Registro não encontrado.');
    const row = s.getRange(lin, 1, 1, h.length).getValues()[0];
    h.forEach((k, i) => {
      if (Object.prototype.hasOwnProperty.call(alt, k)) {
        row[i] = typeof alt[k] === 'string' ? seguro_(alt[k]) : alt[k];
      }
      if (k === 'AtualizadoEm') row[i] = agora_();
    });
    s.getRange(lin, 1, 1, h.length).setValues([row]);
    auditar_('APP', 'ATUALIZAR', nome, id, JSON.stringify(alt), alt);
    return { ok: true, id: id };
  });
}


function atualizarExistente_(nome, id, alt) {
  return lock_(() => {
    const s = ss_().getSheetByName(nome);
    if (!s) throw new Error('Aba não encontrada: ' + nome + '.');
    const h = headers_(s);
    const c = h.indexOf('ID');
    if (c < 0) throw new Error('Aba sem coluna ID: ' + nome + '.');
    const ids = s.getRange(2, c + 1, Math.max(s.getLastRow() - 1, 1), 1).getDisplayValues();
    let lin = -1;
    ids.some((x, i) => {
      if (String(x[0]) === String(id)) {
        lin = i + 2;
        return true;
      }
      return false;
    });
    if (lin < 0) throw new Error('Registro não encontrado.');
    const row = s.getRange(lin, 1, 1, h.length).getValues()[0];
    h.forEach((k, i) => {
      if (Object.prototype.hasOwnProperty.call(alt, k)) {
        row[i] = typeof alt[k] === 'string' ? seguro_(alt[k]) : alt[k];
      }
      if (k === 'AtualizadoEm') row[i] = agora_();
    });
    s.getRange(lin, 1, 1, h.length).setValues([row]);
    auditar_('APP', 'ATUALIZAR', nome, id, JSON.stringify(alt), alt);
    return { ok: true, id: id };
  });
}


function garantirEstrutura_() {
  Object.keys(ESQUEMAS).forEach(n => {
    const s = aba_(n);
    const esp = ESQUEMAS[n];
    const atuais = headers_(s).filter(String);
    const faltantes = esp.filter(c => !atuais.includes(c));
    if (faltantes.length) {
      s.getRange(1, atuais.length + 1, 1, faltantes.length).setValues([faltantes]);
    }
  });
}


// ----------------------------------------------------
// OBSIDIAN INTEGRATION (BLINDADA CONTRA ERROS)
// ----------------------------------------------------


function fausObterPastaVault_() {
  try {
    if (FAUS_OBSIDIAN.vaultFolderId) {
      return DriveApp.getFolderById(FAUS_OBSIDIAN.vaultFolderId);
    }
  } catch (e) {}
  try {
    const it = DriveApp.getFoldersByName(FAUS_OBSIDIAN.vault);
    if (it.hasNext()) return it.next();
  } catch (e) {}
  return null;
}


function fausObterPastaDirecao_() {
  try {
    if (FAUS_OBSIDIAN.direcaoFolderId) {
      return DriveApp.getFolderById(FAUS_OBSIDIAN.direcaoFolderId);
    }
  } catch (e) {}
  try {
    const vault = fausObterPastaVault_();
    if (vault) {
      const itSub = vault.getFoldersByName(FAUS_OBSIDIAN.nomePastaDirecao);
      if (itSub.hasNext()) return itSub.next();
      const itSub2 = vault.getFoldersByName('Direcao e Metas');
      if (itSub2.hasNext()) return itSub2.next();
      const itSub3 = vault.getFoldersByName('Direção e Metas');
      if (itSub3.hasNext()) return itSub3.next();
    }
  } catch (e) {}
  return null;
}


function fausObsidianArquivo_(pasta, nome, criarSeAusente) {
  if (!pasta) return null;
  try {
    const it = pasta.getFilesByName(nome);
    if (it.hasNext()) return it.next();
    if (criarSeAusente) {
      const modeloPadrao = '# ' + nome.replace(/\.md$/i, '') + '\n\n## Comercial\n\n## Financeiro\n\n## Operação\n\n## Gestão\n';
      return pasta.createFile(nome, modeloPadrao, 'text/markdown');
    }
  } catch (e) {}
  return null;
}


function fausObsidianLerArquivo_(pasta, nome) {
  try {
    const arq = fausObsidianArquivo_(pasta, nome, nome === FAUS_OBSIDIAN.arquivos.afazeres);
    return arq ? arq.getBlob().getDataAsString('UTF-8') : '';
  } catch (e) {
    return '';
  }
}


function fausCategoriaSemana_(titulo) {
  const n = String(titulo || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
  if (n.indexOf('comercial') >= 0) return 'Comercial';
  if (n.indexOf('gestao') >= 0) return 'Gestão';
  if (n.indexOf('financeiro') >= 0) return 'Financeiro';
  if (n.indexOf('maquina') >= 0 || n.indexOf('operacao') >= 0) return 'Operação';
  return '';
}


function fausObsidianLimparLinha_(s) {
  return String(s || '')
    .replace(/!\[[^\]]*\]\([^)]+\)/g, '')
    .replace(/\[([^\]]+)\]\([^)]+\)/g, '$1')
    .replace(/[`_#]/g, '')
    .replace(/\s+/g, ' ')
    .trim();
}


function fausObsidianParseAfazeres_(md) {
  const linhas = String(md || '').split(/\r?\n/);
  const itens = [];
  const metas = [];
  const mapa = {};
  let categoria = 'Geral';
  let emMetas = false;


  linhas.forEach((l, i) => {
    const titulo = l.match(/^\s{0,3}#{1,6}\s+(.+)$/);
    const check = l.match(/^\s*[-*]\s+\[([ xX])\]\s+(.+)$/);
    const meta = l.match(/^\s*[-*]\s+(?!\[[ xX]\]\s+)(.+)$/);


    if (titulo) {
      const limpo = fausObsidianLimparLinha_(titulo[1]);
      emMetas = String(limpo || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().indexOf('meta') >= 0;
      const cat = fausCategoriaSemana_(limpo);
      if (cat) categoria = cat;
      else if (categoria === 'Geral') categoria = limpo || 'Geral';
      return;
    }
    if (emMetas && meta) {
      const textoMeta = fausObsidianLimparLinha_(meta[1]);
      if (textoMeta) metas.push({ texto: textoMeta });
      return;
    }
    if (!check) return;
    const cat = fausCategoriaSemana_(categoria) || categoria || 'Geral';
    const afazer = {
      id: 'L' + (i + 1),
      linha: i + 1,
      categoria: cat,
      texto: fausObsidianLimparLinha_(check[2]),
      concluido: check[1].toLowerCase() === 'x'
    };
    itens.push(afazer);
    if (!mapa[cat]) mapa[cat] = { nome: cat, itens: [], total: 0, concluidas: 0, pendentes: 0 };
    mapa[cat].itens.push(afazer);
    mapa[cat].total++;
    if (afazer.concluido) mapa[cat].concluidas++;
    else mapa[cat].pendentes++;
  });


  const total = itens.length;
  const concluidas = itens.filter(x => x.concluido).length;


  return {
    total: total,
    concluidas: concluidas,
    pendentes: total - concluidas,
    metas: metas.slice(0, 3),
    itens: itens,
    categorias: Object.keys(mapa).map(k => mapa[k])
  };
}


function fausObsidianParseDocumento_(md) {
  const secoes = [];
  const linhas = String(md || '').split(/\r?\n/);
  let atual = null;


  linhas.forEach(l => {
    const titulo = l.match(/^\s{0,3}(#{1,4})\s+(.+)$/);
    if (titulo) {
      atual = { titulo: fausObsidianLimparLinha_(titulo[2]), texto: [] };
      secoes.push(atual);
      return;
    }
    if (!atual) {
      atual = { titulo: 'Geral', texto: [] };
      secoes.push(atual);
    }
    const txt = fausObsidianLimparLinha_(l);
    if (txt) atual.texto.push(txt);
  });


  return secoes.slice(0, 8).map(s => ({
    titulo: s.titulo,
    texto: s.texto.join(' ').slice(0, 300)
  }));
}


function fausObsidianMvp() {
  try {
    const pasta = fausObterPastaDirecao_();
    if (!pasta) {
      return { ok: false, afazeres: { total: 0, concluidas: 0, pendentes: 0, itens: [] }, visao: [], metas: [], projetos: [], planejamento: [] };
    }
    const lidos = {};
    Object.keys(FAUS_OBSIDIAN.arquivos).forEach(k => {
      lidos[k] = fausObsidianLerArquivo_(pasta, FAUS_OBSIDIAN.arquivos[k]);
    });
    return {
      ok: true,
      afazeres: fausObsidianParseAfazeres_(lidos.afazeres),
      visao: fausObsidianParseDocumento_(lidos.visao),
      metas: fausObsidianParseDocumento_(lidos.metas),
      projetos: fausObsidianParseDocumento_(lidos.projetos),
      planejamento: fausObsidianParseDocumento_(lidos.planejamento)
    };
  } catch (e) {
    return { ok: false, erro: e.message, afazeres: { total: 0, concluidas: 0, pendentes: 0, itens: [] }, visao: [], metas: [], projetos: [], planejamento: [] };
  }
}


function fausSalvarSemana(dados) {
  return lock_(() => {
    dados = dados || {};
    const pasta = fausObterPastaDirecao_();
    if (!pasta) return { total: 0, concluidas: 0, pendentes: 0, itens: [] };
    const arq = fausObsidianArquivo_(pasta, FAUS_OBSIDIAN.arquivos.afazeres, true);
    if (!arq) return { total: 0, concluidas: 0, pendentes: 0, itens: [] };


    const linhas = ['# Afazeres da semana'];
    const metas = (dados.metas || [])
      .map(m => fausObsidianLimparLinha_(m.texto || m))
      .filter(Boolean)
      .slice(0, 3);

    if (metas.length) {
      linhas.push('', '## Metas da semana');
      metas.forEach(m => linhas.push('- ' + m));
    }

    const categorias = ['Comercial', 'Financeiro', 'Operação', 'Gestão'];


    categorias.forEach(cat => {
      linhas.push('', '## ' + cat);
      const catSemAcento = cat.normalize('NFD').replace(/[\u0300-\u036f]/g, '');
      const tarefas = ((dados.tarefas && (dados.tarefas[cat] || dados.tarefas[catSemAcento])) || []).filter(Boolean);
      tarefas.forEach(t => {
        const texto = fausObsidianLimparLinha_(t.texto || t);
        const feito = !!(t.concluido || t.feito);
        if (texto) linhas.push('- [' + (feito ? 'x' : ' ') + '] ' + texto);
      });
    });


    const md = linhas.join('\n') + '\n';
    arq.setContent(md);
    return fausObsidianParseAfazeres_(md);
  });
}


function fausAlternarAfazerSemana(id) {
  return lock_(() => {
    const pasta = fausObterPastaDirecao_();
    if (!pasta) throw new Error('Pasta de direção não encontrada.');


    const arq = fausObsidianArquivo_(
      pasta,
      FAUS_OBSIDIAN.arquivos.afazeres,
      true
    );


    if (!arq) throw new Error('Arquivo de afazeres não encontrado.');


    const md = arq.getBlob().getDataAsString('UTF-8');
    const linhas = String(md || '').split(/\r?\n/);
    const n = Number(String(id || '').replace(/^L/i, ''));


    if (!Number.isFinite(n) || n < 1 || n > linhas.length) {
      throw new Error('Afazer não encontrado.');
    }


    const idx = n - 1;
    const linha = linhas[idx];


    if (/^\s*[-*]\s+\[[ xX]\]\s+/.test(linha)) {
      linhas[idx] = linha.replace(/\[[ xX]\]/, m => {
        return m.toLowerCase() === '[x]' ? '[ ]' : '[x]';
      });
    } else {
      throw new Error('Linha do afazer inválida.');
    }


    const novoMd = linhas.join('\n');
    arq.setContent(novoMd);


    return fausObsidianParseAfazeres_(novoMd);
  });
}


// ----------------------------------------------------
// CENTRAL DE AFAZERES (GOOGLE SHEETS)
// ----------------------------------------------------


function fausJson_(v, padrao) {
  if (!v) return padrao;
  if (typeof v === 'object') return v;
  try {
    return JSON.parse(String(v));
  } catch (e) {
    return padrao;
  }
}


// Memória restrita à execução de uma consulta. Não usa cache persistente nem grava planilhas.
let FAUS_FINANCEIRO_CONTEXTO_LEITURA = null;

function fausFinanceiroComLeitura_(executar) {
  const anterior = FAUS_FINANCEIRO_CONTEXTO_LEITURA;
  const contexto = { inicio: Date.now(), ss: null, livros: new Map(), metadados: new Map(),
    cabecalhosLidos: 0, intervalosDadosLidos: 0, linhasLidas: 0, leituraMs: 0, resumoMs: 0,
    descobertaMs: 0, valoresMs: 0, formatadosMs: 0, normalizacaoMs: 0, serializacaoMs: 0 };
  FAUS_FINANCEIRO_CONTEXTO_LEITURA = contexto;
  try { return executar(contexto); }
  finally { FAUS_FINANCEIRO_CONTEXTO_LEITURA = anterior; }
}

function fausFinanceiroValorLeitura_(s, campo, ler) {
  const contexto = FAUS_FINANCEIRO_CONTEXTO_LEITURA;
  if (!contexto) return ler();
  if (!contexto.metadados.has(s)) contexto.metadados.set(s, Object.create(null));
  const dados = contexto.metadados.get(s);
  if (!Object.prototype.hasOwnProperty.call(dados, campo)) dados[campo] = ler();
  return dados[campo];
}

function fausFinanceiroColunasLeitura_(s) {
  return fausFinanceiroValorLeitura_(s, 'colunas', () => s.getLastColumn());
}

function fausFinanceiroLinhasLeitura_(s) {
  return fausFinanceiroValorLeitura_(s, 'linhas', () => s.getLastRow());
}

function fausFinanceiroNomeLeitura_(s) {
  return fausFinanceiroValorLeitura_(s, 'nome', () => s.getName());
}

function fausFinanceiroHeadersLeitura_(s) {
  if (!FAUS_FINANCEIRO_CONTEXTO_LEITURA) return headers_(s);
  return fausFinanceiroValorLeitura_(s, 'headers', () => {
    const colunas = fausFinanceiroColunasLeitura_(s);
    if (!colunas) return [];
    FAUS_FINANCEIRO_CONTEXTO_LEITURA.cabecalhosLidos++;
    return s.getRange(1, 1, 1, colunas).getDisplayValues()[0];
  });
}

function fausFinanceiroLivroLeitura_(ss) {
  const contexto = FAUS_FINANCEIRO_CONTEXTO_LEITURA;
  if (!contexto) return null;
  if (!contexto.livros.has(ss)) {
    const abas = ss.getSheets(), porId = new Map();
    abas.forEach(s => porId.set(String(s.getSheetId()), s));
    contexto.livros.set(ss, { abas, porId, candidatos: Object.create(null) });
  }
  return contexto.livros.get(ss);
}

function fausFinanceiroDesempenhoLeitura_() {
  const contexto = FAUS_FINANCEIRO_CONTEXTO_LEITURA;
  return contexto ? {
    versao: 'leitura-otimizada-v2',
    duracaoAteRespostaMs: Date.now() - contexto.inicio,
    leituraMs: contexto.leituraMs,
    resumoMs: contexto.resumoMs,
    descobertaMs: contexto.descobertaMs,
    valoresMs: contexto.valoresMs,
    formatadosMs: contexto.formatadosMs,
    normalizacaoMs: contexto.normalizacaoMs,
    serializacaoMs: contexto.serializacaoMs,
    planilhasInspecionadas: contexto.livros.size,
    abasInspecionadas: contexto.metadados.size,
    cabecalhosLidos: contexto.cabecalhosLidos,
    intervalosDadosLidos: contexto.intervalosDadosLidos,
    linhasLidas: contexto.linhasLidas
  } : null;
}


function fausFinanceiroChave_(v) {
  return String(v || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '');
}

function fausFinanceiroResetStatus_() {
  FAUS_FINANCEIRO_STATUS.erros = [];
  FAUS_FINANCEIRO_STATUS.planilha = null;
  FAUS_FINANCEIRO_STATUS.abas = [];
}


function fausFinanceiroStatusErro_(msg, dados) {
  FAUS_FINANCEIRO_STATUS.erros.push(msg);
  fausLog_('financeiro aviso', Object.assign({ msg: msg }, dados || {}));
}


function fausFinanceiroRegistrarPlanilha_(ss) {
  if (!ss) return;
  try {
    FAUS_FINANCEIRO_STATUS.planilha = {
      id: ss.getId(),
      nome: ss.getName(),
      url: ss.getUrl()
    };
  } catch (e) {}
}


function fausFinanceiroRegistrarAba_(tipo, s) {
  if (!s) return;
  const item = {
    tipo: tipo,
    nome: fausFinanceiroNomeLeitura_(s),
    gid: s.getSheetId(),
    linhas: fausFinanceiroLinhasLeitura_(s)
  };
  const chave = tipo + ':' + item.gid;
  if (!FAUS_FINANCEIRO_STATUS.abas.some(x => (x.tipo + ':' + x.gid) === chave)) {
    FAUS_FINANCEIRO_STATUS.abas.push(item);
  }
}


function fausFinanceiroNomesAba_(tipo) {
  const cfg = FAUS_FINANCEIRO.abas && FAUS_FINANCEIRO.abas[tipo];
  const nomes = tipo === 'contas' ? [
    cfg,
    'Financeiro_Contas_a_Pagar',
    'CONTAS_A_PAGAR',
    'Contas_a_Pagar',
    'Contas a Pagar',
    'Contas para Pagar',
    'A Pagar'
  ] : [
    cfg,
    'Financeiro_Lancamentos',
    'Financeiro_Lançamentos',
    'LANCAMENTOS',
    'Lançamentos',
    'Lancamentos',
    'FINANCEIRO',
    'Financeiro'
  ];
  const vistos = {};
  return nomes.filter(n => {
    const chave = fausFinanceiroChave_(n);
    if (!chave || vistos[chave]) return false;
    vistos[chave] = true;
    return true;
  });
}


function fausFinanceiroPontuarAba_(s, tipo) {
  try {
    if (!s || fausFinanceiroColunasLeitura_(s) < 1) return 0;
    const nome = fausFinanceiroChave_(fausFinanceiroNomeLeitura_(s));
    const h = fausFinanceiroHeadersLeitura_(s);
    const mapa = fausFinanceiroMapaHeaders_(h);
    let pontos = 0;
    if (mapa.Valor !== undefined) pontos += 4;
    if (mapa.Descricao !== undefined) pontos += 2;
    if (mapa.Vencimento !== undefined || mapa.Competencia !== undefined || mapa.Mes !== undefined) pontos += 2;
    if (mapa.Situacao !== undefined || mapa.DataPagamento !== undefined) pontos += 1;
    if (tipo === 'contas') {
      if (nome.indexOf('pagar') >= 0 || nome.indexOf('conta') >= 0) pontos += 4;
      else pontos = 0;
    } else if (nome.indexOf('financeiro') >= 0 || nome.indexOf('lancamento') >= 0) {
      pontos += 2;
    }
    return pontos;
  } catch (e) {
    return 0;
  }
}


function fausFinanceiroLinhasDados_(s) {
  try {
    return s ? Math.max(0, fausFinanceiroLinhasLeitura_(s) - 1) : 0;
  } catch (e) {
    return 0;
  }
}


function fausFinanceiroAdicionarCandidato_(lista, vistos, s, tipo, bonus) {
  if (!s) return;
  const gid = String(s.getSheetId());
  if (vistos[gid]) return;
  vistos[gid] = true;
  const pontos = fausFinanceiroPontuarAba_(s, tipo) + (bonus || 0);
  const linhas = fausFinanceiroLinhasDados_(s);
  if (pontos >= 6 || bonus) {
    lista.push({ s: s, pontos: pontos, linhas: linhas });
  }
}


function fausFinanceiroCandidatosAba_(ss, tipo) {
  const livro = fausFinanceiroLivroLeitura_(ss);
  if (livro && Object.prototype.hasOwnProperty.call(livro.candidatos, tipo)) return livro.candidatos[tipo];
  const canonica = s => livro && s ? (livro.porId.get(String(s.getSheetId())) || s) : s;
  const candidatos = [];
  const vistos = {};
  const nomes = fausFinanceiroNomesAba_(tipo);

  nomes.forEach(nome => {
    const s = canonica(ss.getSheetByName(nome));
    if (s) fausFinanceiroAdicionarCandidato_(candidatos, vistos, s, tipo, 4);
  });

  const gid = FAUS_FINANCEIRO.gids && FAUS_FINANCEIRO.gids[tipo];
  if (gid) {
    const porGid = livro ? (livro.porId.get(String(Number(gid))) || null) :
      (ss.getSheets().find(x => Number(x.getSheetId()) === Number(gid)) || null);
    if (porGid) fausFinanceiroAdicionarCandidato_(candidatos, vistos, porGid, tipo, 3);
  }

  // Após avaliar todos os nomes e o gid, só evita a varredura se nenhuma aba
  // sem bônus puder superar um candidato com dados. Mantém os mesmos desempates.
  const maximoSemBonus = 4 + 2 + 2 + 1 + (tipo === 'contas' ? 4 : 2);
  const liderDefinitivo = livro && candidatos.some(c => c.linhas > 0 && c.pontos > maximoSemBonus);
  if (!liderDefinitivo) {
    (livro ? livro.abas : ss.getSheets()).forEach(s => fausFinanceiroAdicionarCandidato_(candidatos, vistos, s, tipo, 0));
  }

  const ordenados = candidatos.sort((a, b) => {
    const aTemDados = a.linhas > 0 ? 1 : 0;
    const bTemDados = b.linhas > 0 ? 1 : 0;
    if (aTemDados !== bTemDados) return bTemDados - aTemDados;
    if (a.pontos !== b.pontos) return b.pontos - a.pontos;
    return b.linhas - a.linhas;
  });
  if (livro) livro.candidatos[tipo] = ordenados;
  return ordenados;
}


function fausFinanceiroLocalizarAbaNoSs_(ss, tipo, criarSeAusente) {
  if (!ss) return null;
  const melhor = fausFinanceiroCandidatosAba_(ss, tipo)[0];
  if (melhor) return melhor.s;

  if (criarSeAusente && FAUS_FINANCEIRO.abas && FAUS_FINANCEIRO.abas[tipo]) {
    const s = ss.insertSheet(FAUS_FINANCEIRO.abas[tipo]);
    s.getRange(1, 1, 1, ESQUEMAS.FINANCEIRO.length).setValues([ESQUEMAS.FINANCEIRO]);
    return s;
  }
  return null;
}


function fausFinanceiroSs_() {
  if (FAUS_FINANCEIRO_CONTEXTO_LEITURA && FAUS_FINANCEIRO_CONTEXTO_LEITURA.ss) return FAUS_FINANCEIRO_CONTEXTO_LEITURA.ss;
  const candidatos = [];
  try {
    if (FAUS_FINANCEIRO.spreadsheetId) {
      const configurada = SpreadsheetApp.openById(FAUS_FINANCEIRO.spreadsheetId);
      if (configurada) candidatos.push(configurada);
    }
  } catch (e) {
    fausFinanceiroStatusErro_('Não foi possível abrir a planilha financeira configurada por ID.', { erro: e.message });
  }
  try {
    const ativa = SpreadsheetApp.getActiveSpreadsheet();
    if (ativa && !candidatos.some(ss => ss.getId() === ativa.getId())) {
      candidatos.push(ativa);
    }
  } catch (e) {}

  const escolhida = candidatos.find(ss =>
    fausFinanceiroLocalizarAbaNoSs_(ss, 'lancamentos', false) ||
    fausFinanceiroLocalizarAbaNoSs_(ss, 'contas', false)
  ) || candidatos[0];

  if (!escolhida) throw new Error('Não foi possível abrir a planilha financeira.');
  fausFinanceiroRegistrarPlanilha_(escolhida);
  if (FAUS_FINANCEIRO_CONTEXTO_LEITURA) FAUS_FINANCEIRO_CONTEXTO_LEITURA.ss = escolhida;
  return escolhida;
}


function fausFinanceiroAba_(tipo, criarSeAusente) {
  const ss = fausFinanceiroSs_();
  const s = fausFinanceiroLocalizarAbaNoSs_(ss, tipo, criarSeAusente);
  if (s) {
    fausFinanceiroRegistrarAba_(tipo, s);
  } else if (!criarSeAusente && tipo !== 'contas') {
    fausFinanceiroStatusErro_('Aba financeira não encontrada: ' + tipo + '.', {
      planilha: FAUS_FINANCEIRO_STATUS.planilha && FAUS_FINANCEIRO_STATUS.planilha.nome
    });
  }
  return s;
}


function fausFinanceiroAliases_() {
  return {
    ID: ['id', 'codigo', 'cod', 'uuid', 'idlancamento', 'id_lancamento', 'lancamentoid'],
    Tipo: ['tipo', 'natureza', 'entrada_saida', 'entradasaida', 'receita_despesa', 'receitadespesa'],
    Descricao: ['descricao', 'historico', 'lancamento', 'titulo', 'nome', 'fornecedor', 'conta'],
    Categoria: ['categoria', 'grupo', 'classificacao', 'classe'],
    CentroCusto: ['centrocusto', 'centro_de_custo', 'obra', 'setor', 'empresa'],
    ClienteID: ['clienteid', 'cliente_id', 'cliente'],
    OportunidadeID: ['oportunidadeid', 'oportunidade_id', 'oportunidade'],
    Maquina: ['maquina', 'equipamento', 'veiculo'],
    Valor: ['valor', 'valortotal', 'total', 'valorbruto', 'valorliquido', 'valorliquido'],
    Competencia: ['competencia', 'datafinanceira', 'datalancamento', 'datamovimento', 'dataoperacao', 'mes', 'referencia', 'periodo'],
    Mes: ['mes', 'mescompetencia', 'mesreferencia'],
    Ano: ['ano', 'anocompetencia', 'anoreferencia'],
    Vencimento: ['vencimento', 'datavencimento', 'datadevencimento', 'data_vencimento', 'data_de_vencimento', 'vcto', 'datavcto', 'data', 'prazo'],
    Situacao: ['situacao', 'status', 'pago', 'pagamento', 'baixado'],
    DataPagamento: ['datapagamento', 'databaixa', 'datarecebimento', 'recebimento', 'pagamentoem'],
    FormaPagamento: ['formapagamento', 'forma', 'meio', 'metodo', 'conta', 'banco', 'contabancaria'],
    DocumentoUrl: ['documentourl', 'documento', 'boleto', 'comprovante', 'link'],
    Observacoes: ['observacoes', 'observacao', 'obs', 'notas'],
    Ativo: ['ativo', 'ativa'],
    CriadoEm: ['criadoem', 'criado', 'datacriacao'],
    AtualizadoEm: ['atualizadoem', 'atualizado', 'dataatualizacao']
  };
}


function fausFinanceiroMapaHeaders_(headers) {
  const chaves = headers.map(fausFinanceiroChave_);
  const aliases = fausFinanceiroAliases_();
  const mapa = {};
  Object.keys(aliases).forEach(campo => {
    const opcoes = [campo].concat(aliases[campo]).map(fausFinanceiroChave_);
    const idx = chaves.findIndex(k => opcoes.includes(k));
    if (idx >= 0) mapa[campo] = idx;
  });
  return mapa;
}


function fausFinanceiroValor_(linha, displays, mapa, campo) {
  const idx = mapa[campo];
  if (idx === undefined || idx < 0) return '';
  const bruto = linha[idx];
  return bruto === '' || bruto === null || bruto === undefined ? displays[idx] : bruto;
}


function fausFinanceiroNumero_(v) {
  if (typeof v === 'number') return v;
  let s = String(v || '').trim().replace(/[^\d,.\-]/g, '');
  if (!s) return 0;
  const ultimaVirgula = s.lastIndexOf(',');
  const ultimoPonto = s.lastIndexOf('.');
  if (ultimaVirgula >= 0 && ultimoPonto >= 0) {
    s = ultimaVirgula > ultimoPonto ? s.replace(/\./g, '').replace(',', '.') : s.replace(/,/g, '');
  } else if (ultimaVirgula >= 0) {
    s = s.replace(',', '.');
  }
  const n = Number(s);
  return Number.isFinite(n) ? n : 0;
}


function fausFinanceiroData_(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, FAUS.timezone, 'yyyy-MM-dd');
  }
  const s = String(v).trim();
  let m = s.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})/);
  if (m) return [m[1], ('0' + m[2]).slice(-2), ('0' + m[3]).slice(-2)].join('-');
  m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/);
  if (m) {
    const ano = m[3].length === 2 ? '20' + m[3] : m[3];
    return [ano, ('0' + m[2]).slice(-2), ('0' + m[1]).slice(-2)].join('-');
  }
  return s.slice(0, 10);
}


function fausFinanceiroCompetencia_(linha, disp, mapa) {
  const direta = fausFinanceiroData_(fausFinanceiroValor_(linha, disp, mapa, 'Competencia'));
  if (/^\d{4}-\d{2}-\d{2}$/.test(direta)) return direta;

  const mes = Math.floor(fausFinanceiroNumero_(fausFinanceiroValor_(linha, disp, mapa, 'Mes') || direta));
  const ano = Math.floor(fausFinanceiroNumero_(fausFinanceiroValor_(linha, disp, mapa, 'Ano')));
  if (ano >= 1900 && mes >= 1 && mes <= 12) {
    return ano + '-' + ('0' + mes).slice(-2) + '-01';
  }

  if (/^\d{4}-\d{2}$/.test(direta)) return direta + '-01';
  return direta;
}


function fausFinanceiroTipo_(v, abaTipo, valor) {
  const n = String(v || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
  if (n.indexOf('receita') >= 0 || n.indexOf('entrada') >= 0 || n.indexOf('receb') >= 0) return 'Receita';
  if (n.indexOf('despesa') >= 0 || n.indexOf('saida') >= 0 || n.indexOf('pagar') >= 0 || n.indexOf('custo') >= 0) return 'Despesa';
  if (abaTipo === 'contas') return 'Despesa';
  return Number(valor) < 0 ? 'Despesa' : 'Receita';
}


function fausFinanceiroSituacao_(v, tipo, dataPagamento) {
  const n = String(v || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
  if (n.indexOf('cancel') >= 0) return 'Cancelado';
  if (dataPagamento || n.indexOf('pago') >= 0 || n.indexOf('quit') >= 0 || n.indexOf('baix') >= 0 || n === 'sim' || n === 'true') {
    return tipo === 'Receita' ? 'Recebido' : 'Pago';
  }
  if (n.indexOf('receb') >= 0) return 'Recebido';
  if (n.indexOf('venc') >= 0) return 'Vencido';
  return n ? v : 'Pendente';
}


function fausFinanceiroObjetosAba_(tipo, limiteLinhas) {
  try {
    const contexto = FAUS_FINANCEIRO_CONTEXTO_LEITURA;
    const iniciouDescoberta = Date.now();
    const s = fausFinanceiroAba_(tipo, false);
    if (contexto) contexto.descobertaMs += Date.now() - iniciouDescoberta;
    if (!s || fausFinanceiroLinhasLeitura_(s) < 2) return [];
    const h = fausFinanceiroHeadersLeitura_(s);
    if (!h.length) return [];
    const mapa = fausFinanceiroMapaHeaders_(h);
    if (mapa.Valor === undefined) {
      fausFinanceiroStatusErro_('Aba financeira sem coluna de valor reconhecida: ' + s.getName() + '.', { aba: s.getName() });
      return [];
    }
    const totalDados = fausFinanceiroLinhasLeitura_(s) - 1;
    const qtd = limiteLinhas ? Math.min(totalDados, Math.max(1, Number(limiteLinhas))) : totalDados;
    const linhaInicial = 2 + (totalDados - qtd);
    const intervalo = s.getRange(linhaInicial, 1, qtd, h.length);
    const iniciouValores = Date.now();
    const linhas = intervalo.getValues();
    if (contexto) contexto.valoresMs += Date.now() - iniciouValores;
    const iniciouFormatados = Date.now();
    const displays = intervalo.getDisplayValues();
    if (contexto) contexto.formatadosMs += Date.now() - iniciouFormatados;
    if (FAUS_FINANCEIRO_CONTEXTO_LEITURA) {
      FAUS_FINANCEIRO_CONTEXTO_LEITURA.intervalosDadosLidos++;
      FAUS_FINANCEIRO_CONTEXTO_LEITURA.linhasLidas += qtd;
    }
    const iniciouNormalizacao = Date.now();
    const registros = linhas.map((linha, i) => {
      const disp = displays[i];
      const valor = fausFinanceiroNumero_(fausFinanceiroValor_(linha, disp, mapa, 'Valor'));
      const competencia = fausFinanceiroCompetencia_(linha, disp, mapa);
      const vencimento = fausFinanceiroData_(fausFinanceiroValor_(linha, disp, mapa, 'Vencimento')) || competencia;
      const dataPagamento = fausFinanceiroData_(fausFinanceiroValor_(linha, disp, mapa, 'DataPagamento'));
      const tipoMov = fausFinanceiroTipo_(fausFinanceiroValor_(linha, disp, mapa, 'Tipo'), tipo, valor);
      const idReal = fausFinanceiroValor_(linha, disp, mapa, 'ID');
      const registro = {
        _linha: linhaInicial + i,
        _financeiroAba: tipo,
        ID: idReal || ('FIN-' + s.getSheetId() + '-' + (i + 2)),
        Tipo: tipoMov,
        Descricao: seguro_(fausFinanceiroValor_(linha, disp, mapa, 'Descricao')),
        Categoria: seguro_(fausFinanceiroValor_(linha, disp, mapa, 'Categoria')),
        CentroCusto: seguro_(fausFinanceiroValor_(linha, disp, mapa, 'CentroCusto')),
        ClienteID: seguro_(fausFinanceiroValor_(linha, disp, mapa, 'ClienteID')),
        OportunidadeID: seguro_(fausFinanceiroValor_(linha, disp, mapa, 'OportunidadeID')),
        Maquina: seguro_(fausFinanceiroValor_(linha, disp, mapa, 'Maquina')),
        Valor: Math.abs(valor),
        Competencia: competencia,
        Vencimento: vencimento,
        Situacao: fausFinanceiroSituacao_(fausFinanceiroValor_(linha, disp, mapa, 'Situacao'), tipoMov, dataPagamento),
        DataPagamento: dataPagamento,
        FormaPagamento: seguro_(fausFinanceiroValor_(linha, disp, mapa, 'FormaPagamento')),
        DocumentoUrl: seguro_(fausFinanceiroValor_(linha, disp, mapa, 'DocumentoUrl')),
        Observacoes: seguro_(fausFinanceiroValor_(linha, disp, mapa, 'Observacoes')),
        Ativo: fausFinanceiroValor_(linha, disp, mapa, 'Ativo') || 'Sim',
        CriadoEm: fausFinanceiroData_(fausFinanceiroValor_(linha, disp, mapa, 'CriadoEm')),
        AtualizadoEm: fausFinanceiroData_(fausFinanceiroValor_(linha, disp, mapa, 'AtualizadoEm'))
      };
      return registro;
    }).filter(o => {
      const ativo = String(o.Ativo || 'Sim').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
      return ativo !== 'nao' && (o.Descricao || o.Valor || o.Vencimento);
    });
    if (contexto) contexto.normalizacaoMs += Date.now() - iniciouNormalizacao;
    return registros;
  } catch (e) {
    fausLog_('financeiro leitura falhou', { aba: tipo, erro: e.message });
    return [];
  }
}


function fausFinanceiroObjetos_(limiteLancamentos) {
  const todos = []
    .concat(fausFinanceiroObjetosAba_('lancamentos', limiteLancamentos))
    .concat(fausFinanceiroObjetosAba_('contas'));
  const vistos = {};
  return todos.filter(x => {
    const chave = String(x.ID || '');
    if (chave && !/^FIN-\d+-\d+$/.test(chave)) {
      if (vistos[chave]) return false;
      vistos[chave] = true;
    }
    return true;
  });
}


function fausCarregarFinanceiro() {
  return fausFinanceiroComLeitura_(contexto => {
    fausFinanceiroResetStatus_();
    const iniciouLeitura = Date.now();
    const financeiro = fausFinanceiroObjetos_();
    contexto.leituraMs = Date.now() - iniciouLeitura;
    const iniciouResumo = Date.now();
    const resumo = resumo_([], financeiro);
    contexto.resumoMs = Date.now() - iniciouResumo;
    const iniciouSerializacao = Date.now();
    const resposta = serial_({
      meta: {
        hoje: hoje_(),
        financeiroAtualizadoEm: new Date().toISOString(),
        financeiroLeituraVersao: 'leitura-otimizada-v2',
        financeiroDesempenho: null,
        financeiroPlanilha: FAUS_FINANCEIRO_STATUS.planilha,
        financeiroAbas: FAUS_FINANCEIRO_STATUS.abas,
        financeiroErro: FAUS_FINANCEIRO_STATUS.erros.join(' ')
      },
      financeiro: financeiro,
      resumoFinanceiro: {
        receitasMes: resumo.receitasMes,
        despesasMes: resumo.despesasMes,
        resultadoMes: resumo.resultadoMes,
        contasVencidas: resumo.contasVencidas,
        valorVencido: resumo.valorVencido,
        proximasContasPagar: resumo.proximasContasPagar
      }
    });
    contexto.serializacaoMs = Date.now() - iniciouSerializacao;
    resposta.meta.financeiroDesempenho = fausFinanceiroDesempenhoLeitura_();
    return resposta;
  });
}


function fausFinanceiroGarantirHeader_(s, campo) {
  let h = headers_(s);
  const mapa = fausFinanceiroMapaHeaders_(h);
  if (mapa[campo] !== undefined) return mapa[campo] + 1;
  const col = h.length + 1;
  s.getRange(1, col).setValue(campo);
  return col;
}


function fausFinanceiroInserir_(dados) {
  return lock_(() => {
    const s = fausFinanceiroAba_('lancamentos', true);
    ESQUEMAS.FINANCEIRO.forEach(c => fausFinanceiroGarantirHeader_(s, c));
    const h = headers_(s);
    const r = Object.assign({}, dados);
    const a = agora_();
    if (!r.ID) r.ID = id_();
    if (!r.Ativo) r.Ativo = 'Sim';
    if (!r.CriadoEm) r.CriadoEm = a;
    r.AtualizadoEm = a;
    s.appendRow(h.map(k => typeof r[k] === 'string' ? seguro_(r[k]) : (r[k] === undefined ? '' : r[k])));
    auditar_('APP', 'CRIAR', FAUS.abas.financeiro, r.ID || '', r.Descricao || '', r);
    return serial_(r);
  });
}


function fausFinanceiroAtualizar_(id, alt) {
  return lock_(() => {
    const tipos = ['lancamentos', 'contas'];
    for (let i = 0; i < tipos.length; i++) {
      const tipo = tipos[i];
      const s = fausFinanceiroAba_(tipo, false);
      if (!s || s.getLastRow() < 2) continue;
      let h = headers_(s);
      let mapa = fausFinanceiroMapaHeaders_(h);
      let lin = -1;
      const sint = String(id || '').match(/^FIN-(\d+)-(\d+)$/);
      if (sint && Number(sint[1]) === Number(s.getSheetId())) {
        lin = Number(sint[2]);
      } else if (mapa.ID !== undefined) {
        const ids = s.getRange(2, mapa.ID + 1, s.getLastRow() - 1, 1).getDisplayValues();
        ids.some((x, idx) => {
          if (String(x[0]) === String(id)) {
            lin = idx + 2;
            return true;
          }
          return false;
        });
      }
      if (lin < 2 || lin > s.getLastRow()) continue;
      Object.keys(alt || {}).forEach(campo => {
        const col = fausFinanceiroGarantirHeader_(s, campo);
        s.getRange(lin, col).setValue(typeof alt[campo] === 'string' ? seguro_(alt[campo]) : alt[campo]);
      });
      const colAtualizado = fausFinanceiroGarantirHeader_(s, 'AtualizadoEm');
      s.getRange(lin, colAtualizado).setValue(agora_());
      auditar_('APP', 'ATUALIZAR', FAUS.abas.financeiro, id, JSON.stringify(alt), alt);
      return { ok: true, id: id };
    }
    throw new Error('Registro financeiro não encontrado.');
  });
}


function fausSemanaKey_(v) {
  const d = v ? new Date(v) : new Date();
  const dia = d.getDay();
  const diff = dia === 0 ? -6 : 1 - dia;
  d.setDate(d.getDate() + diff);
  return Utilities.formatDate(d, FAUS.timezone, 'yyyy-MM-dd');
}


// Helpers restritos ao módulo Afazeres. Instantes incluem o fuso e milissegundos.
function fausInstanteConclusao_(valor) {
  return Utilities.formatDate(valor || agora_(), FAUS.timezone, "yyyy-MM-dd'T'HH:mm:ss.SSSZ")
    .replace(/([+-]\d{2})(\d{2})$/, '$1:$2');
}

function fausStatusConcluido_(valor) {
  return ['concluido', 'concluida'].includes(String(valor || '').trim().normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '').toLowerCase());
}

function fausPrioridadeTarefa_(valor) {
  const p = String(valor || '').trim().normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
  return p === 'alta' || p.indexOf('prior') >= 0 ? 'Alta' : (p === 'baixa' ? 'Baixa' : 'Normal');
}

function fausValorAfazer_(campo, valor) {
  if (Object.prototype.toString.call(valor) !== '[object Date]') return valor;
  return campo === 'ConcluidoEm' ? fausInstanteConclusao_(valor) : data_(valor);
}


function fausNormalizarTarefa_(d) {
  d = d || {};
  const tipo = String(d.TipoAfazer || d.Tipo || 'comum').toLowerCase();
  const recTipo = String(d.RecorrenciaTipo || '').toLowerCase();
  const r = {
    Titulo: seguro_(d.Titulo || d.TituloAfazer || ''),
    Descricao: seguro_(d.Descricao || ''),
    Area: seguro_(d.Area || d.Categoria || 'Gestão'),
    Prioridade: fausPrioridadeTarefa_(d.Prioridade),
    Responsavel: seguro_(d.Responsavel || 'Arthur'),
    Prazo: data_(d.Prazo || d.Data || ''),
    Status: d.Status || 'Pendente',
    ClienteID: d.ClienteID || '',
    OportunidadeID: d.OportunidadeID || '',
    ProjetoID: seguro_(d.ProjetoID || ''),
    TipoAfazer: tipo === 'meta' ? 'meta' : (tipo === 'recorrente' ? 'recorrente' : 'comum'),
    MetaSemanalQtd: tipo === 'meta' ? Math.max(1, Math.floor(numero_(d.MetaSemanalQtd || d.MetaQtd || 1))) : '',
    RecorrenciaTipo: tipo === 'recorrente' ? (recTipo === 'mensal' ? 'mensal' : 'semanal') : '',
    RecorrenciaDiasMes: seguro_(d.RecorrenciaDiasMes || ''),
    RecorrenciaDiasSemana: seguro_(d.RecorrenciaDiasSemana || ''),
    RecorrenciaInicio: data_(d.RecorrenciaInicio || d.Prazo || d.Data || hoje_()),
    RecorrenciaFim: data_(d.RecorrenciaFim || ''),
    Ativo: 'Sim'
  };
  if (d.MetaSemanalJson) r.MetaSemanalJson = typeof d.MetaSemanalJson === 'string' ? d.MetaSemanalJson : JSON.stringify(d.MetaSemanalJson);
  if (d.ConclusoesJson) r.ConclusoesJson = typeof d.ConclusoesJson === 'string' ? d.ConclusoesJson : JSON.stringify(d.ConclusoesJson);
  if (r.TipoAfazer !== 'meta') r.MetaSemanalQtd = '';
  if (r.TipoAfazer !== 'recorrente') {
    r.RecorrenciaTipo = '';
    r.RecorrenciaDiasMes = '';
    r.RecorrenciaDiasSemana = '';
    r.RecorrenciaInicio = '';
    r.RecorrenciaFim = '';
  }
  return r;
}


function fausNormalizarProjeto_(d) {
  d = d || {};
  const nome = seguro_(d.Nome || d.Titulo || '');
  return {
    Nome: nome,
    Titulo: nome,
    Descricao: seguro_(d.Descricao || ''),
    Status: seguro_(d.Status || 'Ativo'),
    Cor: seguro_(d.Cor || ''),
    Ativo: 'Sim'
  };
}


function fausListarProjetos() {
  return serial_(objetosExistentes_(FAUS.abas.projetos));
}


function fausSalvarProjeto(d) {
  d = d || {};
  const nome = String(d.Nome || d.Titulo || '').trim();
  if (!nome) throw new Error('Informe o nome do projeto.');
  const s = ss_().getSheetByName(FAUS.abas.projetos);
  if (!s) throw new Error('Aba PROJETOS não encontrada.');
  const normalizado = fausNormalizarProjeto_(d);
  if (d.ID) return atualizarExistente_(FAUS.abas.projetos, d.ID, normalizado);
  return inserir_(FAUS.abas.projetos, normalizado, 'APP');
}


function fausExcluirProjeto(id) {
  if (!id) throw new Error('Projeto não informado.');
  return atualizarExistente_(FAUS.abas.projetos, id, { Ativo: 'Não' });
}


function fausListarTarefas() {
  return serial_(fausLerAfazeres_(ss_(), FAUS.abas.tarefas));
}

function fausLerAfazeres_(ss, nome) {
  const s = ss.getSheetByName(nome);
  if (!s) throw new Error('Aba não encontrada: ' + nome + '.');
  const h = headers_(s);
  if (!h.includes('ID')) throw new Error('Aba sem coluna ID: ' + nome + '.');
  if (s.getLastRow() < 2) return [];
  return s.getRange(2, 1, s.getLastRow() - 1, h.length).getValues()
    .map((linha, i) => {
      const item = { _linha: i + 2 };
      h.forEach((campo, j) => {
        item[campo] = fausValorAfazer_(campo, linha[j]);
      });
      return item;
    })
    .filter(item => String(item.Ativo || 'Sim').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase() !== 'nao');
}

function fausCarregarAfazeresAtualizados() {
  const ss = ss_();
  return serial_({ tarefas: fausLerAfazeres_(ss, FAUS.abas.tarefas), projetos: fausLerAfazeres_(ss, FAUS.abas.projetos) });
}


// Escrita restrita aos Afazeres. Leitura, alteração dos mapas e gravação
// compartilham o bloqueio; uma falha ao adquiri-lo nunca autoriza a escrita.
function fausGravarTarefa_(id, preparar, permitirInativa) {
  const trava = LockService.getScriptLock();
  trava.waitLock(10000);
  try {
    const s = ss_().getSheetByName(FAUS.abas.tarefas);
    if (!s) throw new Error('Aba AFAZERES não encontrada.');
    const h = headers_(s);
    const colId = h.indexOf('ID');
    if (colId < 0) throw new Error('Aba AFAZERES sem coluna ID.');
    let linha = 0;
    let row = h.map(() => '');
    if (id) {
      const total = s.getLastRow() - 1;
      const ids = total > 0 ? s.getRange(2, colId + 1, total, 1).getDisplayValues() : [];
      const idx = ids.findIndex(x => String(x[0]) === String(id));
      if (idx < 0) throw new Error('Afazer não encontrado.');
      linha = idx + 2;
      row = s.getRange(linha, 1, 1, h.length).getValues()[0];
    }
    const atual = {};
    h.forEach((campo, i) => { atual[campo] = row[i]; });
    const ativo = String(atual.Ativo || 'Sim').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
    if (id && ativo === 'nao' && !permitirInativa) throw new Error('Este afazer foi excluído. Atualize a lista.');
    const alt = preparar(atual);
    Object.keys(alt).forEach(campo => {
      if (campo !== 'ConcluidoEm' && !h.includes(campo) && alt[campo] !== '' && alt[campo] != null) {
        throw new Error('Aba AFAZERES sem coluna ' + campo + '. Nenhuma alteração foi gravada.');
      }
    });
    // Única extensão necessária: anexar o cabeçalho sem regravar o histórico.
    // Só ocorre na primeira gravação que efetivamente registra uma conclusão.
    if (alt.ConcluidoEm && !h.includes('ConcluidoEm')) {
      if (s.getMaxColumns() < h.length + 1) s.insertColumnsAfter(s.getMaxColumns(), 1);
      s.getRange(1, h.length + 1).setValue('ConcluidoEm');
      h.push('ConcluidoEm');
      row.push('');
    }
    const instante = agora_();
    if (!id) {
      alt.ID = id_();
      if (h.includes('CriadoEm')) alt.CriadoEm = instante;
    }
    if (h.includes('AtualizadoEm')) alt.AtualizadoEm = instante;
    h.forEach((campo, i) => {
      if (Object.prototype.hasOwnProperty.call(alt, campo)) {
        row[i] = typeof alt[campo] === 'string' ? seguro_(alt[campo]) : alt[campo];
      }
    });
    if (id) s.getRange(linha, 1, 1, h.length).setValues([row]);
    else s.appendRow(row);
    const tarefa = {};
    h.forEach((campo, i) => {
      tarefa[campo] = fausValorAfazer_(campo, row[i]);
    });
    auditar_('APP', id ? 'ATUALIZAR' : 'CRIAR', FAUS.abas.tarefas, tarefa.ID,
      id ? JSON.stringify(alt) : tarefa.Titulo, alt);
    SpreadsheetApp.flush();
    // Retornar a linha confirmada elimina a consulta de toda a lista no cliente.
    const resposta = { ok: true, id: tarefa.ID, tarefa: tarefa };
    return serial_(id ? resposta : Object.assign({}, tarefa, resposta));
  } finally {
    trava.releaseLock();
  }
}


function fausSalvarTarefa(d) {
  d = d || {};
  obrig_(d, ['Titulo']);
  return fausGravarTarefa_(d.ID, atual => {
    // Campos ausentes do formulário (descrição, vínculos, fim da recorrência
    // e históricos) permanecem com os valores já gravados na planilha.
    const normalizada = fausNormalizarTarefa_(Object.assign({}, atual, d));
    if (d.ID && !Object.prototype.hasOwnProperty.call(d, 'Status')) delete normalizada.Status;
    if (!d.ID) {
      normalizada.Status = normalizada.TipoAfazer === 'meta' ? 'Ativo' : (normalizada.Status || 'Pendente');
      normalizada.MetaSemanalJson = normalizada.MetaSemanalJson || '{}';
      normalizada.ConclusoesJson = normalizada.ConclusoesJson || '{}';
    }
    if (Object.prototype.hasOwnProperty.call(normalizada, 'Status')) {
      if (fausStatusConcluido_(normalizada.Status)) {
        if (!fausStatusConcluido_(atual.Status)) normalizada.ConcluidoEm = fausInstanteConclusao_();
      } else if (normalizada.TipoAfazer === 'comum') normalizada.ConcluidoEm = '';
    }
    return normalizada;
  });
}


function fausExcluirTarefa(id) {
  if (!id) throw new Error('Afazer não informado.');
  return fausGravarTarefa_(id, () => ({ Ativo: 'Não' }), true);
}


function fausAlternarTarefa(id, ocorrenciaData, concluido) {
  if (!id) throw new Error('Afazer não informado.');
  return fausGravarTarefa_(id, tarefa => {
    if (ocorrenciaData) {
      const conclusoes = fausJson_(tarefa.ConclusoesJson, {});
      if (concluido === false) delete conclusoes[ocorrenciaData];
      else if (!conclusoes[ocorrenciaData]) conclusoes[ocorrenciaData] = { ConcluidoEm: fausInstanteConclusao_() };
      return { ConclusoesJson: JSON.stringify(conclusoes) };
    }
    const alt = { Status: concluido === false ? 'Pendente' : 'Concluído' };
    if (concluido === false) alt.ConcluidoEm = '';
    else if (!fausStatusConcluido_(tarefa.Status)) alt.ConcluidoEm = fausInstanteConclusao_();
    return alt;
  });
}


function fausIncrementarMetaSemanal(id, semanaKey, delta) {
  if (!id) throw new Error('Meta semanal não informada.');
  return fausGravarTarefa_(id, tarefa => {
    const key = semanaKey || fausSemanaKey_(new Date());
    const qtd = Math.max(1, Math.floor(numero_(tarefa.MetaSemanalQtd || 1)));
    const mapa = fausJson_(tarefa.MetaSemanalJson, {});
    const atual = Math.max(0, numero_(mapa[key] || 0));
    mapa[key] = Math.max(0, Math.min(qtd, atual + numero_(delta || 1)));
    const conclusoes = fausJson_(tarefa.ConclusoesJson, {});
    const chaveConclusao = 'meta@' + key;
    const alt = { MetaSemanalJson: JSON.stringify(mapa), Status: 'Ativo' };
    if (mapa[key] >= qtd && atual < qtd) {
      alt.ConcluidoEm = fausInstanteConclusao_();
      conclusoes[chaveConclusao] = { ConcluidoEm: alt.ConcluidoEm };
    } else if (mapa[key] < qtd) {
      delete conclusoes[chaveConclusao];
      alt.ConcluidoEm = '';
    }
    alt.ConclusoesJson = JSON.stringify(conclusoes);
    return alt;
  });
}


function fausRegistrarInteracao(d) {
  d = d || {};


  obrig_(d, ['OportunidadeID', 'Descricao']);


  const interacao = inserir_('INTERACOES', {
    OportunidadeID: d.OportunidadeID,
    ClienteID: d.ClienteID || '',
    Tipo: d.Tipo || 'Follow-up',
    Descricao: d.Descricao,
    DataInteracao: hoje_(),
    ProximaAcao: d.ProximaAcao || '',
    DataProximaAcao: d.DataProximaAcao || '',
    Responsavel: d.Responsavel || 'Arthur'
  }, 'APP');


  atualizar_('OPORTUNIDADES', d.OportunidadeID, {
    ProximaAcao: d.ProximaAcao || '',
    DataProximaAcao: d.DataProximaAcao || '',
    Responsavel: d.Responsavel || 'Arthur'
  });


  return interacao;
}


function fausListarArquivosDrive() {
  const itens = [];
  try {
    const vault = fausObterPastaVault_();
    if (vault) {
      const arquivos = vault.getFiles();
      while (arquivos.hasNext() && itens.length < 25) {
        const a = arquivos.next();
        itens.push({
          id: a.getId(),
          nome: a.getName(),
          icone: '📄',
          url: a.getUrl(),
          tamanho: a.getSize() ? Math.round(a.getSize() / 1024) + ' KB' : '—'
        });
      }
    }
  } catch (e) {}
  return { itens: itens };
}


// ----------------------------------------------------
// RESUMO & BOOTSTRAP BLINDADO (NUNCA FALHA)
// ----------------------------------------------------


function resumo_(ops, fin) {
  const hj = hoje_();
  const mes = hj.slice(0, 7);
  const ab = (ops || []).filter(x => !FAUS.etapasFinais.includes(String(x.Etapa)));
  const ven = ab.filter(x => x.DataProximaAcao && data_(x.DataProximaAcao) < hj);
  const hjA = ab.filter(x => data_(x.DataProximaAcao) === hj);
  const semAcao = ab.filter(x => !data_(x.DataProximaAcao));
  const proximasAcoes = ab
    .filter(x => data_(x.DataProximaAcao) >= hj)
    .sort((a, b) => String(data_(a.DataProximaAcao)).localeCompare(String(data_(b.DataProximaAcao))))
    .slice(0, 5);
  const fec = (ops || []).filter(x => x.Etapa === 'Fechado' && String(x.AtualizadoEm || x.CriadoEm).slice(0, 7) === mes);
  const situacaoFinanceira_ = x => String(x.Situacao || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
  const ativos = (fin || []).filter(x => situacaoFinanceira_(x) !== 'cancelado');
  const mesFinanceiro_ = x => {
    const base = data_(x.Competencia) || data_(x.DataPagamento) || data_(x.Vencimento) || data_(x.CriadoEm);
    return base ? String(base).slice(0, 7) : '';
  };
  const pagos_ = x => ['pago', 'paga', 'recebido', 'recebida'].includes(situacaoFinanceira_(x));
  const rec = ativos
    .filter(x => x.Tipo === 'Receita' && pagos_(x) && mesFinanceiro_(x) === mes)
    .reduce((t, x) => t + numero_(x.Valor), 0);
  const des = ativos
    .filter(x => x.Tipo === 'Despesa' && pagos_(x) && mesFinanceiro_(x) === mes)
    .reduce((t, x) => t + numero_(x.Valor), 0);
  const cv = ativos.filter(x => x.Tipo === 'Despesa' && x.Vencimento && data_(x.Vencimento) <= hj && !pagos_(x));
  const proximasContasPagar = ativos
    .filter(x => x.Tipo === 'Despesa' && x.Vencimento && data_(x.Vencimento) > hj && !pagos_(x))
    .sort((a, b) => String(data_(a.Vencimento)).localeCompare(String(data_(b.Vencimento))))
    .slice(0, 5);


  return {
    acoesVencidas: ven.length,
    acoesHoje: hjA.length,
    oportunidadesSemAcao: semAcao.length,
    proximasAcoes: proximasAcoes,
    vendasMes: fec.length,
    receitasMes: rec,
    despesasMes: des,
    resultadoMes: rec - des,
    contasVencidas: cv.length,
    valorVencido: cv.reduce((t, x) => t + numero_(x.Valor), 0),
    proximasContasPagar: proximasContasPagar
  };
}


function fausMontarDashboardPayload_() {
  fausLog_('fausMontarDashboardPayload inicio');

  const errosBootstrap = [];
  const etapa_ = (nome, fn, padrao) => {
    try {
      return fn();
    } catch (e) {
      const msg = nome + ': ' + e.message;
      errosBootstrap.push(msg);
      fausLog_('fausBootstrap etapa falhou', { etapa: nome, erro: e.message });
      return padrao;
    }
  };

  const c = etapa_('clientes', () => objetosLimite_('CLIENTES', 300), []);
  const o = etapa_('oportunidades', () => objetosLimite_('OPORTUNIDADES', 500), []);
  fausFinanceiroResetStatus_();
  const f = etapa_('financeiro', () => fausFinanceiroObjetos_(200), []);
  if (!f.length) {
    const planilhaNome = FAUS_FINANCEIRO_STATUS.planilha && FAUS_FINANCEIRO_STATUS.planilha.nome;
    const abasLidas = FAUS_FINANCEIRO_STATUS.abas.map(x => x.nome + ' (' + x.linhas + ' linhas)').join(', ');
    fausFinanceiroStatusErro_(
      'Nenhum lançamento financeiro foi lido. Planilha: ' + (planilhaNome || 'não identificada') + '. Abas lidas: ' + (abasLidas || 'nenhuma') + '.',
      { planilha: planilhaNome, abas: FAUS_FINANCEIRO_STATUS.abas }
    );
  }
  const p = [];
  const pr = etapa_('projetos', () => objetosExistentes_(FAUS.abas.projetos, 300), []);
  const m = etapa_('maquinas', () => objetosLimite_('MAQUINAS', 100), []);
  const t = etapa_('tarefas', () => objetosLimite_(FAUS.abas.tarefas, 400), []);


  const nomes = {};
  c.forEach(x => {
    nomes[x.ID] = x.Empresa || x.Nome || x.ID;
  });
  o.forEach(x => {
    x.ClienteNome = nomes[x.ClienteID] || 'Sem cliente';
  });
  p.forEach(x => {
    x.ClienteNome = nomes[x.ClienteID] || x.ClienteNome || '';
  });


  const payload = {
    meta: {
      nome: FAUS.nome,
      versao: FAUS.versao,
      hoje: hoje_(),
      canais: FAUS.canais,
      etapas: FAUS.etapas,
      financeiroPlanilha: FAUS_FINANCEIRO_STATUS.planilha,
      financeiroAbas: FAUS_FINANCEIRO_STATUS.abas,
      financeiroErro: FAUS_FINANCEIRO_STATUS.erros.join(' '),
      bootstrapErro: errosBootstrap.join(' ')
    },
    resumo: resumo_(o, f),
    clientes: c.reverse(),
    oportunidades: o,
    financeiro: f,
    pontos: p,
    projetos: pr,
    maquinas: m,
    tarefas: t,
    obsidian: null,
    drive: { itens: [] }
  };
  fausLog_('fausMontarDashboardPayload ok', {
    clientes: c.length,
    oportunidades: o.length,
    financeiro: f.length,
    pontos: p.length,
    projetos: pr.length,
    maquinas: m.length,
    tarefas: t.length
  });
  return serial_(payload);
}


function fausPayloadPrecisaProjetos_(payload) {
  if (!payload) return false;
  const projetos = Array.isArray(payload.projetos) ? payload.projetos : [];
  if (projetos.length) return false;
  const tarefas = Array.isArray(payload.tarefas) ? payload.tarefas : [];
  return tarefas.some(t => String(t.ProjetoID || '').trim());
}


function fausCompletarProjetosNoPayload_(payload) {
  if (!payload) return payload;
  if (!Array.isArray(payload.projetos)) payload.projetos = [];
  if (fausPayloadPrecisaProjetos_(payload)) {
    payload.projetos = objetosExistentes_(FAUS.abas.projetos, 300);
  }
  return payload;
}


function fausDashboardCacheAba_(criar) {
  const ss = ss_();
  let s = ss.getSheetByName(FAUS_DASHBOARD_CACHE.aba);
  if (!s && criar) {
    s = ss.insertSheet(FAUS_DASHBOARD_CACHE.aba);
    s.getRange(1, 1, 1, 2).setValues([['Chave', 'Valor']]);
    s.setFrozenRows(1);
  }
  return s;
}


function fausDashboardCacheSalvar_(payload) {
  const s = fausDashboardCacheAba_(true);
  const atualizadoEm = Utilities.formatDate(new Date(), FAUS.timezone, 'yyyy-MM-dd HH:mm:ss');
  const json = JSON.stringify(serial_(payload));
  const rows = [
    ['Chave', 'Valor'],
    ['AtualizadoEm', atualizadoEm],
    ['Versao', FAUS.versao],
    ['Bytes', json.length]
  ];
  for (let i = 0; i < json.length; i += FAUS_DASHBOARD_CACHE.chunkSize) {
    const parte = Math.floor(i / FAUS_DASHBOARD_CACHE.chunkSize) + 1;
    rows.push(['PayloadJson_' + ('000' + parte).slice(-3), json.slice(i, i + FAUS_DASHBOARD_CACHE.chunkSize)]);
  }
  s.clearContents();
  s.getRange(1, 1, rows.length, 2).setValues(rows);
  try {
    if (json.length < 90000) {
      CacheService.getScriptCache().put(FAUS_DASHBOARD_CACHE.cacheKey, json, FAUS_DASHBOARD_CACHE.ttlSegundos);
    }
  } catch (e) {}
  return { atualizadoEm: atualizadoEm, bytes: json.length, partes: rows.length - 4 };
}


function fausDashboardCacheLer_() {
  try {
    const cached = CacheService.getScriptCache().get(FAUS_DASHBOARD_CACHE.cacheKey);
    if (cached) return JSON.parse(cached);
  } catch (e) {}

  try {
    const s = fausDashboardCacheAba_(false);
    if (!s || s.getLastRow() < 2) return null;
    const rows = s.getRange(2, 1, s.getLastRow() - 1, 2).getDisplayValues();
    const partes = rows
      .filter(r => /^PayloadJson_\d+$/.test(String(r[0] || '')))
      .sort((a, b) => String(a[0]).localeCompare(String(b[0])))
      .map(r => r[1] || '');
    if (!partes.length) return null;
    const json = partes.join('');
    if (json.length < 90000) {
      try {
        CacheService.getScriptCache().put(FAUS_DASHBOARD_CACHE.cacheKey, json, FAUS_DASHBOARD_CACHE.ttlSegundos);
      } catch (e) {}
    }
    return JSON.parse(json);
  } catch (e) {
    fausLog_('dashboard cache leitura falhou', { erro: e.message });
    return null;
  }
}


function fausAtualizarDashboardCache() {
  const payload = fausMontarDashboardPayload_();
  const salvo = fausDashboardCacheSalvar_(payload);
  return serial_(Object.assign({ ok: true }, salvo));
}


function fausInstalarAtualizadorDashboard() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction && t.getHandlerFunction() === 'fausAtualizarDashboardCache') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('fausAtualizarDashboardCache')
    .timeBased()
    .everyMinutes(5)
    .create();
  const atualizado = fausAtualizarDashboardCache();
  return serial_({ ok: true, gatilho: '5 minutos', cache: atualizado });
}


function fausBootstrap() {
  const payload = fausDashboardCacheLer_();
  if (payload) return serial_(fausCompletarProjetosNoPayload_(payload));
  const rapido = fausBootstrapRapido();
  rapido.meta.dashboardCacheErro = 'Cache ainda não gerado. Rode fausInstalarAtualizadorDashboard no editor do Apps Script.';
  return serial_(rapido);
}


function fausBootstrapAtualizado() {
  const payload = fausMontarDashboardPayload_();
  try {
    fausDashboardCacheSalvar_(payload);
  } catch (e) {
    payload.meta = payload.meta || {};
    payload.meta.dashboardCacheErro = 'Dados lidos da planilha, mas o cache não foi salvo: ' + e.message;
    fausLog_('fausBootstrapAtualizado cache falhou', { erro: e.message });
  }
  return serial_(payload);
}


function fausBootstrapRapido() {
  return serial_({
    meta: {
      nome: FAUS.nome,
      versao: FAUS.versao + '-rapido',
      hoje: hoje_(),
      canais: FAUS.canais,
      etapas: FAUS.etapas,
      bootstrapRapido: true
    },
    resumo: resumo_([], []),
    clientes: [],
    oportunidades: [],
    financeiro: [],
    pontos: [],
    projetos: [],
    maquinas: [],
    tarefas: [],
    obsidian: null,
    drive: { itens: [] }
  });
}


const FAUS_CRM_CANAIS = [
  'Google Ads',
  'Google orgânico',
  'Indicação de operador',
  'Indicação pessoal',
  'Relacionamento do pai',
  'Prospecção ativa',
  'Outros',
  'Não identificado'
];

const FAUS_CRM_STATUS = ['nao_solicitado', 'solicitado', 'enviado', 'aprovado', 'perdido'];

function fausCrmAgoraIso_() {
  return Utilities.formatDate(new Date(), FAUS.timezone, "yyyy-MM-dd'T'HH:mm:ss");
}

function fausCrmAdicionarHorasIso_(horas) {
  const d = new Date();
  d.setHours(d.getHours() + Number(horas || 0));
  return Utilities.formatDate(d, FAUS.timezone, "yyyy-MM-dd'T'HH:mm:ss");
}

function fausCrmValorSerial_(campo, valor) {
  if (Object.prototype.toString.call(valor) !== '[object Date]') return valor;
  if (['CriadoEm', 'AtualizadoEm', 'DataProximaAcao', 'DataInteracao'].includes(campo)) {
    return Utilities.formatDate(valor, FAUS.timezone, "yyyy-MM-dd'T'HH:mm:ss");
  }
  return data_(valor);
}

function fausCrmTexto_(v) {
  return String(v || '').trim();
}

function fausCrmNormalizar_(v) {
  return fausCrmTexto_(v).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/\s+/g, ' ');
}

function fausCrmTelefoneKey_(v) {
  return fausCrmTexto_(v).replace(/\D/g, '');
}

function fausCrmCanal_(v) {
  const texto = fausCrmTexto_(v) || 'Não identificado';
  const achado = FAUS_CRM_CANAIS.find(c => fausCrmNormalizar_(c) === fausCrmNormalizar_(texto));
  return achado || 'Outros';
}

function fausCrmStatus_(v) {
  const status = fausCrmTexto_(v) || 'nao_solicitado';
  if (!FAUS_CRM_STATUS.includes(status)) throw new Error('Status de orçamento inválido.');
  return status;
}

function fausCrmEtapaPorStatus_(status) {
  return {
    nao_solicitado: 'Novo lead',
    solicitado: 'Orçamento necessário',
    enviado: 'Proposta enviada',
    aprovado: 'Fechado',
    perdido: 'Perdido'
  }[status] || 'Novo lead';
}

function fausCrmValidarEstrutura_(abas) {
  const ss = ss_();
  const out = {};
  (abas || ['CLIENTES', 'OPORTUNIDADES', 'INTERACOES']).forEach(nome => {
    const s = ss.getSheetByName(nome);
    if (!s) throw new Error('Estrutura CRM incompatível: aba ausente ' + nome + '.');
    const h = headers_(s).filter(String);
    const obrigatorios = (ESQUEMAS[nome] || []).filter(c => {
      if (nome === 'CLIENTES') return ['ID', 'Nome', 'Empresa', 'Telefone', 'Status', 'Ativo', 'CriadoEm', 'AtualizadoEm', 'CanalOrigem'].includes(c);
      if (nome === 'OPORTUNIDADES') return ['ID', 'ClienteID', 'Titulo', 'Servico', 'Canal', 'Etapa', 'ProximaAcao', 'DataProximaAcao', 'MotivoPerda', 'Ativo', 'CriadoEm', 'AtualizadoEm', 'StatusOrcamento', 'ValorOrcamento', 'ValorVendido', 'DataSolicitacaoOrcamento', 'DataEnvioOrcamento', 'DataAprovacaoOrcamento', 'DataPerdaOrcamento'].includes(c);
      if (nome === 'INTERACOES') return ['ID', 'OportunidadeID', 'ClienteID', 'Tipo', 'Descricao', 'DataInteracao', 'ProximaAcao', 'DataProximaAcao', 'Responsavel', 'CriadoEm'].includes(c);
      return true;
    });
    const faltantes = obrigatorios.filter(c => !h.includes(c));
    if (faltantes.length) {
      throw new Error('Estrutura CRM incompatível em ' + nome + ': faltam ' + faltantes.join(', ') + '.');
    }
    out[nome] = { sheet: s, headers: h };
  });
  return out;
}

function fausCrmObjetosPlanilha_(ctx, nome) {
  const info = ctx[nome];
  const s = info.sheet;
  const h = info.headers;
  if (s.getLastRow() < 2) return [];
  const valores = s.getRange(2, 1, s.getLastRow() - 1, h.length).getValues();
  return valores.map((linha, i) => {
    const obj = { _linha: i + 2 };
    h.forEach((campo, j) => obj[campo] = fausCrmValorSerial_(campo, linha[j]));
    return obj;
  }).filter(obj => {
    if (!Object.prototype.hasOwnProperty.call(obj, 'Ativo')) return true;
    const ativo = fausCrmNormalizar_(obj.Ativo);
    return ativo !== 'nao';
  });
}

function fausCrmAppend_(ctx, nome, dados, origem) {
  const info = ctx[nome];
  const h = info.headers;
  const r = Object.assign({}, dados);
  const a = agora_();
  if (h.includes('ID') && !r.ID) r.ID = id_();
  if (h.includes('Ativo') && !r.Ativo) r.Ativo = 'Sim';
  if (h.includes('CriadoEm') && !r.CriadoEm) r.CriadoEm = a;
  if (h.includes('AtualizadoEm')) r.AtualizadoEm = a;
  info.sheet.appendRow(h.map(k => typeof r[k] === 'string' ? seguro_(r[k]) : (r[k] === undefined ? '' : r[k])));
  try {
    if (ss_().getSheetByName(FAUS.abas.historico)) {
      auditar_(origem || 'APP', 'CRIAR', nome, r.ID || '', r.Titulo || r.Nome || r.Descricao || '', r);
    }
  } catch (e) {}
  return serial_(r);
}

function fausCrmUpdate_(ctx, nome, id, alt) {
  const info = ctx[nome];
  const h = info.headers;
  const c = h.indexOf('ID');
  if (c < 0) throw new Error('Aba sem coluna ID: ' + nome + '.');
  const ids = info.sheet.getRange(2, c + 1, Math.max(info.sheet.getLastRow() - 1, 1), 1).getDisplayValues();
  let lin = -1;
  ids.some((x, i) => {
    if (String(x[0]) === String(id)) {
      lin = i + 2;
      return true;
    }
    return false;
  });
  if (lin < 0) throw new Error('Registro não encontrado em ' + nome + '.');
  const intervalo = info.sheet.getRange(lin, 1, 1, h.length);
  const valoresAtuais = intervalo.getValues()[0];
  const formulasAtuais = intervalo.getFormulas()[0];
  const row = valoresAtuais.map((valor, i) => formulasAtuais[i] || valor);
  h.forEach((k, i) => {
    // Preservar fórmulas e células não editadas, inclusive telefones com #ERROR!.
    if (Object.prototype.hasOwnProperty.call(alt, k) && String(alt[k] == null ? '' : alt[k]) !== String(valoresAtuais[i] == null ? '' : valoresAtuais[i])) {
      row[i] = typeof alt[k] === 'string' ? seguro_(alt[k]) : alt[k];
    }
    if (k === 'AtualizadoEm') row[i] = agora_();
  });
  info.sheet.getRange(lin, 1, 1, h.length).setValues([row]);
  try {
    if (ss_().getSheetByName(FAUS.abas.historico)) {
      auditar_('APP', 'ATUALIZAR', nome, id, JSON.stringify(serial_(alt)), alt);
    }
  } catch (e) {}
  return { ok: true, id: id };
}

function fausCarregarCRM() {
  const ss = ss_();
  const avisos = [];
  const camposClientes = [];
  const camposOportunidades = [];
  try {
    const ctx = fausCrmValidarEstrutura_(['CLIENTES', 'OPORTUNIDADES', 'INTERACOES']);
    camposClientes.push.apply(camposClientes, ctx.CLIENTES.headers);
    camposOportunidades.push.apply(camposOportunidades, ctx.OPORTUNIDADES.headers);
  } catch (e) {
    avisos.push(e.message);
  }

  const lerAba = (nome, limite) => {
    const s = ss.getSheetByName(nome);
    if (!s) {
      avisos.push('Aba não encontrada: ' + nome);
      return [];
    }
    const h = headers_(s);
    if (!h.length || s.getLastRow() < 2) return [];
    const total = s.getLastRow() - 1;
    const qtd = Math.min(total, Math.max(1, Number(limite || total)));
    const inicio = 2 + (total - qtd);
    const valores = s.getRange(inicio, 1, qtd, h.length).getValues();
    return valores.map((linha, i) => {
      const obj = { _linha: inicio + i };
      h.forEach((campo, j) => {
        obj[campo] = fausCrmValorSerial_(campo, linha[j]);
      });
      return obj;
    }).filter(obj => {
      if (!Object.prototype.hasOwnProperty.call(obj, 'Ativo')) return true;
      const ativo = String(obj.Ativo).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
      return ativo !== 'nao';
    });
  };

  const clientes = lerAba('CLIENTES', 1000);
  const oportunidades = lerAba('OPORTUNIDADES', 1500);
  const nomes = {};
  clientes.forEach(c => {
    nomes[c.ID] = c.Empresa || c.Nome || c.ID;
  });
  oportunidades.forEach(o => {
    o.ClienteNome = nomes[o.ClienteID] || o.ClienteNome || 'Sem cliente';
  });

  return serial_({
    ok: true,
    readOnly: false,
    avisos: avisos,
    meta: {
      hoje: hoje_(),
      canais: FAUS_CRM_CANAIS,
      etapas: FAUS.etapas,
      camposClientes: camposClientes.length ? camposClientes : (clientes.length ? Object.keys(clientes[0]).filter(k => k !== '_linha') : []),
      camposOportunidades: camposOportunidades.length ? camposOportunidades : (oportunidades.length ? Object.keys(oportunidades[0]).filter(k => k !== '_linha') : [])
    },
    clientes: clientes,
    oportunidades: oportunidades
  });
}


function fausSalvarCRMComercial(d) {
  return fausCrm2SalvarCliente(d);
}


function fausAtualizarOrcamentoCRM(d) {
  d = d || {};
  const id = fausCrmTexto_(d.OportunidadeID || d.ID);
  if (!id) throw new Error('Informe a oportunidade.');
  const status = fausCrmStatus_(d.StatusOrcamento);
  return lock_(() => {
    const ctx = fausCrmValidarEstrutura_(['OPORTUNIDADES', 'INTERACOES']);
    const oportunidades = fausCrmObjetosPlanilha_(ctx, 'OPORTUNIDADES');
    const atual = oportunidades.find(o => String(o.ID) === String(id));
    if (!atual) throw new Error('Oportunidade não encontrada.');
    const alt = { StatusOrcamento: status, Etapa: fausCrmEtapaPorStatus_(status) };
    if (fausCrmTexto_(d.ValorOrcamento)) alt.ValorOrcamento = numero_(d.ValorOrcamento);
    if (fausCrmTexto_(d.ValorVendido)) alt.ValorVendido = numero_(d.ValorVendido);
    if (fausCrmTexto_(d.MotivoPerda)) alt.MotivoPerda = fausCrmTexto_(d.MotivoPerda);
    if (status === 'solicitado' && !atual.DataSolicitacaoOrcamento) alt.DataSolicitacaoOrcamento = hoje_();
    if (status === 'enviado') {
      if (!atual.DataEnvioOrcamento) alt.DataEnvioOrcamento = fausCrmAgoraIso_();
    }
    if (status === 'aprovado' && !atual.DataAprovacaoOrcamento) alt.DataAprovacaoOrcamento = hoje_();
    if (status === 'perdido' && !atual.DataPerdaOrcamento) alt.DataPerdaOrcamento = hoje_();
    fausCrmUpdate_(ctx, 'OPORTUNIDADES', id, alt);
    fausCrmAppend_(ctx, 'INTERACOES', {
      OportunidadeID: id,
      ClienteID: atual.ClienteID || '',
      Tipo: 'Atualização de orçamento',
      Descricao: 'Status alterado para ' + status,
      DataInteracao: fausCrmAgoraIso_(),
      ProximaAcao: alt.ProximaAcao || atual.ProximaAcao || '',
      DataProximaAcao: alt.DataProximaAcao || atual.DataProximaAcao || '',
      Responsavel: fausCrmTexto_(d.Responsavel) || atual.Responsavel || 'Arthur'
    }, 'CRM');
    return serial_({ ok: true, id: id, alteracoes: alt });
  });
}


function fausAtualizarAcompanhamentoCRM(d) {
  d = d || {};
  const id = fausCrmTexto_(d.OportunidadeID || d.ID);
  if (!id) throw new Error('Informe a oportunidade.');
  const acao = fausCrmTexto_(d.ProximaAcao);
  const data = fausCrmTexto_(d.DataProximaAcao);
  if (!acao || !data) throw new Error('Informe a próxima ação e a data do acompanhamento.');
  return lock_(() => {
    const ctx = fausCrmValidarEstrutura_(['OPORTUNIDADES', 'INTERACOES']);
    const oportunidades = fausCrmObjetosPlanilha_(ctx, 'OPORTUNIDADES');
    const atual = oportunidades.find(o => String(o.ID) === String(id));
    if (!atual) throw new Error('Oportunidade não encontrada.');
    const alt = { ProximaAcao: acao, DataProximaAcao: data };
    fausCrmUpdate_(ctx, 'OPORTUNIDADES', id, alt);
    fausCrmAppend_(ctx, 'INTERACOES', {
      OportunidadeID: id,
      ClienteID: atual.ClienteID || '',
      Tipo: 'Acompanhamento agendado',
      Descricao: acao,
      DataInteracao: fausCrmAgoraIso_(),
      ProximaAcao: acao,
      DataProximaAcao: data,
      Responsavel: fausCrmTexto_(d.Responsavel) || atual.Responsavel || 'Arthur'
    }, 'CRM');
    return serial_({ ok: true, id: id, alteracoes: alt });
  });
}


function fausConcluirAcompanhamentoCRM(d) {
  d = d || {};
  const id = fausCrmTexto_(d.OportunidadeID || d.ID);
  if (!id) throw new Error('Informe a oportunidade.');
  return lock_(() => {
    const ctx = fausCrmValidarEstrutura_(['OPORTUNIDADES', 'INTERACOES']);
    const oportunidades = fausCrmObjetosPlanilha_(ctx, 'OPORTUNIDADES');
    const atual = oportunidades.find(o => String(o.ID) === String(id));
    if (!atual) throw new Error('Oportunidade não encontrada.');
    const novaAcao = fausCrmTexto_(d.ProximaAcao);
    const novaData = fausCrmTexto_(d.DataProximaAcao);
    const alt = novaAcao && novaData
      ? { ProximaAcao: novaAcao, DataProximaAcao: novaData }
      : { ProximaAcao: '', DataProximaAcao: '' };
    fausCrmUpdate_(ctx, 'OPORTUNIDADES', id, alt);
    fausCrmAppend_(ctx, 'INTERACOES', {
      OportunidadeID: id,
      ClienteID: atual.ClienteID || '',
      Tipo: 'Follow-up realizado',
      Descricao: fausCrmTexto_(d.Descricao) || 'Acompanhamento comercial realizado.',
      DataInteracao: fausCrmAgoraIso_(),
      ProximaAcao: novaAcao,
      DataProximaAcao: novaData,
      Responsavel: fausCrmTexto_(d.Responsavel) || atual.Responsavel || 'Arthur'
    }, 'CRM');
    return serial_({ ok: true, id: id, alteracoes: alt });
  });
}


function fausDiagnosticoFinanceiro() {
  return fausFinanceiroComLeitura_(contexto => {
  fausFinanceiroResetStatus_();
    const inicio = Date.now();
    const financeiro = fausFinanceiroObjetos_();
    contexto.leituraMs = Date.now() - inicio;
    return serial_({
      ok: financeiro.length > 0,
      total: financeiro.length,
      desempenho: fausFinanceiroDesempenhoLeitura_(),
      planilha: FAUS_FINANCEIRO_STATUS.planilha,
      abas: FAUS_FINANCEIRO_STATUS.abas,
      erros: FAUS_FINANCEIRO_STATUS.erros,
      amostra: financeiro.slice(0, 5)
    });
  });
}


function fausDiagnostico() {
  const info = {
    ok: true,
    app: FAUS.nome,
    versao: FAUS.versao,
    dataHora: Utilities.formatDate(new Date(), FAUS.timezone, 'yyyy-MM-dd HH:mm:ss'),
    usuario: '',
    planilha: null,
    abas: [],
    erro: ''
  };
  try {
    info.usuario = Session.getActiveUser().getEmail() || 'sem email visivel';
  } catch (e) {
    info.usuario = 'sem permissao para email';
  }
  try {
    const ss = ss_();
    info.planilha = { id: ss.getId(), nome: ss.getName(), url: ss.getUrl() };
    info.abas = ss.getSheets().map(s => ({
      nome: s.getName(),
      linhas: s.getLastRow(),
      colunas: s.getLastColumn()
    }));
  } catch (e) {
    info.ok = false;
    info.erro = e.message;
  }
  fausLog_('fausDiagnostico', info);
  return serial_(info);
}


// ----------------------------------------------------
// CRUD PONTOS DO MAPA (COM POLIGONOS E AREAS)
// ----------------------------------------------------


function fausSalvarPonto(d) {
  fausLog_('fausSalvarPonto entrada', d);
  d = d || {};
  obrig_(d, ['Nome', 'Tipo', 'Latitude', 'Longitude']);
  d.Latitude = Number(String(d.Latitude).replace(',', '.'));
  d.Longitude = Number(String(d.Longitude).replace(',', '.'));
  if (!Number.isFinite(d.Latitude) || !Number.isFinite(d.Longitude)) {
    throw new Error('Coordenadas inválidas.');
  }
  d.Status = d.Status || 'Ativo';
  if (d.ID) {
    return atualizar_('PONTOS_MAPA', d.ID, d);
  }
  return inserir_('PONTOS_MAPA', d, 'APP');
}


function fausExcluirPonto(id) {
  fausLog_('fausExcluirPonto entrada', { id: id });
  return atualizar_('PONTOS_MAPA', id, { Ativo: 'Não' });
}


function fausSalvarCliente(d) {
  d = d || {};
  if (!String(d.Nome || '').trim() && !String(d.Empresa || '').trim()) throw new Error('Informe nome ou empresa.');
  d.Status = d.Status || 'Ativo';
  return inserir_('CLIENTES', d, 'APP');
}


function fausSalvarOportunidade(d) {
  d = d || {};
  obrig_(d, ['Titulo']);
  return inserir_('OPORTUNIDADES', d, 'APP');
}


function fausSalvarFinanceiro(d) {
  fausLog_('fausSalvarFinanceiro entrada', d);
  d = d || {};
  obrig_(d, ['Tipo', 'Descricao', 'Valor', 'Vencimento']);
  d.Valor = numero_(d.Valor);
  d.Situacao = d.Situacao || 'Pendente';
  return fausFinanceiroInserir_(d);
}


function fausAtualizarFinanceiro(id, a) {
  fausLog_('fausAtualizarFinanceiro entrada', { id: id, alteracoes: a });
  return fausFinanceiroAtualizar_(id, a || {});
}


function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('FAUS OS')
    .addItem('Preparar Planilha', 'fausPrepararPlanilha')
    .addSeparator()
    .addItem('Abrir Painel do Dono — TESTE', 'rf2AbrirTeste')
    .addItem('Diagnosticar Rotina RF2 — TESTE', 'rf2Diagnosticar')
    .addItem('Preparar somente abas RF2 — TESTE', 'rf2PrepararTeste')
    .addToUi();
}


function fausPrepararPlanilha() {
  const ss = ss_();
  Object.keys(ESQUEMAS).forEach(n => {
    let s = ss.getSheetByName(n);
    if (!s) s = ss.insertSheet(n);
    const esp = ESQUEMAS[n];
    if (s.getLastRow() === 0) {
      s.getRange(1, 1, 1, esp.length).setValues([esp]);
    } else {
      const at = headers_(s).filter(String);
      const falt = esp.filter(c => !at.includes(c));
      if (falt.length) s.getRange(1, at.length + 1, 1, falt.length).setValues([falt]);
    }
    s.setFrozenRows(1);
    s.getRange(1, 1, 1, s.getLastColumn()).setBackground('#0d2019').setFontColor('#FFFFFF').setFontWeight('bold');
  });
  return { ok: true };
}


function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('FAUS OS')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}


// FAUS CRM2: BEGIN BACKEND
// FAUS CRM 2.0: extensões restritas ao CRM. Não executar migração em massa.
const FAUS_CRM2_SITUACOES = ['Prospect', 'Em contato', 'Sem resposta', 'Interessado', 'Cliente', 'Inativo'];

function fausCrm2Lock_(fn) {
  const trava = LockService.getScriptLock();
  trava.waitLock(10000);
  try { return fn(); } finally { trava.releaseLock(); }
}

function fausCrm2Contexto_() {
  const ctx = fausCrmValidarEstrutura_(['CLIENTES', 'OPORTUNIDADES', 'INTERACOES']);
  Object.keys(ctx).forEach(nome => {
    const cabecalhos = headers_(ctx[nome].sheet);
    if (cabecalhos.some(c=>!String(c).trim()) || new Set(cabecalhos).size !== cabecalhos.length) {
      throw new Error('Estrutura CRM incompatível em ' + nome + ': cabeçalhos vazios ou duplicados. Nenhuma migração foi executada.');
    }
  });
  return ctx;
}

function fausCrm2Ler_(ctx, nome) {
  return fausCrmObjetosPlanilha_(ctx, nome);
}

function fausCrm2Encontrar_(ctx, nome, id) {
  const itens = fausCrm2Ler_(ctx, nome).filter(x => String(x.ID) === String(id));
  if (itens.length !== 1) throw new Error(itens.length ? 'ID duplicado em ' + nome + '. Revise a cópia de teste antes de gravar.' : 'Registro não encontrado em ' + nome + '.');
  return itens[0];
}

function fausCrm2Coluna_(ctx, nome, campo) {
  const info = ctx[nome];
  if (info.headers.includes(campo)) return;
  const coluna = info.headers.length + 1;
  if (info.sheet.getMaxColumns() < coluna) info.sheet.insertColumnsAfter(info.sheet.getMaxColumns(), 1);
  info.sheet.getRange(1, coluna).setValue(campo);
  info.headers.push(campo);
}

function fausCrm2TelefoneAviso_(valor) {
  const texto = fausCrmTexto_(valor);
  if (!texto) return '';
  const digitos = texto.replace(/\D/g, '');
  if (/^#|[eE][+-]?\d/.test(texto) || !(/^(?:\d{10,11}|55\d{10,11})$/.test(digitos))) return 'Revisar telefone';
  return '';
}

function fausCrm2Carregar() {
  const ctx = fausCrm2Contexto_();
  const clientes = fausCrm2Ler_(ctx, 'CLIENTES');
  const oportunidades = fausCrm2Ler_(ctx, 'OPORTUNIDADES');
  const interacoes = fausCrm2Ler_(ctx, 'INTERACOES');
  fausCrm2Projetar_(clientes, oportunidades, interacoes);
  oportunidades.forEach(o => { o.EtapaCRM = fausCrm2Etapa_(o); });
  const acompanhamentos = fausCrm2Rotina_(clientes, oportunidades);
  return serial_({ ok: true, clientes: clientes, oportunidades: oportunidades, interacoes: interacoes, acompanhamentos: acompanhamentos, canais: fausCrm2Canais_(clientes, oportunidades),
    meta: { hoje: hoje_(), etapas: FAUS_CRM2_ETAPAS, canais: Array.from(new Set(FAUS_CRM_CANAIS.concat(clientes.map(c => fausCrmTexto_(c.CanalOrigem)).filter(Boolean)))),
      situacoes: Array.from(new Set(FAUS_CRM2_SITUACOES.concat(clientes.map(c => fausCrmTexto_(c.Status)).filter(Boolean)))) },
    avisosTelefone: clientes.filter(c => fausCrm2TelefoneAviso_(c.Telefone)).map(c => ({ id: c.ID, linha: c._linha, campo: 'Telefone', aviso: fausCrm2TelefoneAviso_(c.Telefone) })) });
}

function fausCrm2SalvarCliente(d) {
  d = d || {};
  if (!fausCrmTexto_(d.Nome) && !fausCrmTexto_(d.Empresa)) throw new Error('Informe o nome ou a empresa.');
  const potencial = fausCrmTexto_(d.Potencial);
  if (potencial && !['Alto', 'Médio', 'Baixo'].includes(potencial)) throw new Error('Potencial inválido.');
  return fausCrm2Lock_(() => {
    const ctx = fausCrm2Contexto_();
    const atual = d.ID ? fausCrm2Encontrar_(ctx, 'CLIENTES', d.ID) : null;
    const alt = {};
    ['Nome', 'Empresa', 'Telefone', 'CanalOrigem', 'Status', 'Potencial'].forEach(campo => {
      if (Object.prototype.hasOwnProperty.call(d, campo)) alt[campo] = fausCrmTexto_(d[campo]);
    });
    if (!atual) {
      const telefone = fausCrmTelefoneKey_(d.Telefone);
      const iguais = fausCrm2Ler_(ctx, 'CLIENTES').filter(c =>
        (telefone.length >= 10 && fausCrmTelefoneKey_(c.Telefone) === telefone)
        || (fausCrmNormalizar_(c.Nome) === fausCrmNormalizar_(d.Nome) && fausCrmNormalizar_(c.Empresa) === fausCrmNormalizar_(d.Empresa)));
      if (iguais.length) throw new Error('Já existe um contato com esses dados. Abra e edite a ficha existente.');
      alt.Status = alt.Status || 'Prospect';
    }
    if (potencial) fausCrm2Coluna_(ctx, 'CLIENTES', 'Potencial');
    let cliente;
    if (atual) {
      fausCrmUpdate_(ctx, 'CLIENTES', atual.ID, alt);
      cliente = Object.assign({}, atual, alt);
    } else cliente = fausCrmAppend_(ctx, 'CLIENTES', alt, 'CRM');
    SpreadsheetApp.flush();
    return serial_({ ok: true, cliente: cliente });
  });
}

function fausCrm2Instante_() {
  return Utilities.formatDate(agora_(), FAUS.timezone, "yyyy-MM-dd'T'HH:mm:ss.SSSZ").replace(/([+-]\d{2})(\d{2})$/, '$1:$2');
}

function fausCrm2DataValida_(valor) {
  const s = fausCrmTexto_(valor);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) return false;
  const d = new Date(s + 'T12:00:00Z');
  return !isNaN(d.getTime()) && d.toISOString().slice(0,10) === s;
}

function fausCrm2EhContato_(i) {
  const tipo = fausCrmNormalizar_(i.Tipo);
  return !['acompanhamento agendado', 'movimentacao no funil', 'atualizacao de orcamento'].includes(tipo);
}

function fausCrm2Projetar_(clientes, oportunidades, interacoes) {
  // INTERACOES é a fonte única dos contatos e seus agendamentos.
  // Projeções são somente leitura; nenhuma observação de cadastro vira interação.
  const ordenadas = interacoes.slice().sort((a,b) => String(a.DataInteracao || a.CriadoEm).localeCompare(String(b.DataInteracao || b.CriadoEm)) || (Number(a._linha) - Number(b._linha)));
  const mapaOpp = Object.create(null), ultimasCliente = Object.create(null), ultimasOpp = Object.create(null), ultimoContato = Object.create(null);
  oportunidades.forEach(o => { mapaOpp[String(o.ID)] = o; });
  ordenadas.forEach(i => {
    const op = mapaOpp[String(i.OportunidadeID || '')];
    const clienteId = String(i.ClienteID || op && op.ClienteID || '');
    if (!clienteId) return;
    if (fausCrm2EhContato_(i)) ultimoContato[clienteId] = i.DataInteracao || i.CriadoEm || '';
    // Eventos de estágio não encerram nem inventam um follow-up.
    if (!fausCrm2EhContato_(i) && fausCrmNormalizar_(i.Tipo) !== 'acompanhamento agendado') return;
    if (i.OportunidadeID) ultimasOpp[String(i.OportunidadeID)] = i;
    else ultimasCliente[clienteId] = i;
  });
  oportunidades.forEach(o => {
    const i = ultimasOpp[String(o.ID)];
    if (i) { o.ProximaAcao = i.ProximaAcao || ''; o.DataProximaAcao = i.DataProximaAcao || ''; }
  });
  clientes.forEach(c => {
    const i = ultimasCliente[String(c.ID)];
    c.UltimoContatoEm = ultimoContato[String(c.ID)] || '';
    // O último contato geral também pode encerrar o agendamento anterior.
    if (i) { c.ProximaAcao = i.ProximaAcao || ''; c.DataProximaAcao = i.DataProximaAcao || ''; }
    else { c.ProximaAcao = c.ProximaAcao || ''; c.DataProximaAcao = c.DataProximaAcao || ''; }
  });
  return { clientes: clientes, oportunidades: oportunidades, interacoes: interacoes };
}

function fausCrm2RegistrarContato(d) {
  d = d || {};
  const clienteId = fausCrmTexto_(d.ClienteID), opId = fausCrmTexto_(d.OportunidadeID);
  const acao = fausCrmTexto_(d.ProximaAcao), data = fausCrmTexto_(d.DataProximaAcao);
  const agendar = d.SomenteAgendar === true || d.SomenteAgendar === 'true';
  const resultado = fausCrmTexto_(d.Resultado);
  const tipos = { respondeu: 'Contato: respondeu', nao_respondeu: 'Contato: não respondeu', interesse: 'Contato: demonstrou interesse', outro: 'Contato: outro' };
  if (!clienteId) throw new Error('Selecione um cliente.');
  if (!agendar && !tipos[resultado]) throw new Error('Selecione o resultado do contato.');
  if (!!acao !== !!data || (data && !fausCrm2DataValida_(data))) throw new Error('Informe uma próxima ação e uma data válida, ou deixe ambos vazios.');
  if (agendar && !data) throw new Error('Defina a ação e a data para reagendar.');
  const requisicao = fausCrmTexto_(d.RequisicaoID);
  if (!requisicao || !/^[A-Za-z0-9_-]{8,100}$/.test(requisicao)) throw new Error('Identificador da interação inválido. Reabra o formulário.');
  return fausCrm2Lock_(() => {
    const ctx = fausCrm2Contexto_();
    fausCrm2Encontrar_(ctx, 'CLIENTES', clienteId);
    if (opId) {
      const op = fausCrm2Encontrar_(ctx, 'OPORTUNIDADES', opId);
      if (String(op.ClienteID) !== clienteId) throw new Error('A oportunidade não pertence a este cliente.');
    }
    const existente = fausCrm2Ler_(ctx, 'INTERACOES').find(i => String(i.ID) === requisicao);
    if (existente) {
      if (String(existente.ClienteID) !== clienteId || String(existente.OportunidadeID || '') !== opId) throw new Error('Identificador já utilizado por outro contato.');
      if (String(existente.ProximaAcao || '') !== acao || String(existente.DataProximaAcao || '') !== data
          || existente.Tipo !== (agendar ? 'Acompanhamento agendado' : tipos[resultado]) || String(existente.Descricao || '') !== fausCrmTexto_(d.Descricao)) {
        throw new Error('Esta interação já foi salva com outros dados. Atualize a ficha e reabra o formulário para um novo registro.');
      }
      return serial_({ok: true, reutilizada: true, interacao: existente});
    }
    // Uma única gravação guarda resultado, observação e próximo acompanhamento.
    const interacao = fausCrmAppend_(ctx, 'INTERACOES', {
      ID: requisicao, ClienteID: clienteId, OportunidadeID: opId,
      Tipo: agendar ? 'Acompanhamento agendado' : tipos[resultado],
      Descricao: fausCrmTexto_(d.Descricao), DataInteracao: fausCrm2Instante_(),
      ProximaAcao: acao, DataProximaAcao: data, Responsavel: fausCrmTexto_(d.Responsavel) || 'Arthur'
    }, 'CRM');
    SpreadsheetApp.flush();
    return serial_({ok: true, interacao: interacao});
  });
}

function fausCrm2Fechada_(o) {
  return ['Ganho', 'Perdido'].includes(fausCrm2Etapa_(o));
}

function fausCrm2Rotina_(clientes, oportunidades) {
  const lista = [], hoje = hoje_(), mapa = Object.create(null);
  clientes.forEach(c => { mapa[String(c.ID)] = c; });
  const incluir = (c, o, acao, valorData) => {
    const data = String(valorData || '').slice(0,10);
    if (!acao || !fausCrm2DataValida_(data)) return;
    lista.push({ chave: (o ? 'o:' + o.ID : 'c:' + c.ID), ClienteID: c.ID, OportunidadeID: o ? o.ID : '',
      ClienteNome: c.Nome || c.Empresa || c.ID, Empresa: c.Empresa || '', OportunidadeTitulo: o ? o.Titulo || o.Servico || '' : '',
      ProximaAcao: acao, DataProximaAcao: data, situacao: data < hoje ? 'atrasado' : data === hoje ? 'hoje' : 'futuro' });
  };
  clientes.forEach(c => incluir(c, null, c.ProximaAcao, c.DataProximaAcao));
  // Uma mudança de etapa não realiza nem cancela um acompanhamento agendado.
  oportunidades.forEach(o => {
    const c = mapa[String(o.ClienteID)];
    if (c) incluir(c, o, o.ProximaAcao, o.DataProximaAcao);
  });
  lista.sort((a,b) => a.DataProximaAcao.localeCompare(b.DataProximaAcao) || a.ClienteNome.localeCompare(b.ClienteNome));
  clientes.forEach(c => {
    const primeira = lista.find(i => String(i.ClienteID) === String(c.ID));
    c.ProximaAcaoResumo = primeira ? primeira.ProximaAcao : '';
    c.DataProximaAcaoResumo = primeira ? primeira.DataProximaAcao : '';
  });
  return lista;
}

const FAUS_CRM2_ETAPAS = ['Demanda identificada', 'Orçamento solicitado', 'Orçamento enviado', 'Negociação', 'Ganho', 'Perdido'];

function fausCrm2Etapa_(o) {
  const etapa = fausCrmNormalizar_(o.Etapa);
  const mapa = {
    'demanda identificada': 'Demanda identificada', 'novo lead': 'Demanda identificada', 'contato iniciado': 'Demanda identificada', 'qualificado': 'Demanda identificada',
    'orcamento solicitado': 'Orçamento solicitado', 'orcamento necessario': 'Orçamento solicitado',
    'orcamento enviado': 'Orçamento enviado', 'proposta enviada': 'Orçamento enviado',
    'negociacao': 'Negociação', 'ganho': 'Ganho', 'ganha': 'Ganho', 'fechado': 'Ganho', 'fechada': 'Ganho', 'perdido': 'Perdido', 'perdida': 'Perdido'
  };
  if (mapa[etapa]) return mapa[etapa];
  if (etapa) return '';
  return {nao_solicitado:'Demanda identificada',solicitado:'Orçamento solicitado',enviado:'Orçamento enviado',aprovado:'Ganho',perdido:'Perdido'}[fausCrmNormalizar_(o.StatusOrcamento)] || '';
}

function fausCrm2Valor_(valor) {
  if (valor == null || String(valor).trim() === '') return '';
  if (!['string', 'number'].includes(typeof valor)) throw new Error('Valor monetário inválido.');
  const s = String(valor).trim();
  const n = typeof valor === 'number' ? valor : Number(s.includes(',') ? s.replace(/\./g,'').replace(',','.') : s);
  if (!Number.isFinite(n) || n < 0) throw new Error('Informe um valor monetário válido e não negativo.');
  return n;
}

function fausCrm2DadosEtapa_(atual, etapa) {
  if (!FAUS_CRM2_ETAPAS.includes(etapa)) throw new Error('Etapa do funil inválida.');
  const alt = { Etapa: etapa, StatusOrcamento: {
    'Demanda identificada':'nao_solicitado', 'Orçamento solicitado':'solicitado', 'Orçamento enviado':'enviado', 'Negociação':'enviado', 'Ganho':'aprovado', 'Perdido':'perdido'
  }[etapa] };
  const campo = {'Orçamento solicitado':'DataSolicitacaoOrcamento','Orçamento enviado':'DataEnvioOrcamento','Ganho':'DataAprovacaoOrcamento','Perdido':'DataPerdaOrcamento'}[etapa];
  if (campo && !atual[campo]) alt[campo] = fausCrm2Instante_();
  return alt;
}

function fausCrm2SalvarOportunidade(d) {
  d = d || {};
  const titulo = fausCrmTexto_(d.Titulo);
  if (!titulo) throw new Error('Descreva a demanda comercial.');
  return fausCrm2Lock_(() => {
    const ctx = fausCrm2Contexto_();
    const atual = d.ID ? fausCrm2Encontrar_(ctx,'OPORTUNIDADES',d.ID) : null;
    const valores = {};
    ['ValorOrcamento','ValorVendido'].forEach(c => {
      if (Object.prototype.hasOwnProperty.call(d,c) && (!atual || String(d[c]) !== String(atual[c] == null ? '' : atual[c]))) valores[c] = fausCrm2Valor_(d[c]);
    });
    const clienteId = String(atual ? atual.ClienteID : d.ClienteID || '');
    const cliente = fausCrm2Encontrar_(ctx,'CLIENTES',clienteId);
    if (atual && d.ClienteID && String(d.ClienteID) !== clienteId) throw new Error('O cliente de origem deve ser preservado.');
    const etapa = fausCrmTexto_(d.Etapa) || (atual ? fausCrm2Etapa_(atual) : 'Demanda identificada');
    if (!FAUS_CRM2_ETAPAS.includes(etapa)) throw new Error('Etapa do funil inválida.');
    const alt = Object.assign({Titulo:titulo},valores);
    // Editar outra informação não normaliza a etapa histórica nem inventa a data do envio.
    if (!atual || etapa !== fausCrm2Etapa_(atual)) Object.assign(alt,fausCrm2DadosEtapa_(atual||{},etapa));
    if (Object.prototype.hasOwnProperty.call(d,'MotivoPerda')) alt.MotivoPerda = fausCrmTexto_(d.MotivoPerda);
    let oportunidade;
    if (atual) {
      fausCrmUpdate_(ctx,'OPORTUNIDADES',atual.ID,alt);
      oportunidade = Object.assign({},atual,alt);
    } else {
      const requisicao = fausCrmTexto_(d.RequisicaoID);
      if (!/^[A-Za-z0-9_-]{8,100}$/.test(requisicao)) throw new Error('Identificador inválido. Reabra o formulário.');
      const existente = fausCrm2Ler_(ctx,'OPORTUNIDADES').find(o=>String(o.ID)===requisicao);
      if (existente) {
        if (String(existente.ClienteID)!==clienteId || existente.Titulo!==titulo) throw new Error('Identificador já utilizado por outra demanda.');
        return serial_({ok:true,reutilizada:true,oportunidade:existente});
      }
      oportunidade = fausCrmAppend_(ctx,'OPORTUNIDADES',Object.assign({ID:requisicao,ClienteID:clienteId,Canal:cliente.CanalOrigem||'',Servico:titulo,Responsavel:fausCrmTexto_(d.Responsavel)||'Arthur'},alt),'CRM');
    }
    SpreadsheetApp.flush();
    return serial_({ok:true,oportunidade:oportunidade});
  });
}

function fausCrm2MoverOportunidade(d) {
  d = d || {};
  return fausCrm2Lock_(() => {
    const ctx = fausCrm2Contexto_(), atual = fausCrm2Encontrar_(ctx,'OPORTUNIDADES',d.ID);
    const etapa = fausCrmTexto_(d.Etapa);
    if (!FAUS_CRM2_ETAPAS.includes(etapa)) throw new Error('Etapa do funil inválida.');
    if (fausCrm2Etapa_(atual) === etapa) return serial_({ok:true,oportunidade:atual});
    const alt = fausCrm2DadosEtapa_(atual,etapa);
    fausCrmUpdate_(ctx,'OPORTUNIDADES',atual.ID,alt);
    SpreadsheetApp.flush();
    return serial_({ok:true,oportunidade:Object.assign({},atual,alt)});
  });
}

function fausCrm2Canais_(clientes, oportunidades) {
  const grupos = new Map(), mapaClientes = new Map(clientes.map(c=>[String(c.ID),c]));
  const grupo = origem => {
    const canal = fausCrmTexto_(origem) || 'Não informado';
    if (!grupos.has(canal)) grupos.set(canal,{canal:canal,clientes:0,oportunidades:0,ganhas:0,valorVendido:null,vendasSemValor:0});
    return grupos.get(canal);
  };
  clientes.forEach(c=>grupo(c.CanalOrigem).clientes++);
  oportunidades.forEach(o=>{
    const cliente = mapaClientes.get(String(o.ClienteID));
    const g = grupo(cliente && cliente.CanalOrigem);
    g.oportunidades++;
    if (fausCrm2Etapa_(o) !== 'Ganho') return;
    g.ganhas++;
    let valor = '';
    try { valor = fausCrm2Valor_(o.ValorVendido); } catch (_) { /* Valor histórico inválido continua intacto. */ }
    if (valor === '') g.vendasSemValor++;
    else g.valorVendido = (g.valorVendido == null ? 0 : g.valorVendido) + valor;
  });
  return Array.from(grupos.values()).sort((a,b)=>b.clientes-a.clientes || a.canal.localeCompare(b.canal,'pt-BR'));
}

// FAUS CRM2: END BACKEND
// FAUS ROTINA RF2: BEGIN BACKEND INTEGRADO

// Rotina melhorada: mesmas cinco abas RF2, Sheets v4 (Sheets). Sem migração ou deploy.

const RF2Core = (() => {
  'use strict';
  const spreadsheetId = '153PTXpCn0wbcjxFEuRl5amXPpvfiX3EGfg3UFwPCGck';
  const schemas = {
    RF2_PROJETOS: ['ID','Nome','Objetivo','Inicio','Prazo','Status','Revisao','PedidoID','CriadoEm','AtualizadoEm'],
    RF2_ENTREGAS: ['ID','ProjetoID','Descricao','Concluida','ConcluidoEm','Revisao','PedidoID','CriadoEm','AtualizadoEm'],
    RF2_ROTINAS: ['ID','ProjetoID','Nome','Frequencia','Inicio','Ativa','Revisao','PedidoID','CriadoEm','AtualizadoEm'],
    RF2_FOCOS: ['ID','PrincipalID','SecundarioID','Revisao','PedidoID','CriadoEm','AtualizadoEm'],
    RF2_EXECUCOES: ['ID','RotinaID','ProjetoID','Periodo','Frequencia','DataReferencia','Concluida','NomeRotina','NomeProjeto','AnteriorID','CriadoEm']
  };
  const fail = message => { throw new Error(message); };
  const text = (v, label, max, optional) => {
    if (typeof v !== 'string') fail(label + ': texto inválido.');
    v = v.trim();
    if ((!optional && !v) || v.length > max) fail(label + ': informe até ' + max + ' caracteres.');
    return v;
  };
  const id = v => /^[A-Za-z0-9][A-Za-z0-9_.:-]{0,119}$/.test(String(v || '')) ? String(v) : fail('ID inválido.');
  const timezone = 'America/Sao_Paulo', dayMs = 86400000;
  const isDate = v => Object.prototype.toString.call(v) === '[object Date]';
  function calendar(y,m,d,h=0,min=0,s=0,ms=0) {
    const value=new Date(Date.UTC(y,m-1,d,h,min,s,ms));
    if(y<2000||y>2099||value.getUTCFullYear()!==y||value.getUTCMonth()!==m-1||value.getUTCDate()!==d||value.getUTCHours()!==h||value.getUTCMinutes()!==min||value.getUTCSeconds()!==s||value.getUTCMilliseconds()!==ms) fail('Data ou horário fora do calendário (2000–2099).');
    return value;
  }
  function serial(v) {
    if(!Number.isFinite(v)||v<36526||v>=73051) fail('Número de data do Sheets inválido (2000–2099).');
    return new Date(Date.UTC(1899,11,30)+Math.round(v*dayMs));
  }
  function stamp(v,tz=timezone) {
    let value;
    if(isDate(v)) {
      if(!Number.isFinite(v.getTime())) fail('Horário de gravação inválido.');
      value=v.toISOString();
    }else{
      if(typeof v==='number')v=serial(v).toISOString().slice(0,-1); // Serial é horário civil da planilha, não UTC.
      if(typeof v!=='string')fail('Horário de gravação inválido.');
      v=v.trim();
      let m=v.match(/^(20\d{2})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2})(?:\.(\d{1,3}))?)?(Z|[+-]\d{2}:?\d{2})?)?$/i);
      if(!m){const br=v.match(/^(\d{2})\/(\d{2})\/(20\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2})(?:\.(\d{1,3}))?)?)?$/);if(br)m=[br[0],br[3],br[2],br[1],br[4],br[5],br[6],br[7],''];}
      if(!m)fail('Horário de gravação inválido. Use ISO com fuso ou data/hora da planilha.');
      const civil=calendar(+m[1],+m[2],+m[3],+(m[4]||0),+(m[5]||0),+(m[6]||0),+String(m[7]||'0').padEnd(3,'0'));
      if(m[8]){
        const zone=m[8].toUpperCase(),offset=zone==='Z'?0:Number(zone.slice(1).replace(':','').slice(0,2))*60+Number(zone.replace(':','').slice(-2));
        if(zone!=='Z'&&(offset>840||Number(zone.replace(':','').slice(-2))>59))fail('Fuso horário inválido.');
        value=new Date(civil.getTime()-(zone[0]==='-'?-offset:offset)*60000).toISOString();
      }else{
        const format="yyyy-MM-dd'T'HH:mm:ss.SSS",local=civil.toISOString().slice(0,-1);
        // Utilities usa as regras de fuso do Google. A releitura impede datas corrigidas silenciosamente e horários inexistentes no horário de verão.
        const instant=Utilities.parseDate(local,tz,format);
        if(!Number.isFinite(instant.getTime())||Utilities.formatDate(instant,tz,format)!==local)fail('Horário local inexistente no fuso da planilha.');
        value=instant.toISOString();
      }
    }
    if(!/^20\d{2}-/.test(value))fail('Horário de gravação fora do intervalo 2000–2099.');
    return value;
  }
  const date = (v, optional, tz=timezone) => {
    if(typeof v==='string')v=v.trim();
    if(optional&&v==='')return '';
    try{
      if(isDate(v)){if(!Number.isFinite(v.getTime()))fail('Date inválido.');v=Utilities.formatDate(v,tz,'yyyy-MM-dd');}
      else if(typeof v==='number')v=serial(v).toISOString().slice(0,10);
      if(typeof v!=='string')fail('Formato inválido.');
      const br=v.match(/^(\d{2})\/(\d{2})\/(20\d{2})$/);
      if(br)v=br[3]+'-'+br[2]+'-'+br[1];
      if(!/^20\d{2}-\d{2}-\d{2}$/.test(v))v=Utilities.formatDate(new Date(stamp(v,tz)),tz,'yyyy-MM-dd');
      if(!/^20\d{2}-\d{2}-\d{2}$/.test(v))fail('Formato inválido.');
      calendar(+v.slice(0,4),+v.slice(5,7),+v.slice(8,10));return v;
    }catch(e){fail('Data inválida (2000–2099): '+String(e.message||e));}
  };
  const month = v => /^20\d{2}-(0[1-9]|1[0-2])$/.test(v || '') ? v : fail('Mês inválido.');
  const revision = (v, min=1) => {
    // Aceita inteiros decimais em texto; rejeita vazios, frações e coerções ambíguas.
    if (typeof v === 'string' && /^[+-]?\d+(?:\.0+)?$/.test(v.trim())) v = Number(v.trim());
    return Number.isSafeInteger(v) && v >= min ? v : fail('Revisão inválida.');
  };
  const bool = v => {
    if (typeof v === 'string') v = v.trim();
    if (v === true || v === 'TRUE') return true;
    if (v === false || v === 'FALSE') return false;
    fail('Valor de conclusão/ativação inválido.');
  };
  const choice = (v, options) => options.includes(v) ? v : fail('Opção inválida: ' + v);
  const active = p => p && ['planejado','ativo'].includes(p.Status);
  const period = (frequency, day) => {
    day=date(day);
    if (frequency === 'diaria') return day;
    choice(frequency, ['semanal']);
    const d = new Date(day + 'T12:00:00Z');
    d.setUTCDate(d.getUTCDate() - (d.getUTCDay() + 6) % 7);
    return d.toISOString().slice(0,10);
  };
  const eventKey = e => e.RotinaID + '|' + e.Frequencia + '|' + e.Periodo;
  const cell = v => ({ userEnteredValue: typeof v === 'boolean' ? {boolValue:v} : typeof v === 'number' ? {numberValue:v} : {stringValue:String(v == null ? '' : v)} });
  function writeRow(sheetId, rowIndex, values) {
    return { updateCells: { range: {sheetId, startRowIndex:rowIndex, endRowIndex:rowIndex+1, startColumnIndex:0, endColumnIndex:values.length}, rows:[{values:values.map(cell)}], fields:'userEnteredValue' } };
  }
  function metadata(meta) {
    if (!meta || meta.spreadsheetId !== spreadsheetId || !Array.isArray(meta.sheets)) fail('Destino inválido. Apenas a planilha de teste autorizada é aceita.');
    return meta.sheets.map(s => s.properties);
  }
  function decodeSheets(response) {
    const grids = {};
    (response.sheets || []).forEach(s => {
      const title = s.properties.title;
      if (!schemas[title]) return;
      const blocks = s.data || [];
      if (blocks.length > 1) fail('Resposta de leitura inesperada: ' + title);
      const b = blocks[0] || {};
      if (b.startRow || b.startColumn) fail('Leitura deve começar em A1.');
      grids[title] = (b.rowData || []).map(r => (r.values || []).map(c => {
        const v = c.userEnteredValue || {};
        if ('formulaValue' in v) fail('Fórmulas não são permitidas nas abas RF2: ' + title);
        if ('stringValue' in v) return v.stringValue;
        if ('numberValue' in v) return v.numberValue;
        if ('boolValue' in v) return v.boolValue;
        return '';
      }));
    });
    return grids;
  }
  function parse(meta, grids, allowMissing, tolerant=false) {
    const props = metadata(meta), tables = {}, issues=[], badHistory=new Set(),tz=meta.properties&&meta.properties.timeZone||timezone;
    function check(name,row,fn){
      try{fn();return true;}catch(e){
        const field=e.rf2Field||'registro',column=schemas[name].indexOf(field),line=row._row+1;
        const address=name+'!'+String.fromCharCode(65+Math.max(0,column))+line;
        const message=address+' ('+field+'): '+String(e.message||e);
        if(!tolerant)fail(message);
        const raw=field==='registro'?row.ID:row[field];
        issues.push({aba:name,linha:line,id:String(row.ID||''),campo:field,celula:address,valor:String(raw==null?'':raw),mensagem:message});
        if(name==='RF2_EXECUCOES')badHistory.add(row.RotinaID);
        return false;
      }
    }
    Object.keys(schemas).forEach(name => {
      const p = props.find(x => x.title === name), headers = schemas[name];
      if (!p) { if (allowMissing) return; fail('Estrutura ausente. Execute rf2PrepararTeste: ' + name); }
      if (p.sheetType && p.sheetType !== 'GRID' || p.gridProperties.columnCount !== headers.length || p.gridProperties.rowCount > 20000) fail('Dimensões incompatíveis em ' + name + '. Revise a estrutura sem apagar dados.');
      const rows = grids[name];
      if (!rows || JSON.stringify(rows[0]) !== JSON.stringify(headers)) fail('Cabeçalhos incompatíveis em ' + name + '. Nenhum dado foi alterado.');
      const records = [], ids = new Map();
      rows.slice(1).forEach((values,i) => {
        if (!values.some(v => v !== '')) return;
        if (values.length > headers.length) fail('Colunas inesperadas em ' + name);
        const row = {_row:i+1};
        headers.forEach((h,j) => row[h] = values[j] === undefined ? '' : values[j]);
        ids.set(row.ID,(ids.get(row.ID)||0)+1); records.push(row);
      });
      // A API pode devolver linhas vazias por causa da formatação. Não as conte como registros.
      tables[name] = {props:p, rows:records.filter(row=>check(name,row,()=>{
        id(row.ID);if(ids.get(row.ID)>1)fail('ID duplicado em '+name+'. Revise os dados.');
        validateRows(name,[row],tz);
      })), nextRow:records.length?records[records.length-1]._row+1:1};
    });
    const rowsOf = name => tables[name] ? tables[name].rows : [];
    const projects = rowsOf('RF2_PROJETOS');
    ['RF2_ENTREGAS','RF2_ROTINAS'].forEach(name => {if(tables[name])tables[name].rows=rowsOf(name).filter(r=>check(name,r,()=>{
      if (!projects.some(p => p.ID === r.ProjetoID)) fail('Projeto ausente para ' + r.ID);
    }));});
    if(tables.RF2_FOCOS)tables.RF2_FOCOS.rows=rowsOf('RF2_FOCOS').filter(r=>check('RF2_FOCOS',r,()=>[r.PrincipalID,r.SecundarioID].filter(Boolean).forEach(pid => {
      if (!projects.some(p => p.ID === pid)) fail('Foco aponta para projeto ausente.');
    })));
    const latest = {};
    if(tables.RF2_EXECUCOES)tables.RF2_EXECUCOES.rows=rowsOf('RF2_EXECUCOES').filter(e=>check('RF2_EXECUCOES',e,()=>{
      const r = rowsOf('RF2_ROTINAS').find(x => x.ID === e.RotinaID);
      if (!r || r.ProjetoID !== e.ProjetoID) fail('Execução sem rotina/projeto correspondente.');
      const k = eventKey(e);
      if (e.AnteriorID !== (latest[k] ? latest[k].ID : '')) fail('Histórico inconsistente. Revise a sequência de execuções.');
      latest[k] = e;
    }));
    // Uma cadeia incompleta não pode aparecer como uma conclusão confiável.
    if(tolerant&&badHistory.size){
      if(tables.RF2_ROTINAS)tables.RF2_ROTINAS.rows=rowsOf('RF2_ROTINAS').filter(r=>!badHistory.has(r.ID)||check('RF2_ROTINAS',r,()=>fail('Histórico desta atividade contém registro inválido. Revise antes de continuar.')));
      if(tables.RF2_EXECUCOES)tables.RF2_EXECUCOES.rows=rowsOf('RF2_EXECUCOES').filter(e=>!badHistory.has(e.RotinaID));
      Object.keys(latest).forEach(k=>{if(badHistory.has(latest[k].RotinaID))delete latest[k];});
    }
    return {tables,latest,issues,timezone:tz};
  }
  function validateRows(name,rows,tz=timezone) {
    rows.forEach(r => {
      const normalizeField=(field,fn)=>{try{r[field]=fn(r[field]);}catch(e){e.rf2Field=field;throw e;}};
      const dayField=(field,optional)=>normalizeField(field,v=>date(v,optional,tz));
      const timeField=field=>normalizeField(field,v=>stamp(v,tz));
      timeField('CriadoEm');
      if (name !== 'RF2_EXECUCOES') {
        normalizeField('Revisao',revision);
        id(r.PedidoID); timeField('AtualizadoEm');
      }
      if (name === 'RF2_PROJETOS') {
        text(r.Nome,'Nome',120); text(r.Objetivo,'Objetivo',3000,true);
        dayField('Inicio',true); dayField('Prazo',true); choice(r.Status,['planejado','ativo','concluido','arquivado']);
        if (r.Inicio && r.Prazo && r.Prazo < r.Inicio) fail('Prazo anterior ao início.');
      } else if (name === 'RF2_ENTREGAS') {
        id(r.ProjetoID); text(r.Descricao,'Entrega',1000); normalizeField('Concluida',bool);
        if (r.Concluida) timeField('ConcluidoEm'); else if (r.ConcluidoEm !== '') fail('Horário de entrega pendente inválido.');
      } else if (name === 'RF2_ROTINAS') {
        id(r.ProjetoID); text(r.Nome,'Atividade',240); choice(r.Frequencia,['diaria','semanal']); dayField('Inicio'); normalizeField('Ativa',bool);
      } else if (name === 'RF2_FOCOS') {
        month(r.ID); [r.PrincipalID,r.SecundarioID].filter(Boolean).forEach(id);
        if (r.PrincipalID && r.PrincipalID === r.SecundarioID) fail('Principal e secundário devem ser diferentes.');
      } else {
        id(r.RotinaID); id(r.ProjetoID); dayField('DataReferencia');dayField('Periodo'); normalizeField('Concluida',bool);
        if (period(r.Frequencia,r.DataReferencia) !== r.Periodo) fail('Período inválido no histórico.');
        text(r.NomeRotina,'Atividade',240); text(r.NomeProjeto,'Projeto',120); if (r.AnteriorID) id(r.AnteriorID);
      }
    });
  }
  function setup(meta,grids) {
    const ctx = parse(meta,grids,true), props = metadata(meta), used = new Set(props.map(p=>p.sheetId));
    const requests = [], created = [];
    let sheetId = 1900000100;
    Object.keys(schemas).forEach(name => {
      if (ctx.tables[name]) return;
      while (used.has(sheetId)) sheetId++;
      used.add(sheetId);
      const headers = schemas[name];
      requests.push({addSheet:{properties:{sheetId,title:name,gridProperties:{rowCount:1000,columnCount:headers.length,frozenRowCount:1}}}});
      requests.push(writeRow(sheetId,0,headers));
      requests.push({repeatCell:{range:{sheetId,startRowIndex:0,endRowIndex:1},cell:{userEnteredFormat:{backgroundColor:{red:0.08,green:0.25,blue:0.17},textFormat:{bold:true,foregroundColor:{red:1,green:1,blue:1}}}},fields:'userEnteredFormat'}});
      created.push(name); sheetId++;
    });
    return {requests,created};
  }
  const clean = r => Object.fromEntries(Object.entries(r).filter(([k])=>k !== '_row'));
  function view(ctx,day,today) {
    day=date(day); today=date(today);
    const t = ctx.tables, counts = {};
    t.RF2_ENTREGAS.rows.forEach(e=>{
      const c=counts[e.ProjetoID]||(counts[e.ProjetoID]={total:0,done:0});c.total++;if(e.Concluida)c.done++;
    });
    return {
      ok:true,meta:{spreadsheetId,hoje:today,data:day,mes:day.slice(0,7),timezone:ctx.timezone||timezone,protocolo:2,problemas:ctx.issues||[],gravacaoLiberada:!(ctx.issues||[]).length},
      projetos:t.RF2_PROJETOS.rows.map(p=>{
        const c=counts[p.ID]||{total:0,done:0};
        return Object.assign(clean(p),{TotalEntregas:c.total,EntregasConcluidas:c.done,Progresso:c.total?Math.round(c.done/c.total*100):0});
      }),
      entregas:t.RF2_ENTREGAS.rows.map(clean),
      rotinas:t.RF2_ROTINAS.rows.map(r=>{
        const last = ctx.latest[r.ID+'|'+r.Frequencia+'|'+period(r.Frequencia,day)];
        return Object.assign(clean(r),{Prevista:r.Ativa && day>=r.Inicio,Concluida:!!last && last.Concluida,UltimaExecucaoID:last?last.ID:''});
      }),
      foco:clean(t.RF2_FOCOS.rows.find(f=>f.ID===day.slice(0,7)) || {ID:day.slice(0,7),PrincipalID:'',SecundarioID:'',Revisao:0}),
      historico:t.RF2_EXECUCOES.rows.map(clean).reverse()
    };
  }
  function plan(ctx,command,today,now) {
    today=date(today);now=stamp(now);
    if((ctx.issues||[]).length)fail('Há registros inválidos. Nenhuma alteração foi gravada. Execute rf2Diagnosticar: '+ctx.issues[0].mensagem);
    if (!command || typeof command !== 'object') fail('Pedido inválido.');
    const requestId = id(command.PedidoID), d = command.dados || {}, t = ctx.tables;
    const type = choice(command.tipo,['projeto','entrega','rotina','focos','execucao']);
    const name = {projeto:'RF2_PROJETOS',entrega:'RF2_ENTREGAS',rotina:'RF2_ROTINAS',focos:'RF2_FOCOS',execucao:'RF2_EXECUCOES'}[type];
    const table = t[name];
    const project = pid => t.RF2_PROJETOS.rows.find(p=>p.ID===id(pid)) || fail('Projeto não encontrado.');
    const editable = pid => active(project(pid)) ? project(pid) : fail('Reative o projeto para alterar suas atividades/entregas.');
    let row, old, key;
    if (type === 'execucao') {
      // PedidoID é também o ID do evento: repetir a requisição não duplica o histórico.
      if (table.rows.some(e=>e.ID===requestId)) return {requests:[],id:requestId,repetido:true};
      const r = t.RF2_ROTINAS.rows.find(x=>x.ID===id(d.RotinaID)) || fail('Rotina não encontrada.');
      const p = editable(r.ProjetoID), day = date(d.DataReferencia), done = bool(d.Concluida);
      if (day > today) fail('Não é permitido registrar uma conclusão futura.');
      const reference = period(r.Frequencia,day);
      key = r.ID + '|' + r.Frequencia + '|' + reference;
      old = ctx.latest[key];
      if ((d.AnteriorID || '') !== (old ? old.ID : '')) fail('Conflito: a execução mudou em outra sessão. Recarregue os dados.');
      if (!r.Ativa || day < r.Inicio) fail('Rotina inativa ou anterior ao início.');
      if (!old && !done || old && old.Concluida === done) return {requests:[],id:old?old.ID:'',repetido:true};
      row = {ID:requestId,RotinaID:r.ID,ProjetoID:p.ID,Periodo:reference,Frequencia:r.Frequencia,DataReferencia:day,Concluida:done,NomeRotina:r.Nome,NomeProjeto:p.Nome,AnteriorID:old?old.ID:'',CriadoEm:now};
      old = null; // Histórico é sempre acrescido, nunca reescrito.
    } else {
      const entityId = type === 'focos' ? month(d.ID) : id(d.ID);
      old = table.rows.find(r=>r.ID===entityId);
      if (old && old.PedidoID===requestId) return {requests:[],id:entityId,repetido:true};
      if (revision(d.Revisao,0) !== (old?old.Revisao:0)) fail('Conflito: registro alterado em outra sessão. Recarregue os dados.');
      row = {ID:entityId,Revisao:(old?old.Revisao:0)+1,PedidoID:requestId,CriadoEm:old?old.CriadoEm:now,AtualizadoEm:now};
      if (type === 'projeto') {
        Object.assign(row,{Nome:text(d.Nome,'Nome',120),Objetivo:text(d.Objetivo,'Objetivo',3000,true),Inicio:date(d.Inicio,true),Prazo:date(d.Prazo,true),Status:choice(d.Status,['planejado','ativo','concluido','arquivado'])});
      } else if (type === 'entrega') {
        editable(d.ProjetoID);
        if (old && old.ProjetoID!==d.ProjetoID) fail('Não é permitido transferir uma entrega.');
        const done=bool(d.Concluida);
        Object.assign(row,{ProjetoID:id(d.ProjetoID),Descricao:text(d.Descricao,'Entrega',1000),Concluida:done,ConcluidoEm:done?(old && old.Concluida?old.ConcluidoEm:now):''});
      } else if (type === 'rotina') {
        editable(d.ProjetoID);
        if (old && old.ProjetoID!==d.ProjetoID) fail('Não é permitido transferir uma rotina.');
        const frequency=choice(d.Frequencia,['diaria','semanal']), start=date(d.Inicio);
        if (old && (old.Frequencia!==frequency || old.Inicio!==start) && t.RF2_EXECUCOES.rows.some(e=>e.RotinaID===old.ID)) fail('Esta rotina já tem histórico. Para mudar frequência/início, desative-a e crie outra.');
        Object.assign(row,{ProjetoID:id(d.ProjetoID),Nome:text(d.Nome,'Atividade',240),Frequencia:frequency,Inicio:start,Ativa:bool(d.Ativa)});
      } else {
        const primary=d.PrincipalID || '', secondary=d.SecundarioID || '';
        [primary,secondary].filter(Boolean).forEach(editable);
        Object.assign(row,{PrincipalID:primary,SecundarioID:secondary});
      }
    }
    validateRows(name,[row]);
    const rowIndex=old?old._row:table.nextRow, requests=[];
    if (rowIndex>=20000) fail('Limite de 19.999 registros nesta aba. Arquivamento técnico necessário.');
    if (rowIndex>=table.props.gridProperties.rowCount) requests.push({appendDimension:{sheetId:table.props.sheetId,dimension:'ROWS',length:Math.min(500,20000-table.props.gridProperties.rowCount)}});
    requests.push(writeRow(table.props.sheetId,rowIndex,schemas[name].map(h=>row[h])));
    const effects=[{name,rowIndex,row}];
    // Nome/dados do projeto e posição mensal são uma única operação atômica.
    if(type==='projeto' && d.Posicao!==undefined){
      const position=choice(d.Posicao,['principal','secundario','nenhum']),m=month(d.Mes||today.slice(0,7));
      const ft=t.RF2_FOCOS,f=ft.rows.find(x=>x.ID===m),before=f||{PrincipalID:'',SecundarioID:''};
      let primary=before.PrincipalID===row.ID?'':before.PrincipalID,secondary=before.SecundarioID===row.ID?'':before.SecundarioID;
      if(active(row)&&position==='principal')primary=row.ID;
      if(active(row)&&position==='secundario')secondary=row.ID;
      if(primary!==before.PrincipalID||secondary!==before.SecundarioID){
        if(revision(d.FocoRevisao,0)!==(f?f.Revisao:0))fail('Os projetos do mês foram alterados em outra janela. Recarregue antes de salvar.');
        const fr={ID:m,PrincipalID:primary,SecundarioID:secondary,Revisao:(f?f.Revisao:0)+1,PedidoID:requestId,CriadoEm:f?f.CriadoEm:now,AtualizadoEm:now};
        validateRows('RF2_FOCOS',[fr]);
        const fi=f?f._row:ft.nextRow;
        if(fi>=20000)fail('Limite de registros dos focos mensais atingido.');
        if(fi>=ft.props.gridProperties.rowCount)requests.push({appendDimension:{sheetId:ft.props.sheetId,dimension:'ROWS',length:Math.min(500,20000-ft.props.gridProperties.rowCount)}});
        requests.push(writeRow(ft.props.sheetId,fi,schemas.RF2_FOCOS.map(h=>fr[h])));
        effects.push({name:'RF2_FOCOS',rowIndex:fi,row:fr});
      }
    }
    return {requests,effects,id:row.ID,repetido:false};
  }
  function applyEffects(ctx,effects){
    (effects||[]).forEach(e=>{
      validateRows(e.name,[e.row]);
      const table=ctx.tables[e.name],row=Object.assign({_row:e.rowIndex},e.row),i=table.rows.findIndex(x=>x.ID===row.ID);
      if(i<0)table.rows.push(row);else table.rows[i]=row;
      table.nextRow=Math.max(table.nextRow,e.rowIndex+1);
      if(e.name==='RF2_EXECUCOES')ctx.latest[eventKey(row)]=row;
    });
    return ctx;
  }
  function patch(ctx,command,result,day,today){
    const data=view(ctx,day,today),pid=command.tipo==='projeto'?result.id:command.dados.ProjetoID||ctx.tables.RF2_ROTINAS.rows.find(r=>r.ID===command.dados.RotinaID)?.ProjetoID;
    const affected=command.tipo==='rotina'?data.rotinas.filter(r=>r.ID===result.id):command.tipo==='execucao'?data.rotinas.filter(r=>r.ID===command.dados.RotinaID):[];
    return {meta:data.meta,projetos:data.projetos.filter(p=>p.ID===pid),entregas:command.tipo==='entrega'?data.entregas.filter(e=>e.ID===result.id):[],rotinas:affected,
      historico:command.tipo==='execucao'?data.historico.filter(e=>e.ID===result.id):[],foco:data.foco};
  }
  return {spreadsheetId,schemas,metadata,decodeSheets,parse,setup,plan,view,period,active,date,stamp,writeRow,applyEffects,patch};
})();


/** Sheets v4. Sem cache persistente e sem acesso a outra planilha pela Rotina. */
function rf2Api_(fn){
  if(typeof Sheets==='undefined')throw new Error('Ative Google Sheets API v4, identificador Sheets, em Serviços + no projeto de teste.');
  try{return fn();}catch(e){
    const message=String(e&&e.message||e);
    if(/permission|permiss|forbidden|insufficient.*scope|access denied/i.test(message))throw new Error('O Google recusou o acesso. Confira a permissão de edição da planilha e autorize o serviço Sheets. Detalhe: '+message);
    if(/quota|rate limit|too many/i.test(message))throw new Error('O Google limitou temporariamente as consultas. Aguarde um instante e tente novamente.');
    throw new Error('Falha na comunicação com o Google Sheets: '+message);
  }
}
function rf2Metadata_(){
  const result=rf2Api_(()=>Sheets.Spreadsheets.get(RF2Core.spreadsheetId,{fields:'spreadsheetId,properties(title,timeZone),sheets(properties)'}));
  RF2Core.metadata(result);return result;
}
function rf2Grids_(meta){
  const targets=RF2Core.metadata(meta).filter(p=>RF2Core.schemas[p.title]);
  if(!targets.length)return {};
  targets.forEach(p=>{if(p.gridProperties.rowCount>20000)throw new Error('Aba excede o limite de leitura: '+p.title);});
  const ranges=targets.map(p=>"'"+p.title+"'!A:"+String.fromCharCode(64+RF2Core.schemas[p.title].length));
  const response=rf2Api_(()=>Sheets.Spreadsheets.get(RF2Core.spreadsheetId,{ranges,fields:'spreadsheetId,sheets(properties,data(startRow,startColumn,rowData(values(userEnteredValue))))'}));
  return RF2Core.decodeSheets(response);
}
function rf2Read_(tolerant){
  // Uma única chamada traz metadados e células apenas das cinco abas existentes.
  const ranges=Object.keys(RF2Core.schemas).map(name=>"'"+name+"'!A:"+String.fromCharCode(64+RF2Core.schemas[name].length));
  const response=rf2Api_(()=>Sheets.Spreadsheets.get(RF2Core.spreadsheetId,{ranges,fields:'spreadsheetId,properties(timeZone),sheets(properties,data(startRow,startColumn,rowData(values(userEnteredValue))))'}));
  const ctx=RF2Core.parse(response,RF2Core.decodeSheets(response),false,!!tolerant);
  if(ctx.issues.length)console.warn(JSON.stringify({modulo:'RF2',somenteLeitura:true,problemas:ctx.issues}));
  return ctx;
}
function rf2Write_(requests){
  if(requests.length)return rf2Api_(()=>Sheets.Spreadsheets.batchUpdate({requests},RF2Core.spreadsheetId));
}
function rf2CellValue_(cell){
  const v=cell&&cell.userEnteredValue||{};
  if('formulaValue' in v)throw new Error('A confirmação retornou uma fórmula inesperada.');
  if('stringValue' in v)return v.stringValue;
  if('numberValue' in v)return v.numberValue;
  if('boolValue' in v)return v.boolValue;
  return '';
}
function rf2Commit_(plan){
  if(!plan.requests.length)return;
  const ranges=plan.effects.map(e=>"'"+e.name+"'!A"+(e.rowIndex+1)+':'+String.fromCharCode(64+RF2Core.schemas[e.name].length)+(e.rowIndex+1));
  const response=rf2Api_(()=>Sheets.Spreadsheets.batchUpdate({requests:plan.requests,includeSpreadsheetInResponse:true,responseIncludeGridData:true,responseRanges:ranges},RF2Core.spreadsheetId));
  if(response.spreadsheetId!==RF2Core.spreadsheetId||!response.updatedSpreadsheet)throw new Error('O Google recebeu o pedido, mas não devolveu a confirmação das linhas. Confira os dados antes de repetir.');
  // A própria resposta de gravação devolve as células persistidas. Compare todos os valores.
  plan.effects.forEach(e=>{
    const sheet=(response.updatedSpreadsheet.sheets||[]).find(s=>s.properties.title===e.name);
    const block=sheet&&(sheet.data||[]).find(b=>(b.startRow||0)===e.rowIndex&&(b.startColumn||0)===0);
    const cells=block&&block.rowData&&block.rowData[0]&&block.rowData[0].values;
    const expected=RF2Core.schemas[e.name].map(h=>e.row[h]);
    const actual=expected.map((v,i)=>rf2CellValue_(cells&&cells[i]));
    if(!cells||JSON.stringify(actual)!==JSON.stringify(expected))throw new Error('A resposta do Google não confirmou todos os campos salvos. Recarregue para conferir o resultado.');
  });
}
function rf2Lock_(fn){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(15000))throw new Error('Outra gravação está em andamento. Aguarde e tente novamente.');
  try{return fn();}finally{lock.releaseLock();}
}
function rf2Today_(){return Utilities.formatDate(new Date(),'America/Sao_Paulo','yyyy-MM-dd');}


function rf2ValidarDestino_(){
  const current=SpreadsheetApp.getActiveSpreadsheet();
  if(!current || current.getId()!==RF2Core.spreadsheetId)throw new Error('Abra este projeto somente pela planilha de TESTE autorizada.');
}

function rf2Diagnosticar(){
  return rf2Lock_(()=>{
    const meta=rf2Metadata_(),ctx=RF2Core.parse(meta,rf2Grids_(meta),true,true);
    const missing=Object.keys(RF2Core.schemas).filter(name=>!ctx.tables[name]);
    const report={ok:true,somenteLeitura:true,spreadsheetId:RF2Core.spreadsheetId,titulo:meta.properties.title,criar:missing,pronta:missing.length===0,gravacaoLiberada:missing.length===0&&!ctx.issues.length,problemas:ctx.issues};
    console.log(JSON.stringify(report));return report;
  });
}

function rf2PrepararTeste(){
  rf2ValidarDestino_();
  // O diagnóstico e a revisão do plano acontecem ANTES de qualquer escrita.
  const diagnostic=rf2Diagnosticar();
  if(diagnostic.pronta)return diagnostic;
  const ui=SpreadsheetApp.getUi();
  const answer=ui.alert('Preparar Rotina FAUS — TESTE',
    'Destino: '+diagnostic.titulo+'\nID: '+diagnostic.spreadsheetId+'\n\nCriar somente: '+diagnostic.criar.join(', ')+'\n\nNenhuma aba antiga será alterada. Confirmar?',ui.ButtonSet.YES_NO);
  if(answer!==ui.Button.YES)return {ok:false,cancelado:true};
  return rf2Lock_(()=>{
    // Revalida após o diálogo, pois um lock não deve atravessar ui.alert.
    const meta=rf2Metadata_(),plan=RF2Core.setup(meta,rf2Grids_(meta));
    rf2Write_(plan.requests);
    const saved=rf2Read_();
    console.log('Estrutura RF2 confirmada por releitura.');
    return {ok:true,criadas:plan.created,dados:RF2Core.view(saved,rf2Today_(),rf2Today_())};
  });
}

function rf2AbrirTeste(){
  rf2ValidarDestino_();
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('Index').setWidth(1280).setHeight(900),'FAUS OS · Painel do Dono · TESTE');
}

function rf2Carregar(options){
  return rf2Lock_(()=>{
    const today=rf2Today_(),day=options&&options.Data||today;
    return RF2Core.view(rf2Read_(true),day,today);
  });
}

function rf2Salvar(command){
  const started=Date.now();let writeStarted=false;
  try{
    if(!command||command.Versao!==2)throw new Error('O Código.gs e o Index.html são de versões diferentes. Substitua os dois arquivos pelo mesmo pacote e reabra o painel.');
    return rf2Lock_(()=>{
      const today=rf2Today_(),day=RF2Core.date(command&&command.Data||today),readStarted=Date.now();
      const ctx=rf2Read_(),readMs=Date.now()-readStarted,plan=RF2Core.plan(ctx,command,today,new Date().toISOString());
      writeStarted=plan.requests.length>0;
      const writeTime=Date.now();rf2Commit_(plan);const writeMs=Date.now()-writeTime;
      // Somente após a confirmação das células, aplique as alterações à resposta.
      RF2Core.applyEffects(ctx,plan.effects);
      const patch=RF2Core.patch(ctx,command,plan,day,today);
      const metricas={totalMs:Date.now()-started,leituraMs:readMs,gravacaoMs:writeMs,leituras:1,gravacoes:plan.requests.length?1:0};
      console.log(JSON.stringify({modulo:'RF2',operacao:command.tipo,metricas}));
      return {ok:true,id:plan.id,repetido:plan.repetido,patch,metricas};
    });
  }catch(e){
    return {ok:false,erro:{mensagem:String(e&&e.message||e),incerto:writeStarted},metricas:{totalMs:Date.now()-started}};
  }
}


// FAUS ROTINA RF2: END BACKEND INTEGRADO


// FAUS COMPATIBILIDADE: BEGIN CONSULTAS EXISTENTES
function fausCarregarDirecao() {
  return serial_(fausObsidianMvp());
}

function fausCarregarDrive() {
  const drive = fausListarArquivosDrive();
  try {
    const vault = fausObterPastaVault_();
    if (vault) drive.pastaUrl = vault.getUrl();
  } catch (e) {}
  return serial_(drive);
}

/** FAUS OS — Marketing. Consultas somente leitura; não usa aba_()/bootstrap. */
const FAUS_MARKETING_ = Object.freeze({
  spreadsheetId: '1B8KvlFdP-pQGSHmOyRVDMXgQfDy4dBY39Y4Tf2WdESg',
  timezone: 'America/Sao_Paulo',
  calendario: ['ConteudoID', 'Semana', 'Data planejada (ISO)', 'Dia', 'Período', 'Formato', 'Linha editorial', 'Tema / título', 'Público-alvo', 'Objetivo', 'Texto / roteiro completo', 'Mídia necessária', 'Instrução de edição', 'Canais', 'Responsável', 'Status', 'Próxima ação', 'Observações / vínculo'],
  prompts: ['PromptID', 'Nome', 'Etapa / quando usar', 'Objetivo', 'PROMPT COMPLETO — COPIAR', 'Versão', 'Status', 'Atualizado em', 'Notas operacionais'],
  conteudos: ['ConteudoID', 'MetaID', 'Unidade', 'Tema / ideia', 'Formato', 'Canal previsto', 'Referência / link', 'Responsável', 'Prazo de produção', 'Status', 'Próxima ação', 'Observações']
});

function marketingNormalizar_(valor) {
  return String(valor == null ? '' : valor).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^a-z0-9]/g, '');
}

function marketingLerAba_(nome, colunas) {
  let ss;
  try {
    ss = SpreadsheetApp.openById(FAUS_MARKETING_.spreadsheetId);
  } catch (e) {
    throw new Error('Marketing: não foi possível acessar a planilha oficial. Verifique se a conta executora tem permissão de leitura e se o projeto Apps Script está autorizado.');
  }
  let aba, valores;
  try {
    aba = ss.getSheetByName(nome);
    if (!aba) throw new Error('ABA_AUSENTE');
    valores = aba.getDataRange().getValues();
  } catch (e) {
    if (e.message === 'ABA_AUSENTE') throw new Error('Marketing: a aba ' + nome + ' não foi encontrada na planilha oficial.');
    throw new Error('Marketing: falha ao ler a aba ' + nome + '. Confira a conexão, as permissões e tente novamente.');
  }
  const mapa = Object.create(null);
  (valores[0] || []).forEach((cabecalho, i) => {
    const chave = marketingNormalizar_(cabecalho);
    if (!chave) return;
    if (Object.prototype.hasOwnProperty.call(mapa, chave)) throw new Error('Marketing: cabeçalho duplicado em ' + nome + ': ' + cabecalho);
    mapa[chave] = i;
  });
  const faltantes = colunas.filter(c => !Object.prototype.hasOwnProperty.call(mapa, marketingNormalizar_(c)));
  if (faltantes.length) throw new Error('Marketing: cabeçalhos ausentes em ' + nome + ': ' + faltantes.join(', ') + '. Nenhuma alteração foi feita.');
  const timezone = ss.getSpreadsheetTimeZone() || FAUS_MARKETING_.timezone;
  return valores.slice(1).filter(linha => linha.some(v => v !== '' && v != null)).map(linha => {
    const obj = {};
    colunas.forEach(c => {
      const valor = linha[mapa[marketingNormalizar_(c)]];
      obj[c] = valor instanceof Date
        ? (isNaN(valor.getTime()) ? '' : Utilities.formatDate(valor, timezone, 'yyyy-MM-dd'))
        : String(valor == null ? '' : valor);
    });
    return obj;
  });
}

function marketingDataISO_(valor) {
  const texto = String(valor || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(texto)) return '';
  const data = new Date(texto + 'T12:00:00Z');
  return !isNaN(data.getTime()) && data.toISOString().slice(0, 10) === texto ? texto : '';
}

function marketingSomarDias_(iso, dias) {
  const data = new Date(iso + 'T12:00:00Z');
  data.setUTCDate(data.getUTCDate() + dias);
  return data.toISOString().slice(0, 10);
}

function marketingSegunda_(iso) {
  const dia = new Date(iso + 'T12:00:00Z').getUTCDay();
  return marketingSomarDias_(iso, -((dia + 6) % 7));
}

function marketingConcluido_(status) {
  return ['publicado', 'publicada', 'concluido', 'concluida', 'finalizado', 'finalizada'].indexOf(marketingNormalizar_(status)) !== -1;
}

function fausMarketingCalendario() {
  const linhas = marketingLerAba_('CALENDARIO_EDITORIAL', FAUS_MARKETING_.calendario);
  const itens = [], semData = [];
  let reservas = 0;
  linhas.forEach(r => {
    if (marketingNormalizar_(r.Status) === 'reserva' || marketingNormalizar_(r['Período']) === 'reserva') { reservas++; return; }
    const item = {
      id: r.ConteudoID, semanaOriginal: r.Semana, data: marketingDataISO_(r['Data planejada (ISO)']),
      dataOriginal: r['Data planejada (ISO)'], dia: r.Dia, periodo: r['Período'], formato: r.Formato,
      linhaEditorial: r['Linha editorial'], titulo: r['Tema / título'], publico: r['Público-alvo'],
      objetivo: r.Objetivo, texto: r['Texto / roteiro completo'], midia: r['Mídia necessária'],
      edicao: r['Instrução de edição'], canais: r.Canais, responsavel: r['Responsável'],
      status: r.Status, proximaAcao: r['Próxima ação'], observacoes: r['Observações / vínculo'],
      concluido: marketingConcluido_(r.Status)
    };
    if (!item.data) { semData.push(item); return; }
    item.semana = marketingSegunda_(item.data);
    itens.push(item);
  });
  const semanas = Array.from(new Set(itens.map(i => i.semana))).sort().map(inicio => ({ inicio: inicio, fim: marketingSomarDias_(inicio, 6) }));
  const hoje = Utilities.formatDate(new Date(), FAUS_MARKETING_.timezone, 'yyyy-MM-dd');
  let semanaInicial = '', menorDistancia = Infinity;
  semanas.forEach(s => {
    const limite = hoje < s.inicio ? s.inicio : hoje > s.fim ? s.fim : hoje;
    const distancia = Math.abs(new Date(limite + 'T12:00:00Z') - new Date(hoje + 'T12:00:00Z'));
    // Empate: preferir o planejamento futuro.
    if (distancia <= menorDistancia) { menorDistancia = distancia; semanaInicial = s.inicio; }
  });
  return { itens: itens, semanas: semanas, semanaInicial: semanaInicial, hoje: hoje, reservas: reservas, semData: semData };
}

function fausMarketingPrompts() {
  return { itens: marketingLerAba_('PROMPTS', FAUS_MARKETING_.prompts)
    .filter(r => ['P01', 'P02', 'P03'].indexOf(r.PromptID.trim().toUpperCase()) !== -1 && ['ativo', 'ativa'].indexOf(marketingNormalizar_(r.Status)) !== -1)
    .map(r => ({ id: r.PromptID, nome: r.Nome, quando: r['Etapa / quando usar'], objetivo: r.Objetivo,
      texto: r['PROMPT COMPLETO — COPIAR'], versao: r['Versão'], status: r.Status,
      atualizado: r['Atualizado em'], notas: r['Notas operacionais'] }))
    .sort((a, b) => a.id.localeCompare(b.id)) };
}

function fausMarketingGaveta() {
  return { itens: marketingLerAba_('CONTEUDOS', FAUS_MARKETING_.conteudos)
    .filter(r => r.ConteudoID.trim().toUpperCase() !== 'TESTE-001')
    .map(r => ({ id: r.ConteudoID, meta: r.MetaID, unidade: r.Unidade, titulo: r['Tema / ideia'], formato: r.Formato,
      canais: r['Canal previsto'], referencia: r['Referência / link'], responsavel: r['Responsável'],
      prazo: r['Prazo de produção'], status: r.Status, proximaAcao: r['Próxima ação'], observacoes: r['Observações'] })) };
}
// FAUS COMPATIBILIDADE: END CONSULTAS EXISTENTES


// FAUS OS | Planejamento Mensal. Armazenamento exclusivo deste módulo.
const FAUS_PLAN_ = {
  spreadsheetId: '153PTXpCn0wbcjxFEuRl5amXPpvfiX3EGfg3UFwPCGck',
  indice: 'PLANEJAMENTO_MENSAL',
  prefixo: 'PM_',
  mes: /^(?:19\d{2}|[2-9]\d{3})-(?:0[1-9]|1[0-2])$/,
  maxCentavos: 99999999999,
  maxItens: 1000,
  cabConfig: ['Revisão', 'Meta de lucro', 'Teto de despesas', 'Lucro adicional', 'Já incluído'],
  cabItens: ['Tipo', 'Descrição', 'Valor', 'Data prevista', 'Categoria', 'Observações']
};

function fausPlanComTrava_(acao) {
  const trava = LockService.getScriptLock();
  trava.waitLock(15000);
  try {
    if (typeof Sheets === 'undefined') throw new Error('Ative o serviço avançado Google Sheets API no Apps Script.');
    return acao();
  } finally {
    trava.releaseLock();
  }
}

function fausPlanMes_(mes) {
  if (typeof mes !== 'string' || !FAUS_PLAN_.mes.test(mes)) {
    throw new Error('Escolha um mês válido.');
  }
  return mes;
}

function fausPlanUltimoDia_(mes) {
  const [ano, numero] = mes.split('-').map(Number);
  return new Date(Date.UTC(ano, numero, 0)).getUTCDate();
}

function fausPlanCentavos_(valor, minimo) {
  if (!Number.isSafeInteger(valor) || valor < minimo || valor > FAUS_PLAN_.maxCentavos) {
    throw new Error('Informe um valor monetário válido.');
  }
  return valor;
}

function fausPlanTexto_(valor, maximo, obrigatorio) {
  const texto = typeof valor === 'string' ? valor.trim() : '';
  if ((obrigatorio && !texto) || texto.length > maximo) throw new Error('Revise os campos de texto do item.');
  return texto;
}

function fausPlanValidar_(dados, mes) {
  if (!Array.isArray(dados.itens) || dados.itens.length > FAUS_PLAN_.maxItens) {
    throw new Error('Cada mês aceita até ' + FAUS_PLAN_.maxItens + ' itens.');
  }
  if (typeof dados.incluido !== 'boolean') throw new Error('Revise a opção de lucro já incluído.');
  const opcional = valor => valor === null ? null : fausPlanCentavos_(valor, 0);
  const limiteDia = fausPlanUltimoDia_(mes);
  const itens = dados.itens.map(item => {
    if (!item || !['receita', 'despesa'].includes(item.tipo)) throw new Error('Tipo de item inválido.');
    const data = item.data;
    if (typeof data !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(data) ||
        data.slice(0, 7) !== mes || +data.slice(-2) < 1 || +data.slice(-2) > limiteDia) {
      throw new Error('A data prevista de cada item deve pertencer ao mês selecionado.');
    }
    return {
      tipo: item.tipo, data, centavos: fausPlanCentavos_(item.centavos, 1),
      descricao: fausPlanTexto_(item.descricao, 160, true),
      categoria: fausPlanTexto_(item.categoria, 80, false),
      observacoes: fausPlanTexto_(item.observacoes, 1000, false)
    };
  });
  return { meta: opcional(dados.meta), teto: opcional(dados.teto),
    lucro: fausPlanCentavos_(dados.lucro, 0), incluido: dados.incluido, itens };
}

function fausPlanArquivo_() {
  const arquivo = Sheets.Spreadsheets.get(FAUS_PLAN_.spreadsheetId, {
    fields: 'spreadsheetId,sheets(properties(sheetId,title,gridProperties(rowCount)))'
  });
  if (arquivo.spreadsheetId !== FAUS_PLAN_.spreadsheetId ||
      !fausPlanAbas_(arquivo).some(aba => aba.title === FAUS_PLAN_.indice)) {
    throw new Error('A aba PLANEJAMENTO_MENSAL não foi encontrada na planilha de teste.');
  }
  return arquivo;
}

function fausPlanAbas_(arquivo) {
  return (arquivo.sheets || []).map(aba => aba.properties);
}

function fausPlanRevisao_(registro, dados) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, JSON.stringify([registro, dados]), Utilities.Charset.UTF_8
  ));
}

function fausPlanDataPlanilha_(valor) {
  if (Number.isInteger(valor) && valor >= 2 && valor <= 2958465) {
    return new Date(Date.UTC(1899, 11, 30) + valor * 86400000).toISOString().slice(0, 10);
  }
  if (typeof valor !== 'string') return valor;
  return valor.trim().replace(/^(\d{2})\/(\d{2})\/(\d{4})$/, '$3-$2-$1');
}

function fausPlanLer_(arquivo, mes) {
  const titulo = FAUS_PLAN_.prefixo + mes;
  const aba = fausPlanAbas_(arquivo).find(a => a.title === titulo);
  if (!aba) return {
    aba: null, linhas: 0,
    plano: { mes, revisao: '', meta: null, teto: null, lucro: 0, incluido: false, itens: [] }
  };
  const linhas = Sheets.Spreadsheets.Values.get(arquivo.spreadsheetId, "'" + titulo + "'!A:F", {
    valueRenderOption: 'UNFORMATTED_VALUE', dateTimeRenderOption: 'SERIAL_NUMBER'
  }).values || [];
  if (JSON.stringify(linhas[0]) !== JSON.stringify(FAUS_PLAN_.cabConfig) ||
      JSON.stringify(linhas[3]) !== JSON.stringify(FAUS_PLAN_.cabItens) ||
      !linhas[1] || typeof linhas[1][0] !== 'string' || !linhas[1][0]) {
    throw new Error('A estrutura da aba de ' + mes + ' foi alterada. Confira a planilha de planejamento.');
  }
  const [registro, meta, teto, lucro, incluido] = linhas[1];
  const paraCentavos = valor => typeof valor === 'number' ? Math.round(valor * 100) : NaN;
  const opcional = valor => valor === '' || valor == null ? null : paraCentavos(valor);
  const dados = fausPlanValidar_({
    meta: opcional(meta), teto: opcional(teto), lucro: opcional(lucro) ?? 0,
    incluido: incluido === '' || incluido == null ? false : incluido,
    itens: linhas.slice(4).filter(linha => linha.some(valor => valor !== '' && valor != null))
      .map(([tipo, descricao, valor, data, categoria, observacoes]) => ({
      tipo: String(tipo || '').trim().toLowerCase(), descricao, centavos: paraCentavos(valor),
      data: fausPlanDataPlanilha_(data), categoria, observacoes
    }))
  }, mes);
  return { aba, linhas: linhas.length, plano: { mes, revisao: fausPlanRevisao_(registro, dados), ...dados } };
}

function fausPlanResposta_(arquivo, plano) {
  const meses = fausPlanAbas_(arquivo).map(a => a.title)
    .filter(titulo => titulo.startsWith(FAUS_PLAN_.prefixo))
    .map(titulo => titulo.slice(FAUS_PLAN_.prefixo.length))
    .filter(mes => FAUS_PLAN_.mes.test(mes));
  if (plano.revisao && !meses.includes(plano.mes)) meses.push(plano.mes);
  return { plano, meses: meses.sort().reverse() };
}

function fausCarregarPlanejamentoMensal(mes) {
  fausPlanMes_(mes);
  return fausPlanComTrava_(() => {
    const arquivo = fausPlanArquivo_();
    return fausPlanResposta_(arquivo, fausPlanLer_(arquivo, mes).plano);
  });
}

function fausCopiarPlanejamentoAnterior(mes) {
  fausPlanMes_(mes);
  const [ano, numero] = mes.split('-').map(Number);
  const anterior = numero === 1 ? (ano - 1) + '-12' : ano + '-' + String(numero - 1).padStart(2, '0');
  return fausPlanComTrava_(() => {
    const arquivo = fausPlanArquivo_();
    const destino = fausPlanLer_(arquivo, mes).plano;
    if (destino.revisao) throw new Error('O mês escolhido já tem um planejamento salvo.');
    const origem = fausPlanLer_(arquivo, anterior).plano;
    if (!origem.revisao) throw new Error('Ainda não há um planejamento salvo para o mês anterior.');
    const ultimoDia = fausPlanUltimoDia_(mes);
    const itens = origem.itens.map(item => ({
      ...item, data: mes + '-' + String(Math.min(ultimoDia, Number(item.data.slice(-2)))).padStart(2, '0')
    }));
    return fausPlanResposta_(arquivo, { ...origem, mes, revisao: '', itens });
  });
}

function fausSalvarPlanejamentoMensal(entrada) {
  const mes = fausPlanMes_(entrada && entrada.mes);
  const dados = fausPlanValidar_(entrada, mes);
  return fausPlanComTrava_(() => {
    const arquivo = fausPlanArquivo_();
    const atual = fausPlanLer_(arquivo, mes);
    if (entrada.revisao !== atual.plano.revisao) {
      throw new Error('O planejamento foi alterado na planilha ou em outra sessão. Recarregue o mês antes de editar novamente.');
    }
    const registro = Utilities.getUuid();
    const emReais = centavos => centavos === null ? null : centavos / 100;
    const linhas = [
      FAUS_PLAN_.cabConfig,
      [registro, emReais(dados.meta), emReais(dados.teto), emReais(dados.lucro), dados.incluido],
      [],
      FAUS_PLAN_.cabItens,
      ...dados.itens.map(item => [item.tipo, item.descricao, emReais(item.centavos), item.data, item.categoria, item.observacoes])
    ];
    const ids = new Set(fausPlanAbas_(arquivo).map(a => a.sheetId));
    let id = atual.aba ? atual.aba.sheetId : 1;
    if (!atual.aba) while (ids.has(id)) id++;
    const requests = [];
    if (!atual.aba) {
      requests.push({ addSheet: { properties: {
        sheetId: id, title: FAUS_PLAN_.prefixo + mes,
        gridProperties: { rowCount: FAUS_PLAN_.maxItens + 4, columnCount: 6, frozenRowCount: 4 }
      } } });
    } else if (linhas.length > atual.aba.gridProperties.rowCount) {
      requests.push({ appendDimension: { sheetId: id, dimension: 'ROWS', length: linhas.length - atual.aba.gridProperties.rowCount } });
    }
    const rows = linhas.map(linha => ({ values: linha.map(valor => {
      const celula = {};
      if (typeof valor === 'string') celula.userEnteredValue = { stringValue: valor };
      if (typeof valor === 'number') celula.userEnteredValue = { numberValue: valor };
      if (typeof valor === 'boolean') celula.userEnteredValue = { boolValue: valor };
      return celula;
    }) }));
    requests.push({ updateCells: {
      range: { sheetId: id, startRowIndex: 0, endRowIndex: Math.max(atual.linhas, linhas.length), startColumnIndex: 0, endColumnIndex: 6 },
      rows, fields: 'userEnteredValue'
    } });
    if (!atual.aba) {
      const faixa = (startRowIndex, endRowIndex, startColumnIndex, endColumnIndex) => ({
        sheetId: id, startRowIndex, endRowIndex, startColumnIndex, endColumnIndex
      });
      const formatar = (range, userEnteredFormat) => ({
        repeatCell: { range, cell: { userEnteredFormat }, fields: 'userEnteredFormat' }
      });
      const cabecalho = { backgroundColor: { red: 0.92, green: 0.94, blue: 0.93 }, textFormat: { bold: true } };
      const moeda = { numberFormat: { type: 'CURRENCY', pattern: '"R$" #,##0.00' } };
      const fim = FAUS_PLAN_.maxItens + 4;
      requests.push(
        formatar(faixa(0, 1, 0, 6), cabecalho),
        formatar(faixa(3, 4, 0, 6), cabecalho),
        formatar(faixa(1, 2, 1, 4), moeda),
        formatar(faixa(4, fim, 2, 3), moeda),
        formatar(faixa(4, fim, 3, 4), { numberFormat: { type: 'TEXT' } }),
        { setDataValidation: { range: faixa(1, 2, 4, 5), rule: {
          condition: { type: 'BOOLEAN' }, strict: true, showCustomUi: true
        } } }
      );
    }
    Sheets.Spreadsheets.batchUpdate({ requests }, arquivo.spreadsheetId);
    return fausPlanResposta_(arquivo, { mes, revisao: fausPlanRevisao_(registro, dados), ...dados });
  });
}
