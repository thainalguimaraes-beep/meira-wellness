/**
 * ============================================================================
 * MEIRA WELLNESS — BACKEND COMPLETO (GOOGLE APPS SCRIPT)
 * ============================================================================
 * Cole TODO este conteúdo no arquivo Código.gs do seu projeto Apps Script.
 */

const EMAIL_EDUCADORA = 'smeirajulia@gmail.com';
const SPREADSHEET_ID = '1bHhRVnT4ytS4zF1G0lPSSRR4N3qgIticl5NS1AYKQNo';

const PERGUNTAS_ANAMNESE = [
  'Qual é o seu principal objetivo com os treinos?',
  'Qual é o seu nível atual de experiência com exercícios físicos?',
  'Quantos dias por semana e quanto tempo por dia você tem disponível para treinar?',
  'Como é a qualidade e a duração média do seu sono?',
  'Você possui alguma lesão, dor articular/muscular ou restrição ortopédica?',
  'Você faz uso contínuo de algum medicamento? Se sim, qual(is)?',
  'Possui alguma condição médica diagnosticada (hipertensão, diabetes, problemas cardíacos, respiratórios, etc.)?',
  'Já sentiu tontura, falta de ar intensa ou dor no peito durante esforços físicos?',
  'Como é a sua rotina alimentar e ingestão diária de água?',
  'Tem alguma preferência ou restrição de exercícios/aparelhos que gostaria de relatar?'
];

const PERGUNTAS_PARQ = [
  'Algum médico já disse que você possui algum problema de coração e que só deveria realizar atividade física supervisionado por profissionais de saúde?',
  'Você sente dores no peito quando pratica atividade física?',
  'No último mês, você sentiu dores no peito quando praticava atividade física?',
  'Você apresenta desequilíbrio devido à tontura e/ou perda de consciência?',
  'Você possui algum problema ósseo ou articular que poderia ser piorado pela atividade física?',
  'Você toma atualmente algum medicamento para pressão arterial e/ou problema de coração?',
  'Sabe de alguma outra razão pela qual você não deve praticar atividade física?',
  'Você tem histórico familiar de doença cardíaca (pais ou irmãos antes dos 55 anos)?',
  'Você é fumante ou parou de fumar há menos de 6 meses?',
  'Você possui diagnóstico de diabetes ou alterações metabólicas importantes?',
  'Você passou por alguma cirurgia recente (nos últimos 12 meses)?',
  'Você está grávida ou teve filho nos últimos 6 meses?'
];

const DIAS_SEMANA = ['Segunda', 'Terça', 'Quarta', 'Quinta', 'Sexta', 'Sábado', 'Domingo'];

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Meira Wellness')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ============================================================================
 * GERENCIAMENTO DE ABAS DA PLANILHA
 * ============================================================================ */

function _ss() {
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;

  var props = PropertiesService.getScriptProperties();
  var id = String(SPREADSHEET_ID || props.getProperty('MW_SPREADSHEET_ID') || '').trim();
  if (id) {
    try {
      return SpreadsheetApp.openById(id);
    } catch (e) {}
  }

  var nova = SpreadsheetApp.create('Meira Wellness - Banco de Dados');
  props.setProperty('MW_SPREADSHEET_ID', nova.getId());
  return nova;
}

function _aba(nome, cabecalho, ocultar) {
  var ss = _ss();
  var sh = ss.getSheetByName(nome);
  if (!sh) {
    sh = ss.insertSheet(nome);
    if (cabecalho && cabecalho.length) {
      sh.appendRow(cabecalho);
      sh.getRange(1, 1, 1, cabecalho.length).setFontWeight('bold');
    }
    if (ocultar) sh.hideSheet();
  }
  return sh;
}

function _isAdminEmail(email) {
  var em = String(email || '').trim().toLowerCase();
  if (!em) return false;
  return em === String(EMAIL_EDUCADORA || '').trim().toLowerCase();
}

function _fmtDataBR(iso) {
  if (!iso) return '';
  var p = String(iso).slice(0, 10).split('-');
  return p.length === 3 ? (p[2] + '/' + p[1] + '/' + p[0]) : String(iso);
}

/* ============================================================================
 * AUTENTICAÇÃO POR SENHA (SHA-256 + SALT) & SESSÕES (30 DIAS)
 * ============================================================================ */

function _hashSenha(senha, salt) {
  var raw = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    salt + ':' + String(senha),
    Utilities.Charset.UTF_8
  );
  return raw.map(function(b) {
    var v = (b < 0) ? b + 256 : b;
    return ('0' + v.toString(16)).slice(-2);
  }).join('');
}

function _abaSenhas() {
  return _aba('Credenciais', ['email', 'salt', 'hash', 'atualizadoEm'], true);
}

function _buscarCredencial(email) {
  var sh = _abaSenhas();
  var dados = sh.getDataRange().getValues();
  for (var i = 1; i < dados.length; i++) {
    if (String(dados[i][0]).trim().toLowerCase() === email) {
      return { row: i + 1, email: email, salt: String(dados[i][1]), hash: String(dados[i][2]) };
    }
  }
  return null;
}

function _salvarCredencial(email, senha) {
  var sh = _abaSenhas();
  var salt = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
  var hash = _hashSenha(senha, salt);
  var agora = new Date().toISOString();
  var existente = _buscarCredencial(email);
  if (existente) {
    sh.getRange(existente.row, 2, 1, 3).setValues([[salt, hash, agora]]);
  } else {
    sh.appendRow([email, salt, hash, agora]);
  }
}

function _emitirSessaoAutenticada(email, manterConectado) {
  var token = Utilities.getUuid();
  var dias = manterConectado ? 30 : 1;
  var expira = Date.now() + dias * 24 * 60 * 60 * 1000;
  var sh = _aba('Sessoes', ['token', 'email', 'expira'], true);
  var dados = sh.getDataRange().getValues();
  var agora = Date.now();
  for (var i = dados.length - 1; i >= 1; i--) {
    var expRow = Number(dados[i][2]) || 0;
    if (expRow > 0 && expRow < agora) {
      sh.deleteRow(i + 1);
    }
  }
  sh.appendRow([token, email, String(expira)]);

  var resSessao = obterSessao(token);
  if (!resSessao || !resSessao.ok) {
    return { ok: false, erro: 'Falha ao montar sessão do usuário.' };
  }
  return { ok: true, data: { token: token, sessao: resSessao.data, expira: expira } };
}

function _validarSessao(token) {
  if (!token) throw new Error('SESSAO_EXPIRADA');
  var sh = _aba('Sessoes', ['token', 'email', 'expira'], true);
  var dados = sh.getDataRange().getValues();
  var agora = Date.now();
  for (var i = dados.length - 1; i >= 1; i--) {
    if (String(dados[i][0]).trim() === String(token).trim()) {
      var expira = Number(dados[i][2]) || 0;
      if (expira < agora) {
        sh.deleteRow(i + 1);
        throw new Error('SESSAO_EXPIRADA');
      }
      var email = String(dados[i][1]).trim().toLowerCase();
      return { email: email, admin: _isAdminEmail(email) };
    }
  }
  throw new Error('SESSAO_EXPIRADA');
}

function obterSessao(token) {
  try {
    var auth = _validarSessao(token);
    var email = auth.email;
    var admin = auth.admin;

    if (admin) {
      var perfilAdm = _buscarAdminPerfil(email);
      return {
        ok: true,
        data: {
          email: email,
          admin: true,
          perfil: perfilAdm,
          perguntas: PERGUNTAS_ANAMNESE,
          perguntasParq: PERGUNTAS_PARQ
        }
      };
    }

    var aluno = _buscarAluno(email);
    var anamnese = _buscarAnamnese(email);
    return {
      ok: true,
      data: {
        email: email,
        admin: false,
        aluno: aluno,
        perfil: aluno,
        anamneseOk: !!anamnese,
        perguntas: PERGUNTAS_ANAMNESE,
        perguntasParq: PERGUNTAS_PARQ
      }
    };
  } catch (e) {
    return { ok: false, erro: e.message || 'SESSAO_EXPIRADA' };
  }
}

function sair(token) {
  try {
    var sh = _aba('Sessoes', ['token', 'email', 'expira'], true);
    var dados = sh.getDataRange().getValues();
    for (var i = dados.length - 1; i >= 1; i--) {
      if (String(dados[i][0]) === String(token)) {
        sh.deleteRow(i + 1);
      }
    }
    return { ok: true, data: true };
  } catch (e) {
    return { ok: true, data: true };
  }
}

function entrarComSenha(email, senha, manterConectado) {
  try {
    email = String(email || '').trim().toLowerCase();
    senha = String(senha || '');
    if (!email || !senha) return { ok: false, erro: 'Preencha e-mail e senha.' };

    var cred = _buscarCredencial(email);
    if (!cred || !cred.hash) {
      return { ok: false, erro: 'SENHA_NAO_DEFINIDA' };
    }

    var calc = _hashSenha(senha, cred.salt);
    if (calc !== cred.hash) {
      return { ok: false, erro: 'E-mail ou senha incorretos.' };
    }

    return _emitirSessaoAutenticada(email, manterConectado);
  } catch (e) {
    return { ok: false, erro: e.message || 'Erro ao realizar login.' };
  }
}

function definirPrimeiraSenha(email, novaSenha, manterConectado) {
  try {
    email = String(email || '').trim().toLowerCase();
    novaSenha = String(novaSenha || '');
    if (!email || email.indexOf('@') < 1) return { ok: false, erro: 'E-mail inválido.' };
    if (novaSenha.length < 6) return { ok: false, erro: 'A senha deve ter no mínimo 6 caracteres.' };

    var cred = _buscarCredencial(email);
    if (cred && cred.hash) {
      return { ok: false, erro: 'Este e-mail já possui senha cadastrada. Faça login ou clique em "Esqueci minha senha".' };
    }

    _salvarCredencial(email, novaSenha);
    return _emitirSessaoAutenticada(email, manterConectado);
  } catch (e) {
    return { ok: false, erro: e.message || 'Erro ao criar senha.' };
  }
}

function solicitarCodigo(email) {
  try {
    email = String(email || '').trim().toLowerCase();
    if (!email || email.indexOf('@') < 1) return { ok: false, erro: 'E-mail inválido.' };

    var codigo = String(Math.floor(100000 + Math.random() * 900000));
    var expira = Date.now() + 15 * 60 * 1000;
    var sh = _aba('Codigos', ['email', 'codigo', 'expira'], true);
    sh.appendRow([email, codigo, expira]);

    MailApp.sendEmail({
      to: email,
      subject: 'Meira Wellness — Código de recuperação de senha',
      htmlBody:
        '<div style="font-family:sans-serif;max-width:460px;margin:auto;padding:24px;background:#F3E9D7;border-radius:16px;color:#3B2A22">' +
        '<h2 style="margin:0 0 8px">Meira Wellness</h2>' +
        '<p>Use o código abaixo para redefinir sua senha de acesso:</p>' +
        '<div style="font-size:30px;font-weight:bold;letter-spacing:8px;background:#FFFFFF;padding:16px;text-align:center;border-radius:12px;margin:16px 0">' + codigo + '</div>' +
        '<p style="font-size:12px;color:#6E5644">Este código expira em 15 minutos.</p>' +
        '</div>'
    });
    return { ok: true, data: true };
  } catch (e) {
    return { ok: false, erro: 'Não foi possível enviar o e-mail de recuperação: ' + e.message };
  }
}

function verificarCodigo(email, codigo, manterConectado) {
  try {
    email = String(email || '').trim().toLowerCase();
    codigo = String(codigo || '').trim();
    var sh = _aba('Codigos', ['email', 'codigo', 'expira'], true);
    var dados = sh.getDataRange().getValues();
    var agora = Date.now();
    for (var i = dados.length - 1; i >= 1; i--) {
      if (String(dados[i][0]).trim().toLowerCase() === email && String(dados[i][1]).trim() === codigo) {
        var exp = Number(dados[i][2]) || 0;
        sh.deleteRow(i + 1);
        if (exp < agora) return { ok: false, erro: 'Código expirado. Solicite um novo.' };
        return _emitirSessaoAutenticada(email, manterConectado);
      }
    }
    return { ok: false, erro: 'Código inválido.' };
  } catch (e) {
    return { ok: false, erro: e.message || 'Erro ao verificar código.' };
  }
}

function redefinirSenhaComCodigo(email, codigo, novaSenha, manterConectado) {
  try {
    email = String(email || '').trim().toLowerCase();
    novaSenha = String(novaSenha || '');
    if (novaSenha.length < 6) return { ok: false, erro: 'A senha deve ter no mínimo 6 caracteres.' };

    var verif = verificarCodigo(email, codigo, manterConectado);
    if (!verif || !verif.ok) {
      return { ok: false, erro: (verif && verif.erro) || 'Código inválido ou expirado.' };
    }

    _salvarCredencial(email, novaSenha);
    return verif;
  } catch (e) {
    return { ok: false, erro: e.message || 'Erro ao redefinir senha.' };
  }
}

function adminLimparSenhaAluno(token, emailAluno) {
  try {
    var auth = _validarSessao(token);
    if (!auth.admin) return { ok: false, erro: 'Acesso restrito à educadora.' };
    var email = String(emailAluno || '').trim().toLowerCase();
    var cred = _buscarCredencial(email);
    if (cred) {
      _abaSenhas().deleteRow(cred.row);
    }
    return { ok: true, data: true };
  } catch (e) {
    return { ok: false, erro: e.message || 'Erro ao limpar senha do aluno.' };
  }
}

/* ============================================================================
 * CADASTRO, PERFIL, ANAMNESE E PAR-Q
 * ============================================================================ */

function _buscarAdminPerfil(email) {
  var sh = _aba('AdminPerfil', ['email', 'nome', 'apelido', 'bio', 'foto'], true);
  var dados = sh.getDataRange().getValues();
  for (var i = 1; i < dados.length; i++) {
    if (String(dados[i][0]).trim().toLowerCase() === email) {
      return {
        email: email,
        nome: String(dados[i][1] || 'Júlia Meira'),
        apelido: String(dados[i][2] || 'Júlia'),
        bio: String(dados[i][3] || ''),
        foto: String(dados[i][4] || '')
      };
    }
  }
  return { email: email, nome: 'Júlia Meira', apelido: 'Júlia', bio: '', foto: '' };
}

function _buscarAluno(email) {
  var sh = _aba('Alunos', ['email', 'nome', 'apelido', 'idade', 'sexo', 'bio', 'foto', 'criadoEm']);
  var dados = sh.getDataRange().getValues();
  for (var i = 1; i < dados.length; i++) {
    if (String(dados[i][0]).trim().toLowerCase() === email) {
      return {
        row: i + 1,
        email: email,
        nome: String(dados[i][1] || ''),
        apelido: String(dados[i][2] || ''),
        idade: Number(dados[i][3]) || '',
        sexo: String(dados[i][4] || 'F'),
        bio: String(dados[i][5] || ''),
        foto: String(dados[i][6] || '')
      };
    }
  }
  return null;
}

function cadastrarAluno(token, dados) {
  try {
    var auth = _validarSessao(token);
    var nome = String(dados.nome || '').trim();
    var apelido = String(dados.apelido || '').trim();
    var idade = Number(dados.idade) || 0;
    var sexo = dados.sexo === 'M' ? 'M' : 'F';
    if (!nome) return { ok: false, erro: 'Informe seu nome completo.' };
    if (idade < 10 || idade > 110) return { ok: false, erro: 'Informe uma idade válida.' };

    var sh = _aba('Alunos', ['email', 'nome', 'apelido', 'idade', 'sexo', 'bio', 'foto', 'criadoEm']);
    var existente = _buscarAluno(auth.email);
    if (existente) {
      sh.getRange(existente.row, 2, 1, 4).setValues([[nome, apelido, idade, sexo]]);
    } else {
      sh.appendRow([auth.email, nome, apelido, idade, sexo, '', '', new Date().toISOString()]);
    }
    return obterSessao(token);
  } catch (e) {
    return { ok: false, erro: e.message };
  }
}

function salvarPerfil(token, payload) {
  try {
    var auth = _validarSessao(token);
    var nome = String(payload.nome || '').trim();
    var apelido = String(payload.apelido || '').trim();
    var bio = String(payload.bio || '').trim();
    if (!nome) return { ok: false, erro: 'O nome não pode ficar em branco.' };

    if (auth.admin) {
      var shAdm = _aba('AdminPerfil', ['email', 'nome', 'apelido', 'bio', 'foto'], true);
      var dadosAdm = shAdm.getDataRange().getValues();
      var rowAdm = -1;
      var fotoAtualAdm = '';
      for (var i = 1; i < dadosAdm.length; i++) {
        if (String(dadosAdm[i][0]).trim().toLowerCase() === auth.email) {
          rowAdm = i + 1;
          fotoAtualAdm = String(dadosAdm[i][4] || '');
          break;
        }
      }
      var novaFotoAdm = payload.foto === '__MANTER__' ? fotoAtualAdm : String(payload.foto || '');
      if (rowAdm > 0) {
        shAdm.getRange(rowAdm, 2, 1, 4).setValues([[nome, apelido, bio, novaFotoAdm]]);
      } else {
        shAdm.appendRow([auth.email, nome, apelido, bio, novaFotoAdm]);
      }
      return obterSessao(token);
    }

    var sh = _aba('Alunos', ['email', 'nome', 'apelido', 'idade', 'sexo', 'bio', 'foto', 'criadoEm']);
    var al = _buscarAluno(auth.email);
    if (!al) return { ok: false, erro: 'Cadastro não encontrado.' };
    var sexo = payload.sexo === 'M' ? 'M' : 'F';
    var novaFoto = payload.foto === '__MANTER__' ? al.foto : String(payload.foto || '');
    sh.getRange(al.row, 2, 1, 6).setValues([[nome, apelido, al.idade, sexo, bio, novaFoto]]);
    return obterSessao(token);
  } catch (e) {
    return { ok: false, erro: e.message };
  }
}

function _buscarAnamnese(email) {
  var sh = _aba('Anamnese', ['email', 'data', 'respostasJson']);
  var dados = sh.getDataRange().getValues();
  for (var i = dados.length - 1; i >= 1; i--) {
    if (String(dados[i][0]).trim().toLowerCase() === email) {
      var resp = [];
      try { resp = JSON.parse(dados[i][2]); } catch (e) {}
      var itens = PERGUNTAS_ANAMNESE.map(function(p, idx) {
        return { pergunta: p, resposta: String(resp[idx] || '') };
      });
      return { data: String(dados[i][1] || ''), itens: itens };
    }
  }
  return null;
}

function salvarAnamnese(token, respostas) {
  try {
    var auth = _validarSessao(token);
    if (!Array.isArray(respostas) || respostas.length < 10) {
      return { ok: false, erro: 'Responda todas as perguntas da anamnese.' };
    }
    var sh = _aba('Anamnese', ['email', 'data', 'respostasJson']);
    var hojeBR = _fmtDataBR(new Date().toISOString().slice(0, 10));
    sh.appendRow([auth.email, hojeBR, JSON.stringify(respostas)]);
    return obterSessao(token);
  } catch (e) {
    return { ok: false, erro: e.message };
  }
}

function _buscarParq(email) {
  var sh = _aba('Parq', ['email', 'data', 'temSim', 'respostasJson']);
  var dados = sh.getDataRange().getValues();
  for (var i = dados.length - 1; i >= 1; i--) {
    if (String(dados[i][0]).trim().toLowerCase() === email) {
      var resp = [];
      try { resp = JSON.parse(dados[i][3]); } catch (e) {}
      var itens = PERGUNTAS_PARQ.map(function(p, idx) {
        return { pergunta: p, resposta: String(resp[idx] || 'Não') };
      });
      return {
        data: String(dados[i][1] || ''),
        temSim: dados[i][2] === true || String(dados[i][2]).toUpperCase() === 'TRUE' || resp.indexOf('Sim') >= 0,
        itens: itens
      };
    }
  }
  return null;
}

function meusQuestionarios(token) {
  try {
    var auth = _validarSessao(token);
    return {
      ok: true,
      data: {
        anamnese: _buscarAnamnese(auth.email),
        parq: _buscarParq(auth.email)
      }
    };
  } catch (e) {
    return { ok: false, erro: e.message };
  }
}

function salvarParq(token, respostas) {
  try {
    var auth = _validarSessao(token);
    if (!Array.isArray(respostas) || respostas.length < PERGUNTAS_PARQ.length) {
      return { ok: false, erro: 'Responda todas as 12 questões do PAR-Q.' };
    }
    var temSim = respostas.indexOf('Sim') >= 0;
    var hojeBR = _fmtDataBR(new Date().toISOString().slice(0, 10));
    var sh = _aba('Parq', ['email', 'data', 'temSim', 'respostasJson']);
    sh.appendRow([auth.email, hojeBR, temSim, JSON.stringify(respostas)]);
    return { ok: true, data: _buscarParq(auth.email) };
  } catch (e) {
    return { ok: false, erro: e.message };
  }
}

/* ============================================================================
 * PASTAS DE TREINO (FICHAS PERSONALIZADAS) & BIBLIOTECA DE TREINOS
 * ============================================================================ */

function _normalizarFichas(fichas) {
  if (!Array.isArray(fichas)) return [];
  return fichas.map(function(f, idx) {
    var exs = Array.isArray(f.exercicios) ? f.exercicios : [];
    var exLimpos = exs.filter(function(x) {
      return String(x.exercicio || '').trim() !== '';
    }).map(function(x) {
      return {
        exercicio: String(x.exercicio || '').trim(),
        series: String(x.series || '').trim(),
        descanso: String(x.descanso || '').trim(),
        obs: String(x.obs || '').trim(),
        foto: String(x.foto || ''),
        video: String(x.video || '').trim()
      };
    });
    return {
      id: f.id || Utilities.getUuid(),
      nome: String(f.nome || ('Treino ' + String.fromCharCode(65 + idx))).trim(),
      exercicios: exLimpos
    };
  });
}

function _listarTreinosAlunoLegado(email) {
  var ss = _ss();
  var sh = ss.getSheetByName('Treinos');
  if (!sh) return [];
  var dados = sh.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < dados.length; i++) {
    if (String(dados[i][0]).trim().toLowerCase() === email) {
      out.push({
        dia: String(dados[i][1] || ''),
        ordem: Number(dados[i][2]) || i,
        exercicio: String(dados[i][3] || ''),
        series: String(dados[i][4] || ''),
        descanso: String(dados[i][5] || ''),
        obs: String(dados[i][6] || ''),
        foto: String(dados[i][7] || ''),
        video: String(dados[i][8] || '')
      });
    }
  }
  out.sort(function(a, b) { return a.ordem - b.ordem; });
  return out;
}

function _listarPastasAluno(email) {
  var sh = _aba('PastasTreino', ['id', 'email', 'nome', 'dataInicio', 'dataFim', 'fichasJson', 'criadoEm']);
  var dados = sh.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < dados.length; i++) {
    if (String(dados[i][1]).trim().toLowerCase() === email) {
      var fichas = [];
      try { fichas = JSON.parse(dados[i][5]); } catch (e) {}
      var dtIni = dados[i][3] instanceof Date
        ? Utilities.formatDate(dados[i][3], Session.getScriptTimeZone(), 'yyyy-MM-dd')
        : String(dados[i][3] || '').slice(0, 10);
      var dtFim = dados[i][4] instanceof Date
        ? Utilities.formatDate(dados[i][4], Session.getScriptTimeZone(), 'yyyy-MM-dd')
        : String(dados[i][4] || '').slice(0, 10);
      out.push({
        id: String(dados[i][0]),
        email: email,
        nome: String(dados[i][2] || 'Treino'),
        dataInicio: dtIni,
        dataFim: dtFim,
        fichas: _normalizarFichas(fichas)
      });
    }
  }

  if (!out.length) {
    var antigos = _listarTreinosAlunoLegado(email);
    if (antigos.length) {
      var porDia = {};
      antigos.forEach(function(t) {
        if (!porDia[t.dia]) porDia[t.dia] = [];
        porDia[t.dia].push({
          exercicio: t.exercicio,
          series: t.series,
          descanso: t.descanso,
          obs: t.obs,
          foto: t.foto || '',
          video: t.video || ''
        });
      });
      var fichasMigradas = [];
      DIAS_SEMANA.forEach(function(d) {
        if (porDia[d] && porDia[d].length) {
          fichasMigradas.push({ id: Utilities.getUuid(), nome: d, exercicios: porDia[d] });
        }
      });
      if (fichasMigradas.length) {
        out.push({
          id: 'legado_' + email,
          email: email,
          nome: 'Plano de Treino Atual',
          dataInicio: '',
          dataFim: '',
          fichas: fichasMigradas
        });
      }
    }
  }

  out.sort(function(a, b) {
    return String(b.dataInicio || '').localeCompare(String(a.dataInicio || ''));
  });
  return out;
}

function meusTreinos(token) {
  try {
    var auth = _validarSessao(token);
    var todas = _listarPastasAluno(auth.email);
    var hoje = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    var vigentes = todas.filter(function(p) {
      return !p.dataFim || p.dataFim >= hoje;
    });
    return { ok: true, data: vigentes };
  } catch (e) {
    return { ok: false, erro: e.message };
  }
}

function salvarPastaAluno(token, emailAluno, pasta) {
  try {
    var auth = _validarSessao(token);
    if (!auth.admin) return { ok: false, erro: 'Acesso restrito à educadora.' };
    emailAluno = String(emailAluno || '').trim().toLowerCase();
    var nome = String(pasta.nome || '').trim();
    if (!nome) return { ok: false, erro: 'Informe o nome da pasta de treino.' };

    var id = pasta.id && String(pasta.id).indexOf('legado_') !== 0 ? String(pasta.id) : Utilities.getUuid();
    var dataInicio = String(pasta.dataInicio || '').slice(0, 10);
    var dataFim = String(pasta.dataFim || '').slice(0, 10);
    var fichas = _normalizarFichas(pasta.fichas || []);

    var sh = _aba('PastasTreino', ['id', 'email', 'nome', 'dataInicio', 'dataFim', 'fichasJson', 'criadoEm']);
    var dados = sh.getDataRange().getValues();
    var row = -1;
    for (var i = 1; i < dados.length; i++) {
      if (String(dados[i][0]) === id && String(dados[i][1]).trim().toLowerCase() === emailAluno) {
        row = i + 1;
        break;
      }
    }
    if (row > 0) {
      sh.getRange(row, 3, 1, 4).setValues([[nome, dataInicio, dataFim, JSON.stringify(fichas)]]);
    } else {
      sh.appendRow([id, emailAluno, nome, dataInicio, dataFim, JSON.stringify(fichas), new Date().toISOString()]);
    }

    return { ok: true, data: _listarPastasAluno(emailAluno) };
  } catch (e) {
    return { ok: false, erro: e.message };
  }
}

function excluirPastaAluno(token, emailAluno, idPasta) {
  try {
    var auth = _validarSessao(token);
    if (!auth.admin) return { ok: false, erro: 'Acesso restrito à educadora.' };
    emailAluno = String(emailAluno || '').trim().toLowerCase();
    var sh = _aba('PastasTreino', ['id', 'email', 'nome', 'dataInicio', 'dataFim', 'fichasJson', 'criadoEm']);
    var dados = sh.getDataRange().getValues();
    for (var i = dados.length - 1; i >= 1; i--) {
      if (String(dados[i][0]) === String(idPasta) && String(dados[i][1]).trim().toLowerCase() === emailAluno) {
        sh.deleteRow(i + 1);
      }
    }
    return { ok: true, data: _listarPastasAluno(emailAluno) };
  } catch (e) {
    return { ok: false, erro: e.message };
  }
}

function _listarBiblioteca() {
  var sh = _aba('BibliotecaTreinos', ['id', 'nome', 'descricao', 'fichasJson', 'atualizadoEm']);
  var dados = sh.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < dados.length; i++) {
    var fichas = [];
    try { fichas = JSON.parse(dados[i][3]); } catch (e) {}
    out.push({
      id: String(dados[i][0]),
      nome: String(dados[i][1] || 'Modelo de Treino'),
      descricao: String(dados[i][2] || ''),
      fichas: _normalizarFichas(fichas),
      atualizadoEm: String(dados[i][4] || '')
    });
  }
  return out;
}

function listarBiblioteca(token) {
  try {
    var auth = _validarSessao(token);
    if (!auth.admin) return { ok: false, erro: 'Acesso restrito à educadora.' };
    return { ok: true, data: _listarBiblioteca() };
  } catch (e) {
    return { ok: false, erro: e.message };
  }
}

function salvarPastaBiblioteca(token, modelo) {
  try {
    var auth = _validarSessao(token);
    if (!auth.admin) return { ok: false, erro: 'Acesso restrito à educadora.' };
    var nome = String(modelo.nome || '').trim();
    if (!nome) return { ok: false, erro: 'Informe o nome da pasta na biblioteca.' };
    var descricao = String(modelo.descricao || '').trim();
    var id = modelo.id ? String(modelo.id) : Utilities.getUuid();
    var fichas = _normalizarFichas(modelo.fichas || []);
    var agora = new Date().toISOString();

    var sh = _aba('BibliotecaTreinos', ['id', 'nome', 'descricao', 'fichasJson', 'atualizadoEm']);
    var dados = sh.getDataRange().getValues();
    var row = -1;
    for (var i = 1; i < dados.length; i++) {
      if (String(dados[i][0]) === id) {
        row = i + 1;
        break;
      }
    }
    if (row > 0) {
      sh.getRange(row, 2, 1, 4).setValues([[nome, descricao, JSON.stringify(fichas), agora]]);
    } else {
      sh.appendRow([id, nome, descricao, JSON.stringify(fichas), agora]);
    }
    return { ok: true, data: _listarBiblioteca() };
  } catch (e) {
    return { ok: false, erro: e.message };
  }
}

function excluirPastaBiblioteca(token, idModelo) {
  try {
    var auth = _validarSessao(token);
    if (!auth.admin) return { ok: false, erro: 'Acesso restrito à educadora.' };
    var sh = _aba('BibliotecaTreinos', ['id', 'nome', 'descricao', 'fichasJson', 'atualizadoEm']);
    var dados = sh.getDataRange().getValues();
    for (var i = dados.length - 1; i >= 1; i--) {
      if (String(dados[i][0]) === String(idModelo)) {
        sh.deleteRow(i + 1);
      }
    }
    return { ok: true, data: _listarBiblioteca() };
  } catch (e) {
    return { ok: false, erro: e.message };
  }
}

/* ============================================================================
 * DIÁRIO & CHECK-INS (CALENDÁRIO)
 * ============================================================================ */

function _acompanhamentoAluno(email) {
  var shD = _aba('Diario', ['email', 'data', 'calorias', 'agua']);
  var dD = shD.getDataRange().getValues();
  var diario = [];
  for (var i = 1; i < dD.length; i++) {
    if (String(dD[i][0]).trim().toLowerCase() === email) {
      var dtStr = dD[i][1] instanceof Date ? Utilities.formatDate(dD[i][1], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(dD[i][1]).slice(0, 10);
      diario.push({
        data: dtStr,
        calorias: Number(dD[i][2]) || 0,
        agua: Number(dD[i][3]) || 0
      });
    }
  }

  var shC = _aba('Checkins', ['email', 'data', 'status']);
  var dC = shC.getDataRange().getValues();
  var checkins = [];
  for (var j = 1; j < dC.length; j++) {
    if (String(dC[j][0]).trim().toLowerCase() === email) {
      var dtC = dC[j][1] instanceof Date ? Utilities.formatDate(dC[j][1], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(dC[j][1]).slice(0, 10);
      checkins.push({
        data: dtC,
        status: String(dC[j][2] || '')
      });
    }
  }
  return { diario: diario, checkins: checkins };
}

function acompanhamento(token) {
  try {
    var auth = _validarSessao(token);
    return { ok: true, data: _acompanhamentoAluno(auth.email) };
  } catch (e) {
    return { ok: false, erro: e.message };
  }
}

function salvarDiario(token, data, calorias, agua) {
  try {
    var auth = _validarSessao(token);
    var dt = String(data || '').slice(0, 10);
    var cal = Math.max(0, Number(calorias) || 0);
    var ag = Math.max(0, Number(agua) || 0);
    var sh = _aba('Diario', ['email', 'data', 'calorias', 'agua']);
    var dados = sh.getDataRange().getValues();
    for (var i = 1; i < dados.length; i++) {
      var rowDt = dados[i][1] instanceof Date ? Utilities.formatDate(dados[i][1], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(dados[i][1]).slice(0, 10);
      if (String(dados[i][0]).trim().toLowerCase() === auth.email && rowDt === dt) {
        sh.getRange(i + 1, 3, 1, 2).setValues([[cal, ag]]);
        return { ok: true, data: true };
      }
    }
    sh.appendRow([auth.email, dt, cal, ag]);
    return { ok: true, data: true };
  } catch (e) {
    return { ok: false, erro: e.message };
  }
}

function salvarCheckin(token, data, status) {
  try {
    var auth = _validarSessao(token);
    var dt = String(data || '').slice(0, 10);
    var st = String(status || '').trim();
    var sh = _aba('Checkins', ['email', 'data', 'status']);
    var dados = sh.getDataRange().getValues();
    for (var i = dados.length - 1; i >= 1; i--) {
      var rowDt = dados[i][1] instanceof Date ? Utilities.formatDate(dados[i][1], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(dados[i][1]).slice(0, 10);
      if (String(dados[i][0]).trim().toLowerCase() === auth.email && rowDt === dt) {
        if (!st) {
          sh.deleteRow(i + 1);
        } else {
          sh.getRange(i + 1, 3).setValue(st);
        }
        return { ok: true, data: true };
      }
    }
    if (st) sh.appendRow([auth.email, dt, st]);
    return { ok: true, data: true };
  } catch (e) {
    return { ok: false, erro: e.message };
  }
}

/* ============================================================================
 * AVALIAÇÕES FÍSICAS (ACSM), TESTE ERGOMÉTRICO E POSTURAL (PAP)
 * ============================================================================ */

function _processarAvaliacaoACSM(av, idade, sexo) {
  var peso = av.peso !== '' && av.peso != null ? Number(av.peso) : null;
  var altura = av.altura !== '' && av.altura != null ? Number(av.altura) : null;
  var gordura = av.gordura !== '' && av.gordura != null ? Number(av.gordura) : null;
  var fc = av.fc !== '' && av.fc != null ? Number(av.fc) : null;
  var sx = sexo === 'M' ? 'M' : 'F';
  var id = Number(idade) || 30;

  var imc = null, imcClassif = '';
  if (peso && altura && peso >= 20 && altura >= 80) {
    imc = Math.round((peso / Math.pow(altura / 100, 2)) * 10) / 10;
    if (imc < 18.5) imcClassif = 'Baixo peso';
    else if (imc < 25) imcClassif = 'Eutrófico / Normal';
    else if (imc < 30) imcClassif = 'Sobrepeso';
    else if (imc < 35) imcClassif = 'Obesidade Grau I';
    else if (imc < 40) imcClassif = 'Obesidade Grau II';
    else imcClassif = 'Obesidade Grau III';
  }

  var gorduraClassif = '';
  if (gordura && gordura > 0) {
    if (sx === 'M') {
      if (gordura < 6) gorduraClassif = 'Essencial';
      else {
        var cm = id < 30 ? [10.5, 14.8, 18.6] : id < 40 ? [14.5, 18.2, 21.3] : id < 50 ? [17.4, 20.6, 23.4] : id < 60 ? [19.1, 22.1, 24.6] : [19.7, 22.6, 25.2];
        gorduraClassif = gordura <= cm[0] ? 'Atleta' : gordura <= cm[1] ? 'Bom / Fitness' : gordura <= cm[2] ? 'Aceitável' : 'Sobrepeso / Obesidade';
      }
    } else {
      if (gordura < 14) gorduraClassif = 'Essencial';
      else {
        var cf = id < 30 ? [16.5, 19.4, 22.7] : id < 40 ? [17.4, 20.8, 24.6] : id < 50 ? [19.8, 23.8, 27.6] : id < 60 ? [22.5, 27.0, 30.4] : [23.2, 27.9, 31.3];
        gorduraClassif = gordura <= cf[0] ? 'Atleta' : gordura <= cf[1] ? 'Bom / Fitness' : gordura <= cf[2] ? 'Aceitável' : 'Sobrepeso / Obesidade';
      }
    }
  }

  var fcMax = Math.round(208 - 0.7 * id);
  var fcCalc = { fcMax: fcMax, fcReserva: null, zonas: null };
  if (fc && fc > 30 && fc < fcMax) {
    var res = fcMax - fc;
    fcCalc.fcReserva = res;
    fcCalc.zonas = {
      z1: Math.round(fc + 0.50 * res) + '–' + Math.round(fc + 0.60 * res) + ' bpm',
      z2: Math.round(fc + 0.60 * res) + '–' + Math.round(fc + 0.70 * res) + ' bpm',
      z3: Math.round(fc + 0.70 * res) + '–' + Math.round(fc + 0.85 * res) + ' bpm'
    };
  }

  var testesLimpos = (av.testes || []).filter(function(t) {
    return String(t.valor || '').trim() !== '' || String(t.resultado || '').trim() !== '';
  });

  var postural = av.postural || {};
  postural.testesFunc = (postural.testesFunc || []).filter(function(tf) {
    return String(tf.resultado || '').trim() !== '';
  });

  return {
    id: av.id || Utilities.getUuid(),
    data: String(av.data || new Date().toISOString().slice(0, 10)).slice(0, 10),
    sexo: sx,
    peso: peso,
    altura: altura,
    imc: imc,
    imcClassif: imcClassif,
    gordura: gordura,
    gorduraClassif: gorduraClassif,
    dobras: av.dobras || {},
    fc: fc,
    fcCalc: fcCalc,
    pa: String(av.pa || '').trim(),
    medidas: av.medidas || {},
    testes: testesLimpos,
    ergometrico: av.ergometrico || {},
    postural: postural,
    obs: String(av.obs || '').trim()
  };
}

function _listarAvaliacoesAluno(email) {
  var sh = _aba('Avaliacoes', ['id', 'email', 'data', 'json']);
  var dados = sh.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < dados.length; i++) {
    if (String(dados[i][1]).trim().toLowerCase() === email) {
      try {
        var obj = JSON.parse(dados[i][3]);
        obj.id = String(dados[i][0]);
        out.push(obj);
      } catch (e) {}
    }
  }
  out.sort(function(a, b) { return String(b.data).localeCompare(String(a.data)); });
  return out;
}

function minhasAvaliacoes(token) {
  try {
    var auth = _validarSessao(token);
    return { ok: true, data: _listarAvaliacoesAluno(auth.email) };
  } catch (e) {
    return { ok: false, erro: e.message };
  }
}

function salvarAvaliacao(token, emailAluno, av) {
  try {
    var auth = _validarSessao(token);
    if (!auth.admin) return { ok: false, erro: 'Acesso restrito à educadora.' };
    emailAluno = String(emailAluno || '').trim().toLowerCase();
    var aluno = _buscarAluno(emailAluno);
    if (!aluno) return { ok: false, erro: 'Aluno não encontrado.' };

    var reg = _processarAvaliacaoACSM(av, aluno.idade, av.sexo || aluno.sexo);
    var sh = _aba('Avaliacoes', ['id', 'email', 'data', 'json']);
    var dados = sh.getDataRange().getValues();
    var row = -1;
    for (var i = 1; i < dados.length; i++) {
      if (String(dados[i][0]) === String(reg.id) && String(dados[i][1]).trim().toLowerCase() === emailAluno) {
        row = i + 1;
        break;
      }
    }
    if (row > 0) {
      sh.getRange(row, 3, 1, 2).setValues([[reg.data, JSON.stringify(reg)]]);
    } else {
      sh.appendRow([reg.id, emailAluno, reg.data, JSON.stringify(reg)]);
    }

    var shAl = _aba('Alunos', ['email', 'nome', 'apelido', 'idade', 'sexo', 'bio', 'foto', 'criadoEm']);
    shAl.getRange(aluno.row, 5).setValue(reg.sexo);

    return { ok: true, data: _listarAvaliacoesAluno(emailAluno) };
  } catch (e) {
    return { ok: false, erro: e.message };
  }
}

function excluirAvaliacao(token, emailAluno, id) {
  try {
    var auth = _validarSessao(token);
    if (!auth.admin) return { ok: false, erro: 'Acesso restrito à educadora.' };
    emailAluno = String(emailAluno || '').trim().toLowerCase();
    var sh = _aba('Avaliacoes', ['id', 'email', 'data', 'json']);
    var dados = sh.getDataRange().getValues();
    for (var i = dados.length - 1; i >= 1; i--) {
      if (String(dados[i][0]) === String(id) && String(dados[i][1]).trim().toLowerCase() === emailAluno) {
        sh.deleteRow(i + 1);
      }
    }
    return { ok: true, data: _listarAvaliacoesAluno(emailAluno) };
  } catch (e) {
    return { ok: false, erro: e.message };
  }
}

/* ============================================================================
 * PAINEL DA EDUCADORA (ADMIN)
 * ============================================================================ */

function listarAlunos(token) {
  try {
    var auth = _validarSessao(token);
    if (!auth.admin) return { ok: false, erro: 'Acesso restrito à educadora.' };

    var shAl = _aba('Alunos', ['email', 'nome', 'apelido', 'idade', 'sexo', 'bio', 'foto', 'criadoEm']);
    var dadosAl = shAl.getDataRange().getValues();

    var shAn = _aba('Anamnese', ['email', 'data', 'respostasJson']);
    var dadosAn = shAn.getDataRange().getValues();
    var mapAn = {};
    for (var i = 1; i < dadosAn.length; i++) {
      var emA = String(dadosAn[i][0]).trim().toLowerCase();
      if (emA) mapAn[emA] = true;
    }

    var shPq = _aba('Parq', ['email', 'data', 'temSim', 'respostasJson']);
    var dadosPq = shPq.getDataRange().getValues();
    var mapPq = {};
    for (var j = 1; j < dadosPq.length; j++) {
      var emP = String(dadosPq[j][0]).trim().toLowerCase();
      if (emP) {
        var alerta = dadosPq[j][2] === true || String(dadosPq[j][2]).toUpperCase() === 'TRUE';
        mapPq[emP] = { ok: true, alerta: alerta };
      }
    }

    var shTr = _aba('PastasTreino', ['id', 'email', 'nome', 'dataInicio', 'dataFim', 'fichasJson', 'criadoEm']);
    var dadosTr = shTr.getDataRange().getValues();
    var hojeStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    var mapTrPastas = {};
    for (var k = 1; k < dadosTr.length; k++) {
      var emT = String(dadosTr[k][1]).trim().toLowerCase();
      var dtFimT = dadosTr[k][4] instanceof Date
        ? Utilities.formatDate(dadosTr[k][4], Session.getScriptTimeZone(), 'yyyy-MM-dd')
        : String(dadosTr[k][4] || '').slice(0, 10);
      if (emT && (!dtFimT || dtFimT >= hojeStr)) {
        mapTrPastas[emT] = (mapTrPastas[emT] || 0) + 1;
      }
    }

    var lista = [];
    for (var r = 1; r < dadosAl.length; r++) {
      var em = String(dadosAl[r][0]).trim().toLowerCase();
      if (!em) continue;
      var pqInfo = mapPq[em] || { ok: false, alerta: false };
      var pastasCount = mapTrPastas[em] || 0;
      lista.push({
        email: em,
        nome: String(dadosAl[r][1] || ''),
        apelido: String(dadosAl[r][2] || ''),
        idade: Number(dadosAl[r][3]) || '',
        sexo: String(dadosAl[r][4] || 'F'),
        bio: String(dadosAl[r][5] || ''),
        foto: String(dadosAl[r][6] || ''),
        anamneseOk: !!mapAn[em],
        parqOk: pqInfo.ok,
        parqAlerta: pqInfo.alerta,
        diasComTreino: pastasCount
      });
    }
    return { ok: true, data: lista };
  } catch (e) {
    return { ok: false, erro: e.message };
  }
}

function detalheAluno(token, emailAluno) {
  try {
    var auth = _validarSessao(token);
    if (!auth.admin) return { ok: false, erro: 'Acesso restrito à educadora.' };
    var email = String(emailAluno || '').trim().toLowerCase();
    var aluno = _buscarAluno(email);
    if (!aluno) return { ok: false, erro: 'Aluno não encontrado.' };

    var acomp = _acompanhamentoAluno(email);
    return {
      ok: true,
      data: {
        aluno: aluno,
        pastas: _listarPastasAluno(email),
        avaliacoes: _listarAvaliacoesAluno(email),
        anamnese: _buscarAnamnese(email),
        parq: _buscarParq(email),
        diario: acomp.diario,
        checkins: acomp.checkins
      }
    };
  } catch (e) {
    return { ok: false, erro: e.message };
  }
}

/* ============================================================================
 * GERAÇÃO DE PDFs (TREINO E PAR-Q) E ENVIO POR E-MAIL
 * ============================================================================ */

function _escHtml(s) {
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function _gerarBlobPdfTreino(emailAlvo, idPasta) {
  var aluno = _buscarAluno(emailAlvo);
  if (!aluno) throw new Error('Aluno não encontrado.');
  var pastas = _listarPastasAluno(emailAlvo);
  var hoje = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var selecionadas = idPasta
    ? pastas.filter(function(p) { return p.id === idPasta; })
    : pastas.filter(function(p) { return !p.dataFim || p.dataFim >= hoje; });

  if (!selecionadas.length && pastas.length) selecionadas = [pastas[0]];
  if (!selecionadas.length) throw new Error('Este aluno ainda não possui treinos cadastrados.');

  var blocos = '';
  selecionadas.forEach(function(pasta) {
    var periodo = [];
    if (pasta.dataInicio) periodo.push('Início: ' + _fmtDataBR(pasta.dataInicio));
    if (pasta.dataFim) periodo.push('Término: ' + _fmtDataBR(pasta.dataFim));
    blocos += '<div style="margin:18px 0 10px;padding:10px 14px;background:#EAE0CE;border-left:4px solid #7A553A;border-radius:6px">' +
      '<div style="font-size:16px;font-weight:bold;color:#3B2A22">' + _escHtml(pasta.nome) + '</div>' +
      (periodo.length ? '<div style="font-size:12px;color:#6E5644;margin-top:2px">' + _escHtml(periodo.join(' · ')) + '</div>' : '') +
    '</div>';

    (pasta.fichas || []).forEach(function(ficha) {
      var l = ficha.exercicios || [];
      if (!l.length) return;
      blocos += '<h2 style="background:#7A553A;color:#fff;padding:8px 14px;border-radius:8px;font-size:14px;margin:12px 0 6px">' + _escHtml(ficha.nome) + '</h2>';
      blocos += '<table style="width:100%;border-collapse:collapse;font-size:12.5px">' +
        '<tr style="background:#F3E9D7;color:#3B2A22"><th style="padding:7px;text-align:left;width:28px">#</th><th style="padding:7px;text-align:left">Exercício</th><th style="padding:7px;text-align:left;width:110px">Séries</th><th style="padding:7px;text-align:left;width:90px">Descanso</th><th style="padding:7px;text-align:left">Observações</th></tr>';
      l.forEach(function(ex, idx) {
        blocos += '<tr style="border-bottom:1px solid #DECAB2">' +
          '<td style="padding:7px;font-weight:bold">' + (idx + 1) + '</td>' +
          '<td style="padding:7px;font-weight:bold">' + _escHtml(ex.exercicio) + '</td>' +
          '<td style="padding:7px">' + _escHtml(ex.series || '—') + '</td>' +
          '<td style="padding:7px">' + _escHtml(ex.descanso || '—') + '</td>' +
          '<td style="padding:7px;color:#6E5644">' + _escHtml(ex.obs || '') + '</td>' +
        '</tr>';
      });
      blocos += '</table>';
    });
  });

  var html = '<!DOCTYPE html><html><head><meta charset="utf-8"></head><body style="font-family:Helvetica,Arial,sans-serif;color:#3B2A22;padding:20px">' +
    '<div style="border-bottom:2px solid #7A553A;padding-bottom:10px;margin-bottom:14px">' +
      '<h1 style="margin:0;font-size:22px;letter-spacing:1px">MEIRA WELLNESS</h1>' +
      '<p style="margin:4px 0 0;color:#6E5644;font-size:13px">Planilha de Treino Personalizado · Aluno(a): <b>' + _escHtml(aluno.nome) + '</b></p>' +
    '</div>' +
    blocos +
    '</body></html>';

  var blob = Utilities.newBlob(html, 'text/html', 'treino.html').getAs('application/pdf');
  blob.setName('Treino_MeiraWellness_' + aluno.nome.replace(/\s+/g, '_') + '.pdf');
  return blob;
}

function baixarPdf(token, emailAlvo, idPasta) {
  try {
    var auth = _validarSessao(token);
    var alvo = auth.admin && emailAlvo ? String(emailAlvo).trim().toLowerCase() : auth.email;
    var blob = _gerarBlobPdfTreino(alvo, idPasta || '');
    return {
      ok: true,
      data: {
        nome: blob.getName(),
        base64: Utilities.base64Encode(blob.getBytes())
      }
    };
  } catch (e) {
    return { ok: false, erro: e.message };
  }
}

function enviarPdf(token, emailAlvo, idPasta) {
  try {
    var auth = _validarSessao(token);
    var alvo = auth.admin && emailAlvo ? String(emailAlvo).trim().toLowerCase() : auth.email;
    var aluno = _buscarAluno(alvo);
    var blob = _gerarBlobPdfTreino(alvo, idPasta || '');
    MailApp.sendEmail({
      to: alvo,
      subject: 'Meira Wellness — Sua planilha de treino atualizada',
      htmlBody: '<p>Olá, <b>' + _escHtml(aluno.apelido || aluno.nome) + '</b>!</p><p>Segue em anexo a sua planilha de treino atualizada em PDF.</p><p>Bons treinos!<br><b>Meira Wellness</b></p>',
      attachments: [blob]
    });
    return { ok: true, data: true };
  } catch (e) {
    return { ok: false, erro: e.message };
  }
}

function baixarPdfParq(token, emailAlvo) {
  try {
    var auth = _validarSessao(token);
    var alvo = auth.admin && emailAlvo ? String(emailAlvo).trim().toLowerCase() : auth.email;
    var aluno = _buscarAluno(alvo);
    var pq = _buscarParq(alvo);
    if (!aluno || !pq) return { ok: false, erro: 'Questionário PAR-Q não encontrado.' };

    var linhas = pq.itens.map(function(it, idx) {
      var cor = it.resposta === 'Sim' ? '#9E3B2B' : '#3F6F4E';
      return '<tr style="border-bottom:1px solid #DECAB2">' +
        '<td style="padding:7px">' + (idx + 1) + '. ' + _escHtml(it.pergunta) + '</td>' +
        '<td style="padding:7px;font-weight:bold;text-align:center;color:' + cor + '">' + _escHtml(it.resposta) + '</td>' +
      '</tr>';
    }).join('');

    var html = '<!DOCTYPE html><html><head><meta charset="utf-8"></head><body style="font-family:Helvetica,Arial,sans-serif;color:#3B2A22;padding:20px">' +
      '<h1 style="margin:0 0 4px;font-size:20px">MEIRA WELLNESS — QUESTIONÁRIO PAR-Q</h1>' +
      '<p style="margin:0 0 14px;font-size:13px;color:#6E5644">Aluno(a): <b>' + _escHtml(aluno.nome) + '</b> · Data: ' + _escHtml(pq.data) + '</p>' +
      '<table style="width:100%;border-collapse:collapse;font-size:12px">' +
        '<tr style="background:#F3E9D7"><th style="padding:7px;text-align:left">Questão</th><th style="padding:7px;width:70px">Resposta</th></tr>' +
        linhas +
      '</table>' +
      '<p style="margin-top:16px;font-size:11.5px;color:#6E5644">Declaração assinada digitalmente na plataforma Meira Wellness.</p>' +
      '</body></html>';

    var blob = Utilities.newBlob(html, 'text/html', 'parq.html').getAs('application/pdf');
    var nomeArq = 'PARQ_MeiraWellness_' + aluno.nome.replace(/\s+/g, '_') + '.pdf';
    return {
      ok: true,
      data: {
        nome: nomeArq,
        base64: Utilities.base64Encode(blob.getBytes())
      }
    };
  } catch (e) {
    return { ok: false, erro: e.message };
  }
}
