/**
 * Gera um ficheiro JSON no Google Drive a partir desta folha de cálculo.
 * 1) Executar "Preparar folhas"  2) Preencher  3) Executar "Gerar JSON"
 */
const ANOS_ATRAS = 12;          // aceita anos desde (ano atual - 12) até ao ano atual
const VALORES_EM_LISTA = false; // true => "metodoIngresso": ["Vestibular"]

const OPCOES = {
  metodoIngresso: ['Vestibular', 'Aproveitamento de Estudos', 'Transferência Externa Obrigatória',
    'Transferência Externa Facultativa', 'Convênio de Cooperação Internacional', 'Matrícula Cortesia'],
  situacaoMatricula: ['Ativa', 'Trancada', 'Afastamento', 'Concluida'],
  situacaoPeriodo: ['Cursado', 'Inscrito'],
  resultado: ['Aprov. Nota', 'Reprov. Nota', 'Cancelado', 'Reprov. Freq.']
};

// [grupo, chaves]; grupo vazio = chave diretamente em "condicaoSaude"
const SAUDE = [
  ['fisicoMotora', ['tetraplegia', 'paraplegia', 'diplegia', 'hemiplegia', 'monoplegia',
    'amputacao', 'nanismo', 'paralisiaCerebral', 'multiplasDeficiencias']],
  ['sensorial', ['surdocegueira', 'surdez', 'deficienciaAuditivaParcial', 'cegueira',
    'baixaVisao', 'visaoMonocular']],
  ['intelectual', ['limitacaoCognitiva']],
  ['transtornosGlobaisDesenvolvimento', ['sindromeDeRett', 'sindromeDeHeller']],
  ['dificuldadesAprendizagem', ['dislexia', 'dislalia', 'disgrafia', 'discalculia']],
  ['', ['sindromeDeDown', 'transtornoEspectroAutista', 'transtornoDefictAtencaoHiperatividade',
    'transtornoOpositorDesafiador', 'altasHabilidadesSuperDotacao.']]
];

const CAMPOS_CURSO = ['nomeCurso', 'periodoIngresso', 'metodoIngresso',
  'periodoConclusao', 'mesEanoConclusao', 'situacaoMatricula'];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('JSON')
    .addItem('Preparar folhas', 'prepararFolhas')
    .addItem('Gerar JSON', 'gerarJson')
    .addToUi();
}

function periodosValidos_() {
  const atual = new Date().getFullYear();
  const lista = [];
  for (let ano = atual; ano >= atual - ANOS_ATRAS; ano--) {
    lista.push(ano + '/1', ano + '/2');
  }
  return lista;
}

function lista_(valores) {
  return SpreadsheetApp.newDataValidation()
    .requireValueInList(valores, true)
    .setAllowInvalid(false)
    .build();
}

/** Cria as folhas em falta. Não apaga folhas já existentes. */
function prepararFolhas() {
  const ss = SpreadsheetApp.getActive();
  const periodos = periodosValidos_();

  if (!ss.getSheetByName('Curso')) {
    const f = ss.insertSheet('Curso');
    f.getRange('A1:B1').setValues([['Campo', 'Valor']]).setFontWeight('bold');
    f.getRange(2, 1, CAMPOS_CURSO.length, 1).setValues(CAMPOS_CURSO.map(c => [c]));
    f.getRange('B2:B7').setNumberFormat('@');
    f.getRange('B3').setDataValidation(lista_(periodos));
    f.getRange('B4').setDataValidation(lista_(OPCOES.metodoIngresso));
    f.getRange('B5').setDataValidation(lista_(periodos));
    f.getRange('B6').setNote('Formato DD/MM/AAAA (pode ficar vazio)');
    f.getRange('B7').setDataValidation(lista_(OPCOES.situacaoMatricula));
    f.setColumnWidths(1, 2, 260);
  }

  if (!ss.getSheetByName('Periodos')) {
    const f = ss.insertSheet('Periodos');
    f.getRange('A1:D1')
      .setValues([['periodo', 'situacao', 'nomeDisciplina', 'resultado']])
      .setFontWeight('bold');
    f.getRange('A2:D500').setNumberFormat('@');
    f.getRange('A2:A500').setDataValidation(lista_(periodos));
    f.getRange('B2:B500').setDataValidation(lista_(OPCOES.situacaoPeriodo));
    f.getRange('D2:D500').setDataValidation(lista_(OPCOES.resultado));
    f.setColumnWidths(1, 4, 180);
  }

  if (!ss.getSheetByName('Saude')) {
    const f = ss.insertSheet('Saude');
    const linhas = [];
    SAUDE.forEach(([grupo, chaves]) => chaves.forEach(c => linhas.push([grupo, c])));
    f.getRange('A1:C1').setValues([['grupo', 'condicao', 'valor']]).setFontWeight('bold');
    f.getRange(2, 1, linhas.length, 2).setValues(linhas);
    f.getRange(2, 3, linhas.length, 1).insertCheckboxes();
    f.getRange(linhas.length + 2, 2).setValue('outras');
    f.setColumnWidths(1, 3, 260);
  }
}

function gerarJson() {
  const ss = SpreadsheetApp.getActive();
  const ui = SpreadsheetApp.getUi();
  const fCurso = ss.getSheetByName('Curso');
  const fPeriodos = ss.getSheetByName('Periodos');
  const fSaude = ss.getSheetByName('Saude');
  if (!fCurso || !fPeriodos || !fSaude) {
    ui.alert('Execute primeiro "Preparar folhas".');
    return;
  }

  const erros = [];
  const periodos = periodosValidos_();
  const validar = (valor, opcoes, campo) => {
    if (!opcoes.includes(valor)) erros.push(campo + ': valor inválido ou vazio ("' + valor + '")');
    return VALORES_EM_LISTA ? [valor] : valor;
  };

  // Curso
  const v = {};
  fCurso.getRange(2, 1, CAMPOS_CURSO.length, 2).getDisplayValues()
    .forEach(([campo, valor]) => v[campo] = valor.trim());

  if (!v.nomeCurso) erros.push('nomeCurso: obrigatório');
  if (!periodos.includes(v.periodoIngresso)) erros.push('periodoIngresso: inválido ou vazio');
  if (v.periodoConclusao) {
    if (!periodos.includes(v.periodoConclusao)) erros.push('periodoConclusao: inválido');
    else if (v.periodoConclusao < v.periodoIngresso) erros.push('periodoConclusao: anterior ao ingresso');
  }
  if (v.mesEanoConclusao && !dataValida_(v.mesEanoConclusao)) {
    erros.push('mesEanoConclusao: use DD/MM/AAAA, com data real e ano permitido');
  }

  const curso = {
    nomeCurso: v.nomeCurso,
    periodoIngresso: v.periodoIngresso,
    metodoIngresso: validar(v.metodoIngresso, OPCOES.metodoIngresso, 'metodoIngresso'),
    periodoConclusao: v.periodoConclusao || null,
    mesEanoConclusao: v.mesEanoConclusao || null,
    situacaoMatricula: validar(v.situacaoMatricula, OPCOES.situacaoMatricula, 'situacaoMatricula'),
    situacaoPorPeriodo: []
  };

  // Períodos e disciplinas
  const mapa = {};
  fPeriodos.getRange('A2:D500').getDisplayValues().forEach((linha, i) => {
    const [periodo, situacao, disciplina, resultado] = linha.map(x => x.trim());
    if (!periodo && !situacao && !disciplina && !resultado) return;
    const onde = 'Periodos, linha ' + (i + 2);

    if (!periodos.includes(periodo)) erros.push(onde + ': período inválido');
    else if (periodo < v.periodoIngresso) erros.push(onde + ': período anterior ao ingresso');

    if (!mapa[periodo]) {
      mapa[periodo] = {
        periodo: periodo,
        situacaoTexto: situacao,
        situacao: validar(situacao, OPCOES.situacaoPeriodo, onde + ', situacao'),
        disciplinasCursadas: []
      };
    } else if (situacao && situacao !== mapa[periodo].situacaoTexto) {
      erros.push(onde + ': situação diferente para o mesmo período');
    }

    if (disciplina) {
      mapa[periodo].disciplinasCursadas.push({
        nomeDisciplina: disciplina,
        resultado: validar(resultado, OPCOES.resultado, onde + ', resultado')
      });
    } else if (resultado) {
      erros.push(onde + ': resultado sem nome de disciplina');
    }
  });

  curso.situacaoPorPeriodo = Object.keys(mapa).sort().map(p => {
    const { situacaoTexto, ...dados } = mapa[p];
    return dados;
  });

  // Condição de saúde
  const marcados = {};
  let outras = '';
  fSaude.getDataRange().getValues().slice(1).forEach(([, chave, valor]) => {
    if (chave === 'outras') outras = String(valor).trim();
    else marcados[chave] = valor === true;
  });

  const condicaoSaude = {};
  SAUDE.forEach(([grupo, chaves]) => {
    const destino = grupo ? (condicaoSaude[grupo] = {}) : condicaoSaude;
    chaves.forEach(c => destino[c] = marcados[c] === true);
  });
  condicaoSaude.outras = outras;

  if (erros.length) {
    ui.alert('Corrija os erros:\n\n' + erros.slice(0, 20).join('\n'));
    return;
  }

  const json = JSON.stringify({ curso: curso, condicaoSaude: condicaoSaude }, null, 2);
  const nome = 'dados_' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss') + '.json';
  const ficheiro = DriveApp.createFile(nome, json, 'application/json');
  ui.alert('Ficheiro criado:\n' + ficheiro.getUrl());
}

function dataValida_(texto) {
  const m = texto.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (!m) return false;
  const dia = Number(m[1]), mes = Number(m[2]), ano = Number(m[3]);
  const data = new Date(ano, mes - 1, dia);
  const atual = new Date().getFullYear();
  return data.getDate() === dia && data.getMonth() === mes - 1 &&
    ano >= atual - ANOS_ATRAS && ano <= atual;
}
