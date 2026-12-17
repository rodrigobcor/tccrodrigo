/**
 * Gera registos fictícios de alunos e grava-os numa folha de cálculo do Google Sheets.
 * A folha é criada na primeira execução e atualizada nas seguintes.
 * Para executar: selecionar a função gerarFolhaDeCalculo e clicar em "Executar".
 */
const CONFIG = {
  quantidade: 1067,          // número de registos a gerar
  anosRetroativos: 12,     // AAAA >= ano atual - 12
  minPeriodosCurso: 8,     // duração mínima para concluir o curso
  maxPeriodosCurso: 12,    // duração máxima gerada
  probConcluido: 0.3,
  probPeriodoTrancado: 0.08, // probabilidade de um período passado ter sido trancado
  nomeFicheiro: 'dados_alunos'
};

const NOME_CURSO = 'Ciência da Computação';

// 40 disciplinas: chegam para 12 períodos com até 3 disciplinas cada
const DISCIPLINAS = [
  'Algoritmos', 'Programação I', 'Programação II', 'Estruturas de Dados', 'Cálculo I',
  'Cálculo II', 'Álgebra Linear', 'Geometria Analítica', 'Matemática Discreta', 'Lógica',
  'Probabilidade e Estatística', 'Física', 'Circuitos Digitais', 'Arquitetura de Computadores',
  'Sistemas Operativos', 'Redes de Computadores', 'Bases de Dados', 'Engenharia de Software',
  'Programação Orientada a Objetos', 'Análise de Algoritmos', 'Teoria da Computação',
  'Linguagens Formais', 'Compiladores', 'Paradigmas de Programação', 'Inteligência Artificial',
  'Aprendizagem Automática', 'Computação Gráfica', 'Sistemas Distribuídos', 'Segurança Informática',
  'Interação Pessoa-Máquina', 'Desenvolvimento Web', 'Desenvolvimento Móvel', 'Computação em Nuvem',
  'Cálculo Numérico', 'Investigação Operacional', 'Processamento de Imagem', 'Ciência de Dados',
  'Gestão de Projetos', 'Ética na Computação', 'Projeto Final'
];

// Pesos por 1000 ingressantes (estimativas; ver justificação na conversa)
const PESOS_INGRESSO = [
  ['Vestibular', 889],
  ['Transferência Externa Facultativa', 60],
  ['Aproveitamento de Estudos', 40],
  ['Transferência Externa Obrigatória', 8],
  ['Convênio de Cooperação Internacional', 2],
  ['Matrícula Cortesia', 1]
];

const SITUACOES_MATRICULA = ['Ativa', 'Trancada', 'Afastamento', 'Concluida'];
const RESULTADOS = ['Aprov. Nota', 'Reprov. Nota', 'Cancelado', 'Reprov. Freq.'];
// Pesos por 100 000 pessoas (estimativas de prevalência na população brasileira)
const PESOS_CONDICOES = [
  ['dificuldadesAprendizagem.dislexia', 4000],
  ['dificuldadesAprendizagem.discalculia', 2500],
  ['transtornoDefictAtencaoHiperatividade', 2500],
  ['dificuldadesAprendizagem.disgrafia', 1500],
  ['sensorial.baixaVisao', 1500],
  ['intelectual.limitacaoCognitiva', 1200],
  ['transtornoEspectroAutista', 1200],
  ['sensorial.deficienciaAuditivaParcial', 1000],
  ['transtornoOpositorDesafiador', 1000],
  ['altasHabilidadesSuperDotacao', 1000],
  ['dificuldadesAprendizagem.dislalia', 800],
  ['sensorial.visaoMonocular', 500],
  ['sensorial.cegueira', 200],
  ['sensorial.surdez', 200],
  ['fisicoMotora.paralisiaCerebral', 200],
  ['fisicoMotora.hemiplegia', 150],
  ['fisicoMotora.monoplegia', 150],
  ['fisicoMotora.amputacao', 150],
  ['fisicoMotora.paraplegia', 100],
  ['sindromeDeDown', 100],
  ['fisicoMotora.multiplasDeficiencias', 80],
  ['fisicoMotora.tetraplegia', 40],
  ['fisicoMotora.diplegia', 30],
  ['sensorial.surdocegueira', 10],
  ['fisicoMotora.nanismo', 10],
  ['transtornosGlobaisDesenvolvimento.sindromeDeRett', 10],
  ['transtornosGlobaisDesenvolvimento.sindromeDeHeller', 1]
];


function gerarFolhaDeCalculo() {
  const registos = [];
  for (let i = 0; i < CONFIG.quantidade; i++) {
    registos.push(gerarRegisto());
  }

  const folha = obterFolha();
  escreverAlunos(obterAba(folha, 'Alunos'), registos);
  escreverPeriodos(obterAba(folha, 'Periodos', 1), registos); // segunda aba
  escreverDisciplinas(obterAba(folha, 'Disciplinas'), registos);

  Logger.log('Folha de cálculo atualizada: ' + folha.getUrl());
}


// Reutiliza a folha já criada; só cria outra se não existir ou estiver no lixo
function obterFolha() {
  const propriedades = PropertiesService.getScriptProperties();
  const id = propriedades.getProperty('ID_FOLHA');

  if (id) {
    try {
      if (!DriveApp.getFileById(id).isTrashed()) {
        return SpreadsheetApp.openById(id);
      }
    } catch (erro) {
      // Só cria uma nova se o ficheiro já não existir; outros erros são mostrados
      if (!/no item with the given id/i.test(erro.message)) throw erro;
    }
  }

  const folha = SpreadsheetApp.create(CONFIG.nomeFicheiro);
  folha.getSheets()[0].setName('Alunos');
  propriedades.setProperty('ID_FOLHA', folha.getId());
  return folha;
}

function obterAba(folha, nome, posicao) {
  return folha.getSheetByName(nome) ||
    folha.insertSheet(nome, posicao ?? folha.getSheets().length);
}


/* ---------- Escrita no Sheets ---------- */

// Uma linha por aluno: dados do curso e condição de saúde
function escreverAlunos(aba, registos) {
  const camposCurso = ['nomeCurso', 'periodoIngresso', 'metodoIngresso',
    'periodoConclusao', 'mesEanoConclusao', 'situacaoMatricula'];
  const saude = registos.map(r => achatar(r.condicaoSaude));
  const camposSaude = Object.keys(saude[0]);

  const cabecalho = ['idAluno', ...camposCurso, ...camposSaude];
  const linhas = registos.map((r, i) => [
    i + 1,
    ...camposCurso.map(campo => r.curso[campo] ?? ''),
    ...camposSaude.map(campo => saude[i][campo])
  ]);

  escreverTabela(aba, cabecalho, linhas);

  // Apresenta os campos booleanos como caixas de verificação
  camposSaude.forEach(campo => {
    if (typeof saude[0][campo] === 'boolean') {
      aba.getRange(2, cabecalho.indexOf(campo) + 1, linhas.length, 1).insertCheckboxes();
    }
  });
}

// Uma linha por período de cada aluno
function escreverPeriodos(aba, registos) {
  const cabecalho = ['idAluno', 'periodo', 'situacao'];
  const linhas = [];

  registos.forEach((r, i) => {
    r.curso.situacaoPorPeriodo.forEach(p => {
      linhas.push([i + 1, p.periodo, p.situacao]);
    });
  });

  escreverTabela(aba, cabecalho, linhas);
}

// Uma linha por disciplina em cada período; liga à aba "Periodos" por idAluno e periodo
function escreverDisciplinas(aba, registos) {
  const cabecalho = ['idAluno', 'periodo', 'nomeDisciplina', 'resultado'];
  const linhas = [];

  registos.forEach((r, i) => {
    r.curso.situacaoPorPeriodo.forEach(p => {
      if (p.situacao === 'Trancado') {
        // Período trancado: uma linha sem disciplina, com resultado "Trancado"
        linhas.push([i + 1, p.periodo, '', 'Trancado']);
      }
      p.disciplinasCursadas.forEach(d => {
        linhas.push([i + 1, p.periodo, d.nomeDisciplina, d.resultado ?? '']);
      });
    });
  });

  escreverTabela(aba, cabecalho, linhas);
}

function escreverTabela(aba, cabecalho, linhas) {
  const dados = [cabecalho, ...linhas];

  // Apaga os dados, a formatação e as caixas de verificação da execução anterior
  aba.clear();
  aba.getRange(1, 1, aba.getMaxRows(), aba.getMaxColumns()).clearDataValidations();

  // Acrescenta linhas e colunas se a aba for pequena demais
  if (dados.length > aba.getMaxRows()) {
    aba.insertRowsAfter(aba.getMaxRows(), dados.length - aba.getMaxRows());
  }
  if (cabecalho.length > aba.getMaxColumns()) {
    aba.insertColumnsAfter(aba.getMaxColumns(), cabecalho.length - aba.getMaxColumns());
  }
  const intervalo = aba.getRange(1, 1, dados.length, cabecalho.length);

  // Formato de texto nas colunas de períodos e datas, para o Sheets não as converter
  cabecalho.forEach((nome, i) => {
    if (/periodo|mesEano/i.test(nome)) {
      aba.getRange(1, i + 1, dados.length, 1).setNumberFormat('@');
    }
  });

  intervalo.setValues(dados);
  aba.getRange(1, 1, 1, cabecalho.length).setFontWeight('bold').setBackground('#d9e2f3');
  aba.setFrozenRows(1);
  aba.autoResizeColumns(1, cabecalho.length);
}

// Converte { sensorial: { surdez: false } } em { 'sensorial.surdez': false }
function achatar(objeto, prefixo = '') {
  return Object.entries(objeto).reduce((resultado, [chave, valor]) => {
    const nome = prefixo + chave;
    if (typeof valor === 'object') {
      return Object.assign(resultado, achatar(valor, nome + '.'));
    }
    resultado[nome] = valor;
    return resultado;
  }, {});
}


function gerarRegisto() {
  return {
    curso: gerarCurso(),
    condicaoSaude: gerarCondicaoSaude()
  };
}


/* ---------- Períodos ----------
 * Cada período "AAAA/P" é convertido num índice (ano * 2 + P - 1),
 * o que facilita somar e comparar semestres.
 */
function indiceAtual() {
  const hoje = new Date();
  return hoje.getFullYear() * 2 + (hoje.getMonth() < 6 ? 0 : 1);
}

function formatarPeriodo(indice) {
  return `${Math.floor(indice / 2)}/${(indice % 2) + 1}`;
}

function gerarDataConclusao(indice) {
  const ano = Math.floor(indice / 2);
  const mes = indice % 2 === 0 ? '06' : '12';
  const dia = String(inteiroEntre(1, 20)).padStart(2, '0');
  return `${dia}/${mes}/${ano}`;
}


/* ---------- Curso ---------- */
function gerarCurso() {
  const atual = indiceAtual();
  const minimo = (new Date().getFullYear() - CONFIG.anosRetroativos) * 2;
  const concluido = Math.random() < CONFIG.probConcluido;
  // 'Concluida' é exclusiva dos alunos concluintes
  const situacaoMatricula = concluido
    ? 'Concluida'
    : sortear(SITUACOES_MATRICULA.filter(s => s !== 'Concluida'));

  let ingresso;
  let conclusao = null;
  let ultimoPeriodo;

  if (concluido) {
    const duracao = inteiroEntre(CONFIG.minPeriodosCurso, CONFIG.maxPeriodosCurso);
    // A conclusão tem de ser anterior ao período atual
    ingresso = inteiroEntre(minimo, atual - duracao);
    conclusao = ingresso + duracao - 1;
    ultimoPeriodo = conclusao;
  } else {
    ingresso = inteiroEntre(atual - CONFIG.maxPeriodosCurso + 1, atual);
    // Afastamento: o histórico termina no período anterior ao atual
    ultimoPeriodo = situacaoMatricula === 'Afastamento' ? atual - 1 : atual;
  }

  const aprovadas = new Set();
  const situacaoPorPeriodo = [];
  // Os concluintes mantêm sempre o mínimo de períodos cursados
  let trancamentosDisponiveis = concluido
    ? conclusao - ingresso + 1 - CONFIG.minPeriodosCurso
    : Infinity;

  for (let p = ingresso; p <= ultimoPeriodo; p++) {
    const trancadoAgora = situacaoMatricula === 'Trancada' && p === atual;
    // O primeiro período, o atual e o de conclusão não são trancados ao acaso
    const trancadoAntes = p > ingresso && p < atual && p !== conclusao &&
      trancamentosDisponiveis > 0 && Math.random() < CONFIG.probPeriodoTrancado;

    if (trancadoAgora || trancadoAntes) {
      trancamentosDisponiveis--;
      situacaoPorPeriodo.push({
        periodo: formatarPeriodo(p),
        situacao: 'Trancado',
        disciplinasCursadas: []
      });
      continue;
    }

    const inscrito = !concluido && p === atual;
    const disponiveis = DISCIPLINAS.filter(d => !aprovadas.has(d));

    const disciplinasCursadas = baralhar(disponiveis)
      .slice(0, inteiroEntre(1, 3))
      .map(nomeDisciplina => {
        // Disciplinas em curso ainda não têm resultado
        const resultado = inscrito ? null : sortearResultado();
        if (resultado === 'Aprov. Nota') aprovadas.add(nomeDisciplina);
        return { nomeDisciplina, resultado };
      });

    situacaoPorPeriodo.push({
      periodo: formatarPeriodo(p),
      situacao: inscrito ? 'Inscrito' : 'Cursado',
      disciplinasCursadas
    });
  }

  return {
    nomeCurso: NOME_CURSO,
    periodoIngresso: formatarPeriodo(ingresso),
    metodoIngresso: sortearPonderado(PESOS_INGRESSO),
    periodoConclusao: concluido ? formatarPeriodo(conclusao) : null,
    mesEanoConclusao: concluido ? gerarDataConclusao(conclusao) : null,
    situacaoMatricula,
    situacaoPorPeriodo
  };
}

// Aprovação mais provável do que os restantes resultados
function sortearResultado() {
  return Math.random() < 0.7 ? RESULTADOS[0] : sortear(RESULTADOS.slice(1));
}


/* ---------- Condição de saúde ---------- */
function gerarCondicaoSaude() {
  const condicao = {
    fisicoMotora: criarGrupo(['tetraplegia', 'paraplegia', 'diplegia', 'hemiplegia',
      'monoplegia', 'amputacao', 'nanismo', 'paralisiaCerebral', 'multiplasDeficiencias']),
    sensorial: criarGrupo(['surdocegueira', 'surdez', 'deficienciaAuditivaParcial',
      'cegueira', 'baixaVisao', 'visaoMonocular']),
    intelectual: criarGrupo(['limitacaoCognitiva']),
    transtornosGlobaisDesenvolvimento: criarGrupo(['sindromeDeRett', 'sindromeDeHeller']),
    dificuldadesAprendizagem: criarGrupo(['dislexia', 'dislalia', 'disgrafia', 'discalculia']),
    sindromeDeDown: false,
    transtornoEspectroAutista: false,
    transtornoDefictAtencaoHiperatividade: false,
    transtornoOpositorDesafiador: false,
    altasHabilidadesSuperDotacao: false,
    outras: ''
  };

  // Todos os alunos têm exatamente uma condição, sorteada com os pesos acima
  // O campo 'outras' fica sempre vazio
  const partes = sortearPonderado(PESOS_CONDICOES).split('.');
  const campo = partes.pop();
  const objeto = partes.length ? condicao[partes[0]] : condicao;
  objeto[campo] = true;
  return condicao;
}


/* ---------- Utilitários ---------- */
function criarGrupo(chaves) {
  return Object.fromEntries(chaves.map(chave => [chave, false]));
}

function inteiroEntre(min, max) {
  return Math.floor(Math.random() * (max - min + 1)) + min;
}

function sortear(lista) {
  return lista[inteiroEntre(0, lista.length - 1)];
}

// itens: [[valor, peso], ...]
function sortearPonderado(itens) {
  const total = itens.reduce((soma, item) => soma + item[1], 0);
  let alvo = Math.random() * total;
  for (const [valor, peso] of itens) {
    alvo -= peso;
    if (alvo < 0) return valor;
  }
  return itens[itens.length - 1][0];
}

function baralhar(lista) {
  const copia = lista.slice();
  for (let i = copia.length - 1; i > 0; i--) {
    const j = inteiroEntre(0, i);
    [copia[i], copia[j]] = [copia[j], copia[i]];
  }
  return copia;
}
