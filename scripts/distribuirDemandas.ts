/**
 * Distribuição automática de demandas (versão de demonstração, dados fictícios).
 *
 * Como testar: abra exemplo/demandas_exemplo.xlsx no Excel Online,
 * vá em Automatizar > Novo script, cole este código e execute.
 *
 * Lê a aba RELATORIO, ignora o que já está em BASE_GESTAO, aplica as regras
 * e regrava regra e analista na aba RESULTADO.
 */

interface Demanda {
  numero: number;
  tipo: string;
  uf: string;
  municipio: string;
  data: number;
  dias: number;
  regra: string;
  analista: string;
}

// Se o volume de demandas novas passar disto, nada é gravado.
const VOLUME_MAXIMO = 60;
const QTD_TRANSBORDO = 5;
const GERAIS = ["Analista I", "Analista J", "Analista K", "Analista L"];

const ABC = ["santo andre", "sao bernardo do campo", "sao caetano do sul", "diadema", "maua", "ribeirao pires", "rio grande da serra"];
// Capital, Grande SP (fora o ABC) e litoral não contam como interior.
const FORA_DO_INTERIOR = [
  "sao paulo", "osasco", "guarulhos", "mogi das cruzes", "barueri", "taboao da serra", "suzano", "carapicuiba",
  "itaquaquecetuba", "cotia", "embu das artes", "aruja", "mairipora", "santana de parnaiba", "itapevi", "jandira",
  "franco da rocha", "francisco morato", "caieiras", "cajamar", "ferraz de vasconcelos", "poa", "itapecerica da serra",
  "embu-guacu", "santa isabel", "biritiba-mirim", "guararema", "juquitiba", "pirapora do bom jesus", "salesopolis",
  "sao lourenco da serra", "vargem grande paulista",
  "santos", "praia grande", "guaruja", "sao vicente", "cubatao", "bertioga", "mongagua", "itanhaem", "peruibe",
  "caraguatatuba", "ubatuba", "sao sebastiao", "ilhabela"
];

function main(workbook: ExcelScript.Workbook): string {
  const regras = workbook.getWorksheet("REGRAS");
  const hoje = Number(regras.getRange("B4").getValue());
  const janela = Number(regras.getRange("B5").getValue());
  const limite = Number(regras.getRange("B6").getValue());
  const fonte = String(regras.getRange("B7").getValue());

  const feriados = lerTabela(workbook, "FERIADOS").linhas.map((l) => Number(l[0]));

  // 1. Demandas que já têm dono
  const base = lerTabela(workbook, "BASE_GESTAO");
  const colBase = coluna(base.cabecalho, "NÚMERO DA DEMANDA");
  const naBase = new Set<number>(base.linhas.map((l) => Number(l[colBase])));

  // 2. Filtro do relatório
  const rel = lerTabela(workbook, "RELATORIO");
  const c = {
    numero: coluna(rel.cabecalho, "Número da demanda"),
    principal: coluna(rel.cabecalho, "Sub Principal"),
    tipo: coluna(rel.cabecalho, "Tipo Lista"),
    uf: coluna(rel.cabecalho, "UF"),
    municipio: coluna(rel.cabecalho, "Município"),
    fonte: coluna(rel.cabecalho, "Fonte"),
    data: coluna(rel.cabecalho, "Data da demanda")
  };
  const novas: Demanda[] = [];
  for (const l of rel.linhas) {
    const numero = Number(l[c.numero]);
    const dias = diasUteis(Number(l[c.data]), hoje, feriados);
    const valida = l[c.principal] === true && String(l[c.fonte]) === fonte && dias - 1 < janela;
    if (!valida || naBase.has(numero)) continue;
    naBase.add(numero); // evita repetir um número que venha duas vezes no relatório
    novas.push({
      numero: numero, tipo: String(l[c.tipo]), uf: String(l[c.uf]), municipio: String(l[c.municipio]),
      data: Number(l[c.data]), dias: dias, regra: "", analista: ""
    });
  }

  // 3. Travas: param antes de gravar
  if (novas.length === 0) {
    throw new Error("TRAVA: nenhuma demanda nova. Confira se o relatório é o do dia. Nada foi gravado.");
  }
  if (novas.length > VOLUME_MAXIMO) {
    throw new Error(`TRAVA: ${novas.length} demandas novas (máximo ${VOLUME_MAXIMO}). Confira a base. Nada foi gravado.`);
  }

  // 4. Distribuição e gravação
  const carga = distribuir(novas, limite);
  gravar(workbook, novas, hoje);

  const resumo = Object.keys(carga).sort().map((a) => `${a}: ${carga[a]}`).join(" | ");
  return `${novas.length} demandas distribuídas. ${resumo}`;
}

/** Aplica as regras em ordem: a primeira que servir decide o analista. */
function distribuir(novas: Demanda[], limite: number): { [analista: string]: number } {
  const carga: { [analista: string]: number } = {};
  const total = (a: string): number => carga[a] || 0;
  const geral: Demanda[] = [];
  const dar = (d: Demanda, analista: string, regra: string): void => {
    d.analista = analista;
    d.regra = regra;
    carga[analista] = total(analista) + 1;
  };

  // Da mais antiga para a mais nova
  novas.sort((a, b) => a.data - b.data || a.numero - b.numero);

  const rj = novas.filter((d) => normalizar(d.uf) === "rio de janeiro");
  const interior = novas.filter((d) => ehInteriorOuAbc(d));
  const porTipo = novas.filter((d) => normalizar(d.uf) !== "rio de janeiro" && !ehInteriorOuAbc(d));

  // Acima do limite, as mais novas vão para o transbordo; o que sobrar vai para o grupo geral.
  const comTransbordo = (lista: Demanda[], titular: string, transbordo: string, regra: string): void => {
    const corte = lista.length > limite ? lista.length - QTD_TRANSBORDO : lista.length;
    lista.forEach((d, i) => {
      const alvo = i < corte ? titular : transbordo;
      if (total(alvo) < limite) dar(d, alvo, i < corte ? regra : `${regra} (transbordo)`);
      else geral.push(d);
    });
  };

  rj.forEach((d, i) => {
    const alvo = i % 2 === 0 ? "Analista A" : "Analista B";
    if (total(alvo) < limite) dar(d, alvo, "1. Região RJ");
    else geral.push(d);
  });
  comTransbordo(interior, "Analista C", "Analista D", "2. Interior de SP / ABC");
  comTransbordo(porTipo.filter((d) => ehTipo(d, ["cirurgia eletiva", "fidelizacao"])), "Analista E", "Analista F", "3. Cirurgia / Fidelização");
  comTransbordo(porTipo.filter((d) => ehTipo(d, ["cobranca", "reembolso"])), "Analista F", "Analista E", "4. Cobrança / Reembolso");

  const cotas: { [analista: string]: number } = { "Analista G": 5, "Analista H": 3 };
  for (const d of porTipo.filter((x) => ehTipo(x, ["consulta"]))) {
    const livres = Object.keys(cotas).filter((a) => total(a) < cotas[a]);
    if (livres.length > 0) dar(d, menosCarregado(livres, total), "5. Consulta");
    else geral.push(d);
  }

  geral.push(...porTipo.filter((d) => !ehTipo(d, ["cirurgia eletiva", "fidelizacao", "cobranca", "reembolso", "consulta"])));
  for (const d of geral) {
    const livres = GERAIS.filter((a) => total(a) < limite);
    if (livres.length > 0) dar(d, menosCarregado(livres, total), "6. Geral");
    else d.regra = "Sem analista disponível"; // fica para distribuição manual
  }
  return carga;
}

function gravar(workbook: ExcelScript.Workbook, novas: Demanda[], hoje: number): void {
  const tabela = workbook.getTable("TabelaResultado");
  const aba = tabela.getWorksheet();
  const ordenadas = novas.slice().sort((a, b) =>
    a.regra.localeCompare(b.regra) || a.analista.localeCompare(b.analista) || a.numero - b.numero);
  const linhas = ordenadas.map((d) => [hoje, d.numero, d.tipo, d.uf, d.municipio, d.data, d.dias, d.regra, d.analista]);

  tabela.getRangeBetweenHeaderAndTotal().clear(ExcelScript.ClearApplyTo.contents);
  aba.getRangeByIndexes(1, 0, linhas.length, 9).setValues(linhas);
  tabela.resize(aba.getRangeByIndexes(0, 0, linhas.length + 1, 9));
}

function lerTabela(workbook: ExcelScript.Workbook, aba: string): { cabecalho: string[], linhas: (string | number | boolean)[][] } {
  const valores = workbook.getWorksheet(aba).getUsedRange().getValues();
  return {
    cabecalho: valores[0].map((v) => String(v)),
    linhas: valores.slice(1).filter((l) => l[0] !== "")
  };
}

function coluna(cabecalho: string[], nome: string): number {
  const i = cabecalho.findIndex((h) => normalizar(h) === normalizar(nome));
  if (i < 0) throw new Error(`Não achei a coluna "${nome}".`);
  return i;
}

/** Equivale a DIATRABALHOTOTAL: conta as duas pontas, sem fins de semana e feriados. */
function diasUteis(inicio: number, fim: number, feriados: number[]): number {
  let total = 0;
  for (let dia = Math.floor(inicio); dia <= fim; dia++) {
    const semana = dia % 7; // no Excel, 0 = sábado e 1 = domingo
    if (semana > 1 && feriados.indexOf(dia) < 0) total++;
  }
  return total;
}

function ehInteriorOuAbc(d: Demanda): boolean {
  if (normalizar(d.uf) !== "sao paulo") return false;
  const m = normalizar(d.municipio);
  return ABC.indexOf(m) >= 0 || FORA_DO_INTERIOR.indexOf(m) < 0;
}

function ehTipo(d: Demanda, tipos: string[]): boolean {
  return tipos.indexOf(normalizar(d.tipo)) >= 0;
}

function menosCarregado(analistas: string[], total: (a: string) => number): string {
  return analistas.reduce((menor, a) => (total(a) < total(menor) ? a : menor));
}

function normalizar(texto: string): string {
  return texto.normalize("NFD").replace(/[\u0300-\u036f]/g, "").trim().toLowerCase();
}
