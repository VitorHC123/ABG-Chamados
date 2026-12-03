
import type { Chamado, Status } from "../types/chamado.js";

const SITE_URL =
  "https://graph.microsoft.com/v1.0/sites/cabg.sharepoint.com:/sites/T.i";

const ARQUIVO_ID = "01XQ6DMJNPYTG52X77VFBJQJLEUXREMBH2";
const TABELA = "OfficeForms.Table";
const TAMANHO_PAGINA = 500;
// Controle de leitura do Excel
let cacheChamados: {
  dados: Chamado[];
  atualizadoEm: number;
} | null = null;

let consultaEmAndamento: Promise<Chamado[]> | null = null;

const TEMPO_CACHE = 5000;

// Limpa o cache após alterações na planilha
export function invalidarCacheChamadosExcel(): void {
  cacheChamados = null;
}

interface GraphLinha {
  index?: number;
  values?: unknown[][];
}

interface GraphResposta {
  value?: GraphLinha[];
  "@odata.nextLink"?: string;
  error?: {
    code?: string;
    message?: string;
  };
}

function texto(valor: unknown): string {
  if (valor === null || valor === undefined) return "";
  return String(valor).trim();
}

function dataExcel(valor: unknown): string | null {
  if (valor === null || valor === undefined || valor === "") {
    return null;
  }

  if (typeof valor === "number") {
    const data = new Date(
      Date.UTC(1899, 11, 30) + valor * 86400000
    );

    const dia = String(data.getUTCDate()).padStart(2, "0");
    const mes = String(data.getUTCMonth() + 1).padStart(2, "0");
    const ano = data.getUTCFullYear();
    const hora = String(data.getUTCHours()).padStart(2, "0");
    const minuto = String(data.getUTCMinutes()).padStart(2, "0");

    return `${dia}/${mes}/${ano} ${hora}:${minuto}`;
  }

  return texto(valor) || null;
}

function normalizarStatus(valor: unknown): Status {
  const status = texto(valor)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toUpperCase();

  if (status === "EM ANDAMENTO") return "EM ANDAMENTO";
  if (status === "CONCLUIDO") return "CONCLUIDO";
  if (status === "CANCELADO") return "CANCELADO";

  return "PENDENTE";
}

function converterLinha(linha: GraphLinha): Chamado | null {
  const valores = linha.values?.[0];

  if (!valores || valores.length < 12) return null;

  const id = Number(valores[0]);

  if (!Number.isFinite(id)) return null;

  return {
    id,
    horaInicio: dataExcel(valores[1]) ?? "",
    horaConclusao: dataExcel(valores[2]),
    para: texto(valores[3]),
    status: normalizarStatus(valores[4]),
    nome: texto(valores[5]),
    email: texto(valores[6]),
    setor: texto(valores[7]),
    responsavel: texto(valores[8]),
    problema: texto(valores[9]),
    anexo: texto(valores[10]) || null,
    responsavelAtendimento: texto(valores[11]) || null
  };
}

async function lerRespostaGraph(
  resposta: Response,
  operacao: string
): Promise<any> {
  const corpo = await resposta.text();

  let dados: any = {};

  try {
    dados = corpo ? JSON.parse(corpo) : {};
  } catch {
    dados = { respostaOriginal: corpo };
  }

  if (!resposta.ok) {
    console.error(`Erro Microsoft Graph - ${operacao}`);
    console.error("Status HTTP:", resposta.status);
    console.error("Resposta completa:", JSON.stringify(dados, null, 2));

    throw new Error(
      dados.error?.message ??
      dados.message ??
      `Erro HTTP ${resposta.status} ao executar ${operacao}.`
    );
  }

  return dados;
}

async function localizarBiblioteca(
  accessToken: string
): Promise<{ id: string }> {
  const headers = {
    Authorization: `Bearer ${accessToken}`
  };

  const siteResponse = await fetch(SITE_URL, { headers });

  const site = await lerRespostaGraph(
    siteResponse,
    "Localizar SharePoint"
  );

  const drivesResponse = await fetch(
    `https://graph.microsoft.com/v1.0/sites/${site.id}/drives`,
    { headers }
  );

  const drives = await lerRespostaGraph(
    drivesResponse,
    "Localizar biblioteca"
  );

  const biblioteca = drives.value?.find(
    (drive: { name: string }) => drive.name === "Documents"
  );

  if (!biblioteca) {
    throw new Error("Biblioteca Documents não encontrada.");
  }

  return biblioteca;
}

async function localizarLinhaChamado(
  accessToken: string,
  idChamado: number
): Promise<{
  bibliotecaId: string;
  linha: GraphLinha;
}> {
  const headers = {
    Authorization: `Bearer ${accessToken}`
  };

  const biblioteca = await localizarBiblioteca(accessToken);

  let deslocamento = 0;
  let proximaUrl: string | null = null;

  while (true) {
    const url: string =
      proximaUrl ??
      `https://graph.microsoft.com/v1.0/drives/${biblioteca.id}/items/${ARQUIVO_ID}/workbook/tables/${TABELA}/rows?$top=${TAMANHO_PAGINA}&$skip=${deslocamento}`;

    const resposta = await fetch(url, { headers });

    const dados: GraphResposta = await lerRespostaGraph(
      resposta,
      "Localizar chamado no Excel"
    );

    const linhas = dados.value ?? [];

    const linhaEncontrada = linhas.find((linha) => {
      const valores = linha.values?.[0];
      return valores && Number(valores[0]) === idChamado;
    });

    if (linhaEncontrada) {
      return {
        bibliotecaId: biblioteca.id,
        linha: linhaEncontrada
      };
    }

    if (dados["@odata.nextLink"]) {
      proximaUrl = dados["@odata.nextLink"];
      deslocamento += linhas.length;
      continue;
    }

    if (linhas.length < TAMANHO_PAGINA || linhas.length === 0) {
      break;
    }

    deslocamento += linhas.length;
  }

  throw new Error(`Chamado ${idChamado} não encontrado no Excel.`);
}

export async function listarChamadosExcel(
  accessToken: string
): Promise<Chamado[]> {

  // Reutiliza os dados recentes por 5 segundos
  if (
    cacheChamados &&
    Date.now() - cacheChamados.atualizadoEm < TEMPO_CACHE
  ) {
    return cacheChamados.dados;
  }

  // Evita duas leituras simultâneas do Excel
  if (consultaEmAndamento) {
    return consultaEmAndamento;
  }

  consultaEmAndamento = (async () => {
    try {
      const headers = {
        Authorization: `Bearer ${accessToken}`
      };

      const biblioteca = await localizarBiblioteca(accessToken);

      const registros: Chamado[] = [];
      let deslocamento = 0;
      let proximaUrl: string | null = null;

      while (true) {
        const url: string =
          proximaUrl ??
          `https://graph.microsoft.com/v1.0/drives/${biblioteca.id}/items/${ARQUIVO_ID}/workbook/tables/${TABELA}/rows?$top=${TAMANHO_PAGINA}&$skip=${deslocamento}`;

        const resposta = await fetch(url, { headers });

        const dados: GraphResposta = await lerRespostaGraph(
          resposta,
          "Consultar linhas do Excel"
        );

        const linhas = dados.value ?? [];

        for (const linha of linhas) {
          const chamado = converterLinha(linha);

          if (chamado) {
            registros.push(chamado);
          }
        }

        if (dados["@odata.nextLink"]) {
          proximaUrl = dados["@odata.nextLink"];
          deslocamento += linhas.length;
          continue;
        }

        proximaUrl = null;

        if (linhas.length < TAMANHO_PAGINA || linhas.length === 0) {
          break;
        }

        deslocamento += linhas.length;
      }

      cacheChamados = {
        dados: registros,
        atualizadoEm: Date.now()
      };

      console.log(
        `Excel atualizado: ${registros.length} chamados carregados.`
      );

      return registros;

    } catch (error) {
      // Se houver falha temporária, conserva a última leitura válida
      if (cacheChamados) {
        console.warn(
          "Falha na leitura do Excel. Utilizando último resultado válido."
        );

        return cacheChamados.dados;
      }

      throw error;

    } finally {
      consultaEmAndamento = null;
    }
  })();

  return consultaEmAndamento;
}

export async function iniciarChamadoExcel(
  accessToken: string,
  idChamado: number,
  nomeTecnico: string
): Promise<void> {
  if (!Number.isFinite(idChamado) || idChamado <= 0) {
    throw new Error("ID do chamado inválido.");
  }

  if (!nomeTecnico.trim()) {
    throw new Error("Nome do técnico não informado.");
  }

  console.log("Iniciando atendimento do chamado:", idChamado);
  console.log("Técnico responsável:", nomeTecnico);

  const resultado = await localizarLinhaChamado(
    accessToken,
    idChamado
  );

  const valores = resultado.linha.values?.[0];

  if (!valores || valores.length < 12) {
    throw new Error("Os dados da linha estão incompletos.");
  }

  if (typeof resultado.linha.index !== "number") {
    throw new Error("Não foi possível identificar a linha no Excel.");
  }

  const statusAtual = texto(valores[4])
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toUpperCase();

  if (statusAtual !== "PENDENTE") {
    throw new Error(
      `O chamado ${idChamado} não está PENDENTE. Status atual: ${statusAtual || "vazio"}.`
    );
  }

  const valoresAtualizados = [...valores];

  valoresAtualizados[4] = "EM ANDAMENTO";
  valoresAtualizados[11] = nomeTecnico.trim();

  const numeroLinhaExcel = resultado.linha.index + 2;

  const urlAtualizacao =
    `https://graph.microsoft.com/v1.0/drives/${resultado.bibliotecaId}/items/${ARQUIVO_ID}/workbook/worksheets/Sheet1/range(address='E${numeroLinhaExcel}:L${numeroLinhaExcel}')`;

  const headers = {
    Authorization: `Bearer ${accessToken}`,
    "Content-Type": "application/json"
  };

  console.log("Linha do Excel:", numeroLinhaExcel);
  console.log("ID do chamado:", idChamado);

  const atualizacao = await fetch(urlAtualizacao, {
    method: "PATCH",
    headers,
    body: JSON.stringify({
      values: [[
        valoresAtualizados[4],
        valoresAtualizados[5],
        valoresAtualizados[6],
        valoresAtualizados[7],
        valoresAtualizados[8],
        valoresAtualizados[9],
        valoresAtualizados[10],
        valoresAtualizados[11]
      ]]
    })
  });

  await lerRespostaGraph(
    atualizacao,
    `Atualizar chamado ${idChamado} no Excel`
  );

  invalidarCacheChamadosExcel();

  console.log(
    `Chamado ${idChamado} iniciado com sucesso no Excel.`
  );
}

export async function concluirChamadoExcel(
  accessToken: string,
  idChamado: number
): Promise<void> {
  if (!Number.isFinite(idChamado) || idChamado <= 0) {
    throw new Error("ID do chamado inválido.");
  }

  console.log("Concluindo chamado:", idChamado);

  const resultado = await localizarLinhaChamado(
    accessToken,
    idChamado
  );

  const valores = resultado.linha.values?.[0];

  if (!valores || valores.length < 12) {
    throw new Error("Os dados da linha estão incompletos.");
  }

  if (typeof resultado.linha.index !== "number") {
    throw new Error("Não foi possível identificar a linha no Excel.");
  }

  const statusAtual = texto(valores[4])
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toUpperCase();

  if (
    statusAtual !== "EM ANDAMENTO" &&
    statusAtual !== "PENDENTE"
  ) {
    throw new Error(
      `O chamado ${idChamado} não pode ser concluído. Status atual: ${statusAtual || "vazio"}.`
    );
  }

  const numeroLinhaExcel = resultado.linha.index + 2;

  const agora = new Date();

  const numeroDataExcel =
    agora.getTime() / 86400000 + 25569;

  const urlAtualizacao =
    `https://graph.microsoft.com/v1.0/drives/${resultado.bibliotecaId}/items/${ARQUIVO_ID}/workbook/worksheets/Sheet1/range(address='C${numeroLinhaExcel}:L${numeroLinhaExcel}')`;

  const headers = {
    Authorization: `Bearer ${accessToken}`,
    "Content-Type": "application/json"
  };

  const atualizacao = await fetch(urlAtualizacao, {
    method: "PATCH",
    headers,
    body: JSON.stringify({
      values: [[
        numeroDataExcel,
        valores[3],
        "CONCLUIDO",
        valores[5],
        valores[6],
        valores[7],
        valores[8],
        valores[9],
        valores[10],
        valores[11]
      ]]
    })
  });

  await lerRespostaGraph(
    atualizacao,
    `Concluir chamado ${idChamado} no Excel`
  );

  invalidarCacheChamadosExcel();

  console.log(
    `Chamado ${idChamado} concluído com sucesso no Excel.`
  );
}


export async function cancelarChamadoExcel(
  accessToken: string,
  idChamado: number
): Promise<void> {
  if (!Number.isInteger(idChamado) || idChamado <= 0) {
    throw new Error("ID do chamado inválido.");
  }

  console.log("Cancelando chamado:", idChamado);

  const resultado = await localizarLinhaChamado(
    accessToken,
    idChamado
  );

  const valores = resultado.linha.values?.[0];

  if (!valores || valores.length < 12) {
    throw new Error("Os dados da linha estão incompletos.");
  }

  if (typeof resultado.linha.index !== "number") {
    throw new Error("Não foi possível identificar a linha no Excel.");
  }

  const statusAtual = texto(valores[4])
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toUpperCase();

  if (
    statusAtual !== "PENDENTE" &&
    statusAtual !== "EM ANDAMENTO"
  ) {
    throw new Error(
      `O chamado ${idChamado} não pode ser cancelado. Status atual: ${statusAtual || "vazio"}.`
    );
  }

  const numeroLinhaExcel = resultado.linha.index + 2;

  const urlAtualizacao =
    `https://graph.microsoft.com/v1.0/drives/${resultado.bibliotecaId}/items/${ARQUIVO_ID}/workbook/worksheets/Sheet1/range(address='E${numeroLinhaExcel}')`;

  const headers = {
    Authorization: `Bearer ${accessToken}`,
    "Content-Type": "application/json"
  };

  const atualizacao = await fetch(urlAtualizacao, {
    method: "PATCH",
    headers,
    body: JSON.stringify({
      values: [["CANCELADO"]]
    })
  });

  await lerRespostaGraph(
    atualizacao,
    `Cancelar chamado ${idChamado} no Excel`
  );

  invalidarCacheChamadosExcel();

  console.log(
    `Chamado ${idChamado} cancelado com sucesso no Excel.`
  );
}

