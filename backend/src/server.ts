
import {
  exigirLogin,
  exigirPerfil
} from "./middlewares/autorizacao.js";

import express from "express";
import cors from "cors";
import dotenv from "dotenv";
import {
  listarChamadosExcel,
  iniciarChamadoExcel,
  concluirChamadoExcel,
  cancelarChamadoExcel
} from "./services/excel.js";
import authRouter from "./auth.js";
import session from "express-session";
import { enviarEmailChamado } from "./services/email.js";

dotenv.config();

const app = express();
const PORT = 3000;

// Configuração de sessão
app.use(
  session({
    secret: process.env.SESSION_SECRET!,
    resave: false,
    saveUninitialized: false,
    cookie: {
      httpOnly: true,
      secure: false,
      sameSite: "lax",
      maxAge: 8 * 60 * 60 * 1000
    }
  })
);

// Configuração de acesso
app.use(cors({
  origin: "http://localhost:5173",
  credentials: true
}));

app.use(express.json());

// Autenticação Microsoft
app.use("/auth", authRouter);

// Verificar se a API está online
app.get("/api/health", (_req, res) => {
  res.json({
    sistema: "ABG Chamados",
    status: "online"
  });
});


// Consultar chamados reais da planilha no SharePoint
app.get("/api/chamados", exigirLogin, async (req, res) => {
  try {
    const token = req.session.accessToken;

    if (!token) {
      return res.status(401).json({
        erro: "Token Microsoft não encontrado. Faça login novamente."
      });
    }

    const registros = await listarChamadosExcel(token);

    res.json(registros);

  } catch (error) {
    console.error("Erro ao carregar chamados do Excel:", error);

    res.status(500).json({
      erro: "Não foi possível carregar os chamados da planilha.",
      detalhes: error instanceof Error ? error.message : "Erro desconhecido."
    });
  }
});

app.get("/api/chamados/:id", exigirLogin, async (req, res) => {
  try {
    const id = Number(req.params.id);
    const token = req.session.accessToken;

    if (!Number.isInteger(id) || id <= 0) {
      return res.status(400).json({
        mensagem: "ID do chamado inválido."
      });
    }

    if (!token) {
      return res.status(401).json({
        mensagem: "Sessão inválida. Faça login novamente."
      });
    }

    const registros = await listarChamadosExcel(token);
    const chamado = registros.find(item => item.id === id);

    if (!chamado) {
      return res.status(404).json({
        mensagem: "Chamado não encontrado."
      });
    }

    return res.json(chamado);

  } catch (error) {
    console.error("Erro ao consultar chamado:", error);

    return res.status(500).json({
      mensagem: "Não foi possível consultar o chamado."
    });
  }
});


// Iniciar atendimento diretamente no Excel

app.patch(
  "/api/chamados/:id/iniciar",
  exigirLogin,
  exigirPerfil("ADMIN", "OPERADOR"),
  async (req, res) => {
    try {
      const id = Number(req.params.id);
      const token = req.session.accessToken;
      const usuario = req.session.usuario;

      if (!Number.isInteger(id) || id <= 0) {
        return res.status(400).json({
          mensagem: "ID do chamado inválido."
        });
      }

      if (!token || !usuario) {
        return res.status(401).json({
          mensagem: "Sessão inválida. Faça login novamente."
        });
      }

      // Atualizar o chamado no Excel
      await iniciarChamadoExcel(token, id, usuario.nome);

      return res.json({
        mensagem: "Atendimento iniciado com sucesso.",
        chamado: {
          id,
          status: "EM ANDAMENTO",
          responsavelAtendimento: usuario.nome
        }
      });

    } catch (error) {
      console.error("Erro ao iniciar atendimento:", error);

      const mensagem =
        error instanceof Error
          ? error.message
          : "Erro desconhecido.";

      return res.status(400).json({
        mensagem: "Não foi possível iniciar o atendimento.",
        detalhes: mensagem
      });
    }
  }
);



// Cancelar chamado
app.patch(
  "/api/chamados/:id/cancelar",
  exigirLogin,
  exigirPerfil("ADMIN", "OPERADOR"),
  async (req, res) => {
    try {
      const id = Number(req.params.id);
      const token = req.session.accessToken;

      if (!Number.isInteger(id) || id <= 0) {
        return res.status(400).json({
          mensagem: "ID do chamado inválido."
        });
      }

      if (!token) {
        return res.status(401).json({
          mensagem: "Sessão inválida. Faça login novamente."
        });
      }

      await cancelarChamadoExcel(token, id);

      return res.json({
        mensagem: "Chamado cancelado com sucesso.",
        chamado: {
          id,
          status: "CANCELADO"
        }
      });

    } catch (error) {
      console.error("Erro ao cancelar chamado:", error);

      const mensagem =
        error instanceof Error
          ? error.message
          : "Erro desconhecido.";

      return res.status(400).json({
        mensagem: "Não foi possível cancelar o chamado.",
        detalhes: mensagem
      });
    }
  }
);



// Concluir chamado diretamente no Excel

app.patch(
  "/api/chamados/:id/concluir",
  exigirLogin,
  exigirPerfil("ADMIN", "OPERADOR"),
  async (req, res) => {
    try {
      const id = Number(req.params.id);
      const token = req.session.accessToken;

      if (!Number.isInteger(id) || id <= 0) {
        return res.status(400).json({
          mensagem: "ID do chamado inválido."
        });
      }

      if (!token) {
        return res.status(401).json({
          mensagem: "Sessão inválida. Faça login novamente."
        });
      }

      // Buscar os dados do chamado antes de atualizar
      let chamadoParaEmail;

      try {
        const registros = await listarChamadosExcel(token);
        chamadoParaEmail = registros.find(item => item.id === id);
      } catch (erro) {
        console.error("Não foi possível buscar os dados para o e-mail:", erro);
      }

      // Atualizar o chamado no Excel
      await concluirChamadoExcel(token, id);

      // Enviar notificação sem comprometer a atualização
      let notificacaoEmail = "Não enviada: dados do chamado não encontrados.";

      if (chamadoParaEmail) {
        try {
          await enviarEmailChamado(token, chamadoParaEmail);
          notificacaoEmail = "E-mail enviado com sucesso.";
        } catch (erro) {
          console.error("Falha ao enviar e-mail de conclusão:", erro);
          notificacaoEmail = "Chamado atualizado, mas não foi possível enviar o e-mail.";
        }
      }

      return res.json({
        mensagem: "Chamado concluído com sucesso.",
        notificacaoEmail,
        chamado: {
          id,
          status: "CONCLUIDO"
        }
      });

    } catch (error) {
      console.error("Erro ao concluir chamado:", error);

      const mensagem =
        error instanceof Error
          ? error.message
          : "Erro desconhecido.";

      return res.status(400).json({
        mensagem: "Não foi possível concluir o chamado.",
        detalhes: mensagem
      });
    }
  }
);



// Consultar usuário autenticado
app.get("/api/usuario", exigirLogin, (req, res) => {
  if (!req.session.usuario) {
    return res.status(401).json({
      erro: "Usuário não autenticado."
    });
  }

  res.json({
    nome: req.session.usuario.nome,
    email: req.session.usuario.email,
    perfil: req.session.usuario.perfil
  });
});

// Testar conexão com o site SharePoint
app.get("/api/sharepoint/teste", exigirLogin, async (req, res) => {
  try {
    const token = req.session.accessToken;

    if (!token) {
      return res.status(401).json({
        erro: "Token Microsoft não encontrado. Faça login novamente."
      });
    }

    const resposta = await fetch(
      "https://graph.microsoft.com/v1.0/sites/cabg.sharepoint.com:/sites/T.i?$select=id,displayName,webUrl",
      {
        headers: {
          Authorization: `Bearer ${token}`
        }
      }
    );

    const dados = await resposta.json();

    if (!resposta.ok) {
      return res.status(resposta.status).json({
        erro: "Falha ao consultar o SharePoint.",
        detalhes: dados.error?.message
      });
    }

    res.json({
      conectado: true,
      site: dados.displayName,
      endereco: dados.webUrl,
      identificador: dados.id
    });

  } catch (error) {
    console.error("Erro SharePoint:", error);

    res.status(500).json({
      erro: "Erro ao conectar ao Microsoft Graph."
    });
  }
});

// TESTE: acesso ao OneDrive pelo Microsoft Graph

// Diagnóstico das bibliotecas do SharePoint
app.get("/api/sharepoint/diagnostico", exigirLogin, async (req, res) => {
  try {
    const token = req.session.accessToken;

    if (!token) {
      return res.status(401).json({
        erro: "Token não encontrado."
      });
    }

    const headers = {
      Authorization: `Bearer ${token}`
    };

    const usuarioResponse = await fetch(
      "https://graph.microsoft.com/v1.0/me?$select=displayName,mail,userPrincipalName",
      { headers }
    );

    const usuario = await usuarioResponse.json();

    const siteResponse = await fetch(
      "https://graph.microsoft.com/v1.0/sites/cabg.sharepoint.com:/sites/T.i",
      { headers }
    );

    const site = await siteResponse.json();

    if (!siteResponse.ok) {
      return res.status(siteResponse.status).json({
        etapa: "Localizar site",
        erro: site.error
      });
    }

    const drivesResponse = await fetch(
      `https://graph.microsoft.com/v1.0/sites/${site.id}/drives`,
      { headers }
    );

    const drives = await drivesResponse.json();

    res.json({
      conta: usuarioResponse.ok ? {
        nome: usuario.displayName,
        email: usuario.mail,
        usuario: usuario.userPrincipalName
      } : usuario.error,
      site: site.displayName,
      statusBibliotecas: drivesResponse.status,
      bibliotecas: drivesResponse.ok
        ? drives.value.map((d: any) => ({
          nome: d.name,
          tipo: d.driveType
        }))
        : drives.error
    });

  } catch (error) {
    console.error("Erro no diagnóstico:", error);

    res.status(500).json({
      erro: "Falha no diagnóstico."
    });
  }
});


app.get("/api/sharepoint/arquivos", exigirLogin, async (req, res) => {
  try {
    const token = req.session.accessToken;

    if (!token) {
      return res.status(401).json({
        erro: "Token Microsoft não encontrado."
      });
    }

    const headers = {
      Authorization: `Bearer ${token}`
    };

    // Localizar o site
    const siteResponse = await fetch(
      "https://graph.microsoft.com/v1.0/sites/cabg.sharepoint.com:/sites/T.i",
      { headers }
    );

    const site = await siteResponse.json();

    if (!siteResponse.ok) {
      return res.status(siteResponse.status).json({
        etapa: "Localizar site",
        erro: site.error
      });
    }

    // Listar arquivos da biblioteca Documents
    const driveResponse = await fetch(
      `https://graph.microsoft.com/v1.0/sites/${site.id}/drives`,
      { headers }
    );

    const driveData = await driveResponse.json();

    if (!driveResponse.ok) {
      return res.status(driveResponse.status).json({
        etapa: "Localizar biblioteca",
        erro: driveData.error
      });
    }

    const biblioteca = driveData.value.find(
      (drive: { name: string }) => drive.name === "Documents"
    );

    if (!biblioteca) {
      return res.status(404).json({
        erro: "Biblioteca Documents não encontrada."
      });
    }

    // Consultar arquivos da raiz
    const arquivosResponse = await fetch(
      `https://graph.microsoft.com/v1.0/drives/${biblioteca.id}/root/children`,
      { headers }
    );

    const arquivosData = await arquivosResponse.json();

    if (!arquivosResponse.ok) {
      return res.status(arquivosResponse.status).json({
        etapa: "Listar arquivos",
        erro: arquivosData.error
      });
    }

    res.json({
      biblioteca: biblioteca.name,
      quantidade: arquivosData.value.length,
      arquivos: arquivosData.value.map((arquivo: {
        id: string;
        name: string;
        webUrl?: string;
        folder?: unknown;
        file?: unknown;
      }) => ({
        id: arquivo.id,
        nome: arquivo.name,
        endereco: arquivo.webUrl,
        tipo: arquivo.folder ? "Pasta" : "Arquivo"
      }))
    });

  } catch (error) {
    console.error("Erro ao listar arquivos:", error);

    res.status(500).json({
      erro: "Falha ao consultar arquivos do SharePoint."
    });
  }
});


app.get("/api/sharepoint/tabelas", exigirLogin, async (req, res) => {
  try {
    const token = req.session.accessToken;

    if (!token) {
      return res.status(401).json({
        erro: "Token Microsoft não encontrado."
      });
    }

    const headers = {
      Authorization: `Bearer ${token}`
    };

    // Localizar o site
    const siteResponse = await fetch(
      "https://graph.microsoft.com/v1.0/sites/cabg.sharepoint.com:/sites/T.i",
      { headers }
    );

    const site = await siteResponse.json();

    if (!siteResponse.ok) {
      return res.status(siteResponse.status).json({
        etapa: "Localizar site",
        erro: site.error
      });
    }

    // Localizar a biblioteca Documents
    const drivesResponse = await fetch(
      `https://graph.microsoft.com/v1.0/sites/${site.id}/drives`,
      { headers }
    );

    const drives = await drivesResponse.json();

    if (!drivesResponse.ok) {
      return res.status(drivesResponse.status).json({
        etapa: "Localizar biblioteca",
        erro: drives.error
      });
    }

    const biblioteca = drives.value.find(
      (drive: { name: string }) => drive.name === "Documents"
    );

    if (!biblioteca) {
      return res.status(404).json({
        erro: "Biblioteca Documents não encontrada."
      });
    }

    // Localizar o arquivo Excel
    const arquivoResponse = await fetch(
      `https://graph.microsoft.com/v1.0/drives/${biblioteca.id}/items/01XQ6DMJNPYTG52X77VFBJQJLEUXREMBH2`,
      { headers }
    );

    const arquivo = await arquivoResponse.json();

    if (!arquivoResponse.ok) {
      return res.status(arquivoResponse.status).json({
        etapa: "Localizar Excel",
        erro: arquivo.error
      });
    }

    // Consultar as tabelas existentes no Excel
    const tabelasResponse = await fetch(
      `https://graph.microsoft.com/v1.0/drives/${biblioteca.id}/items/${arquivo.id}/workbook/tables`,
      { headers }
    );

    const tabelas = await tabelasResponse.json();

    if (!tabelasResponse.ok) {
      return res.status(tabelasResponse.status).json({
        etapa: "Consultar tabelas do Excel",
        erro: tabelas.error
      });
    }

    res.json({
      arquivo: arquivo.name,
      biblioteca: biblioteca.name,
      quantidadeTabelas: tabelas.value.length,
      tabelas: tabelas.value.map((tabela: {
        id: string;
        name: string;
        showHeaders: boolean;
      }) => ({
        id: tabela.id,
        nome: tabela.name,
        possuiCabecalho: tabela.showHeaders
      }))
    });

  } catch (error) {
    console.error("Erro ao consultar tabelas:", error);

    res.status(500).json({
      erro: "Falha ao consultar as tabelas do Excel."
    });
  }
});


app.get("/api/sharepoint/colunas", exigirLogin, async (req, res) => {
  try {
    const token = req.session.accessToken;

    if (!token) {
      return res.status(401).json({
        erro: "Token Microsoft não encontrado."
      });
    }

    const headers = {
      Authorization: `Bearer ${token}`
    };

    const siteResponse = await fetch(
      "https://graph.microsoft.com/v1.0/sites/cabg.sharepoint.com:/sites/T.i",
      { headers }
    );

    const site = await siteResponse.json();

    if (!siteResponse.ok) {
      return res.status(siteResponse.status).json({
        erro: site.error
      });
    }

    const drivesResponse = await fetch(
      `https://graph.microsoft.com/v1.0/sites/${site.id}/drives`,
      { headers }
    );

    const drives = await drivesResponse.json();

    if (!drivesResponse.ok) {
      return res.status(drivesResponse.status).json({
        erro: drives.error
      });
    }

    const biblioteca = drives.value.find(
      (drive: { name: string }) => drive.name === "Documents"
    );

    if (!biblioteca) {
      return res.status(404).json({
        erro: "Biblioteca não encontrada."
      });
    }

    const arquivoId = "01XQ6DMJNPYTG52X77VFBJQJLEUXREMBH2";

    const resposta = await fetch(
      `https://graph.microsoft.com/v1.0/drives/${biblioteca.id}/items/${arquivoId}/workbook/tables/OfficeForms.Table/headerRowRange`,
      { headers }
    );

    const dados = await resposta.json();

    if (!resposta.ok) {
      return res.status(resposta.status).json({
        erro: dados.error
      });
    }

    res.json({
      arquivo: "CHAMADOS 2.xlsx",
      tabela: "OfficeForms.Table",
      colunas: dados.values?.[0] ?? []
    });

  } catch (error) {
    console.error("Erro ao consultar colunas:", error);

    res.status(500).json({
      erro: "Falha ao consultar os cabeçalhos do Excel."
    });
  }
});



app.get("/api/sharepoint/chamados-reais", exigirLogin, async (req, res) => {
  try {
    const token = req.session.accessToken;

    if (!token) {
      return res.status(401).json({
        erro: "Token Microsoft não encontrado."
      });
    }

    const headers = {
      Authorization: `Bearer ${token}`
    };

    // 1. Localizar o site
    const siteResponse = await fetch(
      "https://graph.microsoft.com/v1.0/sites/cabg.sharepoint.com:/sites/T.i",
      { headers }
    );

    const site = await siteResponse.json();

    if (!siteResponse.ok) {
      return res.status(siteResponse.status).json({
        etapa: "Localizar site",
        erro: site.error
      });
    }

    // 2. Localizar a biblioteca Documents
    const drivesResponse = await fetch(
      `https://graph.microsoft.com/v1.0/sites/${site.id}/drives`,
      { headers }
    );

    const drives = await drivesResponse.json();

    if (!drivesResponse.ok) {
      return res.status(drivesResponse.status).json({
        etapa: "Localizar biblioteca",
        erro: drives.error
      });
    }

    const biblioteca = drives.value.find(
      (drive: { name: string }) => drive.name === "Documents"
    );

    if (!biblioteca) {
      return res.status(404).json({
        erro: "Biblioteca Documents não encontrada."
      });
    }

    // 3. Identificar a planilha
    const arquivoId = "01XQ6DMJNPYTG52X77VFBJQJLEUXREMBH2";


    // 4. Buscar registros em páginas de 500
    const tamanhoPagina = 500;
    let deslocamento = 0;

    const registros: unknown[] = [];
    let paginasConsultadas = 0;

    while (true) {
      const urlAtual =
        `https://graph.microsoft.com/v1.0/drives/${biblioteca.id}/items/${arquivoId}/workbook/tables/OfficeForms.Table/rows?$top=${tamanhoPagina}&$skip=${deslocamento}`;

      const resposta: Response = await fetch(urlAtual, { headers });

      const dados: {
        value?: unknown[];
        error?: {
          code?: string;
          message?: string;
        };
      } = await resposta.json();

      if (!resposta.ok) {
        return res.status(resposta.status).json({
          etapa: "Consultar registros do Excel",
          pagina: paginasConsultadas + 1,
          erro: dados.error
        });
      }

      const linhas: unknown[] = dados.value ?? [];

      if (linhas.length === 0) {
        break;
      }

      registros.push(...linhas);
      paginasConsultadas++;

      deslocamento += linhas.length;

      // Última página: não há mais registros para buscar
      if (linhas.length < tamanhoPagina) {
        break;
      }
    }


    // 5. Retornar todos os registros encontrados
    return res.json({
      arquivo: "CHAMADOS 2.xlsx",
      tabela: "OfficeForms.Table",
      totalRegistros: registros.length,
      paginasConsultadas,
      registros
    });

  } catch (error) {
    console.error("Erro ao consultar chamados:", error);

    return res.status(500).json({
      erro: "Falha ao consultar os chamados do Excel."
    });
  }
});



// Teste de informações do site SharePoint
app.get("/api/sharepoint/grupo-teste", exigirLogin, async (req, res) => {
  try {
    const token = req.session.accessToken;

    if (!token) {
      return res.status(401).json({
        erro: "Token Microsoft não encontrado."
      });
    }

    const headers = {
      Authorization: `Bearer ${token}`
    };

    const siteResponse = await fetch(
      "https://graph.microsoft.com/v1.0/sites/cabg.sharepoint.com:/sites/T.i",
      { headers }
    );

    const site = await siteResponse.json();

    if (!siteResponse.ok) {
      return res.status(siteResponse.status).json({
        etapa: "Localizar site",
        erro: site.error
      });
    }

    const grupoResponse = await fetch(
      `https://graph.microsoft.com/v1.0/sites/${site.id}?$select=id,displayName,webUrl,sharepointIds`,
      { headers }
    );

    const grupoDados = await grupoResponse.json();

    res.json({
      site: site.displayName,
      siteId: site.id,
      statusConsulta: grupoResponse.status,
      informacoes: grupoResponse.ok
        ? grupoDados
        : grupoDados.error
    });

  } catch (error) {
    console.error("Erro ao consultar grupo:", error);

    res.status(500).json({
      erro: "Falha no diagnóstico do grupo."
    });
  }
});



app.get("/api/sharepoint/grupo-teste", exigirLogin, async (req, res) => {
  try {
    const token = req.session.accessToken;

    if (!token) {
      return res.status(401).json({
        erro: "Token Microsoft não encontrado."
      });
    }

    const headers = {
      Authorization: `Bearer ${token}`
    };

    // 1. Localizar o site
    const siteResponse = await fetch(
      "https://graph.microsoft.com/v1.0/sites/cabg.sharepoint.com:/sites/T.i",
      { headers }
    );

    const site = await siteResponse.json();

    if (!siteResponse.ok) {
      return res.status(siteResponse.status).json({
        etapa: "Localizar site",
        erro: site.error
      });
    }

    // 2. Consultar grupos associados ao site
    const grupoResponse = await fetch(
      `https://graph.microsoft.com/v1.0/sites/${site.id}/?$select=id,displayName,webUrl,sharepointIds`,
      { headers }
    );

    const grupoDados = await grupoResponse.json();

    // 3. Retornar informações para diagnóstico
    res.json({
      site: site.displayName,
      siteId: site.id,
      statusConsulta: grupoResponse.status,
      informacoes: grupoResponse.ok
        ? grupoDados
        : grupoDados.error
    });

  } catch (error) {
    console.error("Erro ao consultar grupo:", error);

    res.status(500).json({
      erro: "Falha no diagnóstico do grupo."
    });
  }
});


// TESTE CONTROLADO: gravação pelo intervalo do Excel
app.get("/api/sharepoint/teste-gravacao", exigirLogin, async (req, res) => {
  try {
    const token = req.session.accessToken;

    if (!token) {
      return res.status(401).json({
        erro: "Token Microsoft não encontrado."
      });
    }

    const arquivoId = "01XQ6DMJNPYTG52X77VFBJQJLEUXREMBH2";

    const url =
      `https://graph.microsoft.com/v1.0/drives/b!CMTDffObP0CRUfAnsc4NTxbvx_R95adGqJq6gQrhHr80JrM3eHAeTqnXF8vZ00D6/items/${arquivoId}/workbook/worksheets/Sheet1/range(address='N2')`;

    const headers = {
      Authorization: `Bearer ${token}`,
      "Content-Type": "application/json"
    };

    // 1. Ler o conteúdo atual da célula
    const leitura = await fetch(url, { headers });
    const leituraDados = await leitura.json();

    if (!leitura.ok) {
      return res.status(leitura.status).json({
        etapa: "Leitura inicial",
        erro: leituraDados.error
      });
    }

    // Não sobrescrever conteúdo existente
    if (leituraDados.values?.[0]?.[0] !== null &&
      leituraDados.values?.[0]?.[0] !== "") {
      return res.status(409).json({
        etapa: "Verificação de segurança",
        mensagem: "A célula N2 já contém dados. Nenhuma alteração realizada."
      });
    }

    // 2. Tentar gravar
    const gravacao = await fetch(url, {
      method: "PATCH",
      headers,
      body: JSON.stringify({
        values: [["TESTE_ABG_GRAPH"]]
      })
    });

    const gravacaoDados = await gravacao.json();

    if (!gravacao.ok) {
      return res.status(gravacao.status).json({
        etapa: "Gravação",
        erro: gravacaoDados.error
      });
    }

    // 3. Ler novamente para confirmar, aguardando a atualização do Excel
    let valorGravado: unknown = "";

    for (let tentativa = 1; tentativa <= 5; tentativa++) {
      const verificacao = await fetch(url, { headers });
      const verificacaoDados = await verificacao.json();

      if (!verificacao.ok) {
        return res.status(verificacao.status).json({
          etapa: "Verificação da gravação",
          erro: verificacaoDados.error
        });
      }

      valorGravado = verificacaoDados.values?.[0]?.[0] ?? "";

      if (valorGravado === "TESTE_ABG_GRAPH") {
        break;
      }

      await new Promise(resolve => setTimeout(resolve, 1000));
    }

    // 4. Apagar somente se o valor for exatamente o texto do teste
    if (valorGravado !== "TESTE_ABG_GRAPH") {
      return res.status(500).json({
        etapa: "Verificação",
        mensagem: "O conteúdo gravado não corresponde ao teste.",
        valorEncontrado: valorGravado
      });
    }

    const limpeza = await fetch(url, {
      method: "PATCH",
      headers,
      body: JSON.stringify({
        values: [[""]]
      })
    });

    const limpezaDados = limpeza.ok ? null : await limpeza.json();

    if (!limpeza.ok) {
      return res.status(limpeza.status).json({
        etapa: "Limpeza",
        mensagem: "O teste foi gravado, mas não foi possível apagar o conteúdo.",
        erro: limpezaDados?.error
      });
    }

    return res.json({
      sucesso: true,
      leituraInicial: true,
      gravacao: true,
      verificacao: true,
      limpeza: true,
      mensagem: "A API conseguiu gravar, ler e apagar o conteúdo de teste."
    });

  } catch (error) {
    console.error("Erro no teste de gravação:", error);

    return res.status(500).json({
      erro: error instanceof Error
        ? error.message
        : "Erro desconhecido."
    });
  }
});


app.get("/api/sharepoint/teste-download", exigirLogin, async (req, res) => {
  try {
    const token = req.session.accessToken;

    if (!token) {
      return res.status(401).json({
        erro: "Token Microsoft não encontrado."
      });
    }

    const url =
      "https://graph.microsoft.com/v1.0/drives/b!CMTDffObP0CRUfAnsc4NTxbvx_R95adGqJq6gQrhHr80JrM3eHAeTqnXF8vZ00D6/items/01XQ6DMJNPYTG52X77VFBJQJLEUXREMBH2/content";

    const resposta = await fetch(url, {
      method: "GET",
      headers: {
        Authorization: `Bearer ${token}`
      },
      redirect: "manual"
    });

    return res.json({
      statusHTTP: resposta.status,
      redirecionamento: resposta.headers.get("location") ? "Sim" : "Não",
      tipoConteudo: resposta.headers.get("content-type"),
      mensagem:
        resposta.status === 302
          ? "Download autorizado pelo Microsoft Graph."
          : "Verifique o status retornado."
    });

  } catch (error) {
    console.error("Erro no teste de download:", error);

    return res.status(500).json({
      erro: error instanceof Error ? error.message : "Erro desconhecido."
    });
  }
});

app.get("/api/sharepoint/teste-permissao-arquivo", exigirLogin, async (req, res) => {
  try {
    const token = req.session.accessToken;

    const driveId = "b!CMTDffObP0CRUfAnsc4NTxbvx_R95adGqJq6gQrhHr80JrM3eHAeTqnXF8vZ00D6";
    const itemId = "01XQ6DMJIIRR7STD7SCJEZICNJW7M2LNV6";

    const url = `https://graph.microsoft.com/v1.0/drives/${driveId}/items/${itemId}`;

    const resposta = await fetch(url, {
      method: "GET",
      headers: {
        Authorization: `Bearer ${token}`
      }
    });

    const dados = await resposta.json();

    return res.status(resposta.status).json({
      statusHTTP: resposta.status,
      nomeArquivo: dados.name,
      tamanho: dados.size,
      mensagem: resposta.ok
        ? "Acesso ao arquivo confirmado."
        : dados.error
    });

  } catch (error) {
    return res.status(500).json({
      erro: error instanceof Error ? error.message : "Erro desconhecido."
    });
  }
});


app.post("/api/sharepoint/teste-upload", exigirLogin, async (req, res) => {
  try {
    const token = req.session.accessToken;

    if (!token) {
      return res.status(401).json({
        erro: "Usuário não autenticado."
      });
    }

    const driveId =
      "b!CMTDffObP0CRUfAnsc4NTxbvx_R95adGqJq6gQrhHr80JrM3eHAeTqnXF8vZ00D6";

    const nomeArquivo = "TESTE_GRAPH_ABG.txt";

    const conteudo = "Teste de gravação ABG Chamados - Microsoft Graph";

    const url =
      `https://graph.microsoft.com/v1.0/drives/${driveId}/root:/${nomeArquivo}:/content`;

    const resposta = await fetch(url, {
      method: "PUT",
      headers: {
        Authorization: `Bearer ${token}`,
        "Content-Type": "text/plain"
      },
      body: conteudo
    });

    const dados = await resposta.json();

    if (!resposta.ok) {
      return res.status(resposta.status).json({
        sucesso: false,
        etapa: "Upload",
        erro: dados.error
      });
    }

    return res.json({
      sucesso: true,
      mensagem: "Arquivo de teste criado no SharePoint.",
      nome: dados.name,
      id: dados.id,
      tamanho: dados.size
    });

  } catch (error) {
    console.error("Erro no teste de upload:", error);

    return res.status(500).json({
      erro: error instanceof Error
        ? error.message
        : "Erro desconhecido."
    });
  }
});


// Inicialização do servidor
app.listen(PORT, () => {
  console.log(`ABG Chamados API rodando em http://localhost:${PORT}`);
});
