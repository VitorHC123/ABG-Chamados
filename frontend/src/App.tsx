
import { useEffect, useMemo, useState } from "react";
import "./App.css";

interface Chamado {
  id: number;
  horaInicio: string;
  horaConclusao: string | null;
  para: string;
  status: "PENDENTE" | "EM ANDAMENTO" | "CONCLUIDO" | "CANCELADO";
  nome: string;
  email: string;
  setor: string;
  responsavel: string;
  problema: string;
  anexo: string | null;
  responsavelAtendimento: string | null;
}

interface Usuario {
  nome: string;
  email: string;
  perfil: "ADMIN" | "OPERADOR" | "CONSULTA";
}

type Aba =
  | "abertos"
  | "andamento"
  | "concluidos"
  | "cancelados";

const ITENS_POR_PAGINA = 20;

function converterData(data: string | null): number {
  if (!data) return 0;

  const partes = data.match(
    /^(\d{2})\/(\d{2})\/(\d{4})(?:\s+(\d{2}):(\d{2}))?/
  );

  if (!partes) return 0;

  const [, dia, mes, ano, hora = "00", minuto = "00"] = partes;

  return new Date(
    Number(ano),
    Number(mes) - 1,
    Number(dia),
    Number(hora),
    Number(minuto)
  ).getTime();
}

function App() {
  const [apiStatus, setApiStatus] = useState("Verificando...");
  const [usuario, setUsuario] = useState<Usuario | null>(null);
  const [chamados, setChamados] = useState<Chamado[]>([]);
  const [apiMessage, setApiMessage] = useState("");

  const [abaAtiva, setAbaAtiva] = useState<Aba>("abertos");

  const [paginaAbertos, setPaginaAbertos] = useState(1);
  const [paginaAndamento, setPaginaAndamento] = useState(1);
  const [paginaConcluidos, setPaginaConcluidos] = useState(1);
  const [paginaCancelados, setPaginaCancelados] = useState(1);

  const [carregando, setCarregando] = useState(true);
  const [iniciandoId, setIniciandoId] = useState<number | null>(null);
  const [concluindoId, setConcluindoId] = useState<number | null>(null);
  const [cancelandoId, setCancelandoId] = useState<number | null>(null);
  const [mensagemAcao, setMensagemAcao] = useState("");

  const atualizarListaChamados = async () => {
    const resposta = await fetch(
      "http://localhost:3000/api/chamados",
      { credentials: "include" }
    );

    if (!resposta.ok) {
      throw new Error("Não foi possível atualizar a lista de chamados.");
    }

    const dados: Chamado[] = await resposta.json();

    setChamados(dados);
  };


  useEffect(() => {
    let ativo = true;
    let atualizando = false;
    let intervalo: number;

    async function atualizarChamados() {
      if (atualizando) return;

      atualizando = true;

      try {
        const resposta = await fetch(
          "http://localhost:3000/api/chamados",
          { credentials: "include" }
        );

        if (!resposta.ok) {
          throw new Error("Não foi possível atualizar os chamados.");
        }

        const dados: Chamado[] = await resposta.json();

        if (!ativo) return;

        setChamados(dados);
        setApiStatus("online");
        setApiMessage("");
      } catch (error) {
        if (!ativo) return;

        console.error("Erro na atualização automática:", error);

        setApiStatus("offline");
        setApiMessage(
          error instanceof Error
            ? error.message
            : "Erro ao atualizar os chamados."
        );
      } finally {
        atualizando = false;
      }
    }

    async function carregarDados() {
      try {
        // Primeiro, verifica se existe uma sessão autenticada.
        const respostaUsuario = await fetch(
          "http://localhost:3000/api/usuario",
          { credentials: "include" }
        );

        // Sem sessão: direciona para o login Microsoft.
        if (respostaUsuario.status === 401) {
          window.location.href = "http://localhost:3000/auth/login";
          return;
        }

        if (!respostaUsuario.ok) {
          throw new Error("Não foi possível identificar o usuário.");
        }

        const dadosUsuario: Usuario = await respostaUsuario.json();

        if (!ativo) return;

        setUsuario(dadosUsuario);

        // Somente depois de autenticar, carrega os chamados.
        const health = await fetch(
          "http://localhost:3000/api/health",
          { credentials: "include" }
        );

        if (!health.ok) {
          throw new Error("API indisponível.");
        }

        const resposta = await fetch(
          "http://localhost:3000/api/chamados",
          { credentials: "include" }
        );

        if (resposta.status === 401) {
          window.location.href = "http://localhost:3000/auth/login";
          return;
        }

        if (!resposta.ok) {
          throw new Error("Não foi possível carregar os chamados.");
        }

        const dados: Chamado[] = await resposta.json();

        if (!ativo) return;

        setChamados(dados);
        setApiMessage("");
        setApiStatus("online");

      } catch (error) {
        if (!ativo) return;

        console.error("Erro ao carregar o sistema:", error);

        setApiStatus("offline");
        setApiMessage(
          error instanceof Error
            ? error.message
            : "Não foi possível conectar ao servidor."
        );

      } finally {
        if (ativo) {
          setCarregando(false);
        }
      }
    }

    carregarDados();

    intervalo = window.setInterval(() => {
      atualizarChamados();
    }, 5000);

    return () => {
      ativo = false;
      window.clearInterval(intervalo);
    };
  }, []);


  // CHAMADOS EM ABERTO
  const abertos = useMemo(() => {
    return chamados
      .filter(chamado => chamado.status === "PENDENTE")
      .sort(
        (a, b) =>
          converterData(b.horaInicio) - converterData(a.horaInicio)
      );
  }, [chamados]);

  // CHAMADOS EM ANDAMENTO
  const andamentoLista = useMemo(() => {
    return chamados
      .filter(chamado => chamado.status === "EM ANDAMENTO")
      .sort(
        (a, b) =>
          converterData(b.horaInicio) - converterData(a.horaInicio)
      );
  }, [chamados]);

  // CHAMADOS CONCLUÍDOS
  const concluidosLista = useMemo(() => {
    return chamados
      .filter(chamado => chamado.status === "CONCLUIDO")
      .sort(
        (a, b) =>
          converterData(b.horaConclusao || b.horaInicio) -
          converterData(a.horaConclusao || a.horaInicio)
      );
  }, [chamados]);

  // CHAMADOS CANCELADOS
  const canceladosLista = useMemo(() => {
    return chamados
      .filter(chamado => chamado.status === "CANCELADO")
      .sort(
        (a, b) =>
          converterData(b.horaInicio) - converterData(a.horaInicio)
      );
  }, [chamados]);

  // INDICADORES
  const pendentes = chamados.filter(
    chamado => chamado.status === "PENDENTE"
  ).length;

  const andamento = chamados.filter(
    chamado => chamado.status === "EM ANDAMENTO"
  ).length;

  const concluidos = chamados.filter(
    chamado => chamado.status === "CONCLUIDO"
  ).length;

  const total = pendentes + andamento + concluidos;

  // LISTA E PAGINAÇÃO DA ABA ATIVA
  const listaAtual =
    abaAtiva === "abertos"
      ? abertos
      : abaAtiva === "andamento"
        ? andamentoLista
        : abaAtiva === "concluidos"
          ? concluidosLista
          : canceladosLista;

  const paginaAtual =
    abaAtiva === "abertos"
      ? paginaAbertos
      : abaAtiva === "andamento"
        ? paginaAndamento
        : abaAtiva === "concluidos"
          ? paginaConcluidos
          : paginaCancelados;

  const totalPaginas = Math.max(
    1,
    Math.ceil(listaAtual.length / ITENS_POR_PAGINA)
  );

  const chamadosVisiveis = listaAtual.slice(
    (paginaAtual - 1) * ITENS_POR_PAGINA,
    paginaAtual * ITENS_POR_PAGINA
  );

  function mudarPagina(novaPagina: number) {
    if (abaAtiva === "abertos") {
      setPaginaAbertos(novaPagina);
    } else if (abaAtiva === "andamento") {
      setPaginaAndamento(novaPagina);
    } else if (abaAtiva === "concluidos") {
      setPaginaConcluidos(novaPagina);
    } else {
      setPaginaCancelados(novaPagina);
    }
  }



  const podeGerenciar =
    usuario?.perfil === "ADMIN" ||
    usuario?.perfil === "OPERADOR";

  async function iniciarAtendimento(id: number) {
    if (iniciandoId !== null) return;

    const confirmar = window.confirm(
      `Deseja iniciar o atendimento do chamado #${id}?`
    );

    if (!confirmar) return;

    setIniciandoId(id);
    setMensagemAcao("");

    try {
      const resposta = await fetch(
        `http://localhost:3000/api/chamados/${id}/iniciar`,
        {
          method: "PATCH",
          credentials: "include",
          headers: {
            "Content-Type": "application/json"
          }
        }
      );

      const dados = await resposta.json();

      if (!resposta.ok) {
        throw new Error(
          dados.detalhes || dados.mensagem || "Não foi possível iniciar o atendimento."
        );
      }

      setMensagemAcao(
        `Atendimento do chamado #${id} iniciado com sucesso.`
      );

      // Atualizar os chamados com os dados reais do Excel
      await atualizarListaChamados();

    } catch (error) {
      console.error("Erro ao iniciar atendimento:", error);

      setMensagemAcao(
        error instanceof Error
          ? error.message
          : "Erro inesperado ao iniciar atendimento."
      );

    } finally {
      setIniciandoId(null);
    }
  }

  async function concluirAtendimento(id: number) {
    if (iniciandoId !== null || concluindoId !== null) return;

    const confirmar = window.confirm(
      `Deseja realmente concluir o chamado #${id}?`
    );

    if (!confirmar) return;

    setConcluindoId(id);
    setMensagemAcao("");

    try {
      const resposta = await fetch(
        `http://localhost:3000/api/chamados/${id}/concluir`,
        {
          method: "PATCH",
          credentials: "include",
          headers: {
            "Content-Type": "application/json"
          }
        }
      );

      const dados = await resposta.json();

      if (!resposta.ok) {
        throw new Error(
          dados.detalhes ||
          dados.mensagem ||
          "Não foi possível concluir o chamado."
        );
      }

      setMensagemAcao(
        `Chamado #${id} concluído com sucesso.`
      );

      await atualizarListaChamados();

    } catch (error) {
      console.error("Erro ao concluir chamado:", error);

      setMensagemAcao(
        error instanceof Error
          ? error.message
          : "Erro inesperado ao concluir chamado."
      );

    } finally {
      setConcluindoId(null);
    }
  }

  async function cancelarAtendimento(id: number) {
    if (
      iniciandoId !== null ||
      concluindoId !== null ||
      cancelandoId !== null
    ) return;

    const confirmar = window.confirm(
      `Deseja realmente cancelar o chamado #${id}?`
    );

    if (!confirmar) return;

    setCancelandoId(id);
    setMensagemAcao("");

    try {
      const resposta = await fetch(
        `http://localhost:3000/api/chamados/${id}/cancelar`,
        {
          method: "PATCH",
          credentials: "include",
          headers: {
            "Content-Type": "application/json"
          }
        }
      );

      const dados = await resposta.json();

      if (!resposta.ok) {
        throw new Error(
          dados.detalhes ||
          dados.mensagem ||
          "Não foi possível cancelar o chamado."
        );
      }

      setMensagemAcao(
        `Chamado #${id} cancelado com sucesso.`
      );

      await atualizarListaChamados();

    } catch (error) {
      console.error("Erro ao cancelar chamado:", error);

      setMensagemAcao(
        error instanceof Error
          ? error.message
          : "Erro inesperado ao cancelar chamado."
      );

    } finally {
      setCancelandoId(null);
    }
  }

  function classeStatus(status: Chamado["status"]) {
    return `status-${status.toLowerCase().replaceAll(" ", "-")}`;
  }

  if (carregando) {
    return (
      <div style={{ padding: 40, textAlign: "center" }}>
        Verificando autenticação...
      </div>
    );
  }

  return (
    <div className="app">
      <aside className="sidebar">
        <div className="brand">
          <div className="brand-mark">ABG</div>
          <div>
            <strong>ABRAMIDES</strong>
            <span>GONÇALVES</span>
          </div>
        </div>

        <div className="menu-label">MENU PRINCIPAL</div>

        <nav>
          <a className="menu-item active" href="#">
            <span>▦</span> Dashboard
          </a>

          <a className="menu-item" href="#">
            <span>▤</span> Chamados
          </a>

          <a className="menu-item" href="#">
            <span>＋</span> Novo chamado
          </a>

          <a className="menu-item" href="#">
            <span>⚙</span> Configurações
          </a>
        </nav>

        <div className="sidebar-footer">
          Sistema interno de TI
          <span>ABG Chamados · v1.0</span>
        </div>
      </aside>

      <main className="main-content">
        <header className="topbar">
          <span>Painel de gerenciamento</span>

          <div className="user-profile">
            <div className="avatar">
              {usuario?.nome?.charAt(0).toUpperCase() || "U"}
            </div>

            <div>
              <strong>{usuario?.nome || "Carregando..."}</strong>

              <span>
                {usuario?.perfil === "ADMIN"
                  ? "Administrador"
                  : usuario?.perfil === "OPERADOR"
                    ? "Operador"
                    : usuario?.perfil === "CONSULTA"
                      ? "Consulta"
                      : "Usuário"}
              </span>
            </div>
          </div>
        </header>

        <section className="content">
          <div className="page-heading">
            <div>
              <p className="eyebrow">CENTRAL DE ATENDIMENTO</p>

              <h1>Dashboard</h1>

              <p className="subtitle">
                Acompanhe e gerencie as solicitações de TI.
              </p>
            </div>

            <div
              className={`connection ${apiStatus === "online"
                ? "connected"
                : apiStatus === "offline"
                  ? "disconnected"
                  : ""
                }`}
            >
              <span className="connection-dot"></span>
              API {apiStatus}
            </div>
          </div>

          <div className="welcome-card">
            <div>
              <p>ABRAMIDES GONÇALVES</p>

              <h2>Bem-vindo ao ABG Chamados</h2>

              <span>
                Sua central de gerenciamento de solicitações de TI.
              </span>
            </div>

            <div className="welcome-symbol">ABG</div>
          </div>

          <section className="stats">
            <article className="stat-card">
              <span>Total de chamados</span>
              <strong>{total}</strong>
              <small>Sem contar os cancelados</small>
            </article>

            <article className="stat-card">
              <span>Pendentes</span>
              <strong>{pendentes}</strong>
              <small>Aguardando atendimento</small>
            </article>

            <article className="stat-card">
              <span>Em andamento</span>
              <strong>{andamento}</strong>
              <small>Em atendimento</small>
            </article>

            <article className="stat-card">
              <span>Concluídos</span>
              <strong>{concluidos}</strong>
              <small>Solicitações finalizadas</small>
            </article>
          </section>

          <section className="tickets-section">
            <div className="section-heading">
              <div>
                <h2>Central de chamados</h2>
                <p>Consulte e acompanhe as solicitações.</p>
              </div>
            </div>

            {/* ABAS */}
            <div className="ticket-tabs">
              <button
                type="button"
                className={abaAtiva === "abertos" ? "tab active" : "tab"}
                onClick={() => setAbaAtiva("abertos")}
              >
                Em aberto ({abertos.length})
              </button>

              <button
                type="button"
                className={abaAtiva === "andamento" ? "tab active" : "tab"}
                onClick={() => setAbaAtiva("andamento")}
              >
                Em andamento ({andamentoLista.length})
              </button>

              <button
                type="button"
                className={abaAtiva === "concluidos" ? "tab active" : "tab"}
                onClick={() => setAbaAtiva("concluidos")}
              >
                Concluídos ({concluidosLista.length})
              </button>

              <button
                type="button"
                className={abaAtiva === "cancelados" ? "tab active" : "tab"}
                onClick={() => setAbaAtiva("cancelados")}
              >
                Cancelados ({canceladosLista.length})
              </button>
            </div>
            {mensagemAcao && (
              <div className="action-message">
                {mensagemAcao}
              </div>
            )}

            {/* CARREGAMENTO */}
            {carregando ? (
              <div className="empty-state">
                <strong>Carregando chamados...</strong>
              </div>
            ) : chamadosVisiveis.length === 0 ? (
              <div className="empty-state">
                <div className="empty-icon">▤</div>

                <strong>Nenhum chamado encontrado</strong>

                <p>
                  {apiMessage ||
                    "Não existem chamados nesta categoria."}
                </p>
              </div>
            ) : (
              <>
                {/* TABELA */}
                <div className="table-wrapper">
                  <table className="tickets-table">
                    <thead>
                      <tr>
                        <th>Chamado</th>
                        <th>Colaborador</th>
                        <th>Setor</th>
                        <th>Tipo</th>
                        <th>Descrição</th>
                        <th>Abertura</th>
                        <th>Status</th>
                        <th>Técnico</th>
                        <th>Ações</th>
                      </tr>
                    </thead>

                    <tbody>
                      {chamadosVisiveis.map(chamado => (
                        <tr key={chamado.id}>
                          <td className="ticket-id">
                            <strong>#{chamado.id}</strong>
                          </td>

                          <td className="ticket-employee">
                            <strong>{chamado.nome}</strong>
                            <small>{chamado.email}</small>
                          </td>

                          <td>{chamado.setor}</td>

                          <td>{chamado.para}</td>

                          <td className="ticket-description">
                            <span title={chamado.problema}>
                              {chamado.problema}
                            </span>
                          </td>

                          <td className="ticket-date">
                            {chamado.horaInicio}
                          </td>

                          <td>
                            <span
                              className={`status ${classeStatus(chamado.status)}`}
                            >
                              {chamado.status}
                            </span>
                          </td>

                          <td className="ticket-technician">
                            {chamado.responsavelAtendimento || "—"}
                          </td>

                          <td className="ticket-actions-cell">
                            <div className="ticket-actions">
                              {podeGerenciar && chamado.status === "PENDENTE" && (
                                <button
                                  type="button"
                                  className="action-button action-start"
                                  disabled={iniciandoId !== null}
                                  onClick={() => iniciarAtendimento(chamado.id)}
                                >
                                  {iniciandoId === chamado.id
                                    ? "Iniciando..."
                                    : "Iniciar atendimento"}
                                </button>
                              )}

                              {podeGerenciar &&
                                (chamado.status === "PENDENTE" ||
                                  chamado.status === "EM ANDAMENTO") && (
                                  <button
                                    type="button"
                                    className="action-button action-complete"
                                    disabled={iniciandoId !== null || concluindoId !== null}
                                    onClick={() => concluirAtendimento(chamado.id)}
                                  >
                                    {concluindoId === chamado.id
                                      ? "Concluindo..."
                                      : "Concluir chamado"}
                                  </button>

                                )}
                              {podeGerenciar &&
                                (chamado.status === "PENDENTE" ||
                                  chamado.status === "EM ANDAMENTO") && (
                                  <button
                                    type="button"
                                    className="action-button action-cancel"
                                    disabled={
                                      iniciandoId !== null ||
                                      concluindoId !== null ||
                                      cancelandoId !== null
                                    }
                                    onClick={() => cancelarAtendimento(chamado.id)}
                                  >
                                    {cancelandoId === chamado.id
                                      ? "Cancelando..."
                                      : "Cancelar chamado"}
                                  </button>
                                )}

                              {!podeGerenciar && (
                                <small>Somente consulta</small>
                              )}
                            </div>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>

                {/* PAGINAÇÃO INDEPENDENTE */}
                <div className="pagination">
                  <span>
                    Página {paginaAtual} de {totalPaginas} ·{" "}
                    {listaAtual.length} chamados
                  </span>

                  <div>
                    <button
                      type="button"
                      disabled={paginaAtual === 1}
                      onClick={() => mudarPagina(paginaAtual - 1)}
                    >
                      Anterior
                    </button>

                    <button
                      type="button"
                      disabled={paginaAtual >= totalPaginas}
                      onClick={() => mudarPagina(paginaAtual + 1)}
                    >
                      Próxima
                    </button>
                  </div>
                </div>
              </>
            )}
          </section>

          <footer className="footer">
            ABG Chamados · Desenvolvido para uso interno da equipe de TI.
          </footer>
        </section>
      </main>
    </div>
  );
}

export default App;
