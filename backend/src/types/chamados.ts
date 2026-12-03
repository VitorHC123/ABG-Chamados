
import { Chamado } from "./chamado.js";

export const chamados: Chamado[] = [
  {
    id: 180,
    horaInicio: "27/11/2026 09:00",
    horaConclusao: null,
    para: "Helpdesk",
    status: "PENDENTE",
    nome: "Usuário de teste",
    email: "teste@exemplo.com",
    setor: "Administrativo",
    responsavel: "Equipe de TI",
    problema: "Exemplo de solicitação para testar o sistema.",
    anexo: null,
    responsavelAtendimento: null
  },
  {
    id: 181,
    horaInicio: "27/11/2026 10:30",
    horaConclusao: null,
    para: "CPJ",
    status: "EM ANDAMENTO",
    nome: "Colaborador de teste",
    email: "colaborador@exemplo.com",
    setor: "Cível",
    responsavel: "Equipe de TI",
    problema: "Exemplo de chamado em atendimento.",
    anexo: null,
    responsavelAtendimento: null
  }
];
