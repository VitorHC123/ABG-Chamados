
export type Status =
  | "PENDENTE"
  | "EM ANDAMENTO"
  | "CONCLUIDO"
  | "CANCELADO";

export interface Chamado {
  id: number;
  horaInicio: string;
  horaConclusao: string | null;
  para: string;
  status: Status;
  nome: string;
  email: string;
  setor: string;
  responsavel: string;
  problema: string;
  anexo: string | null;
  responsavelAtendimento: string | null;
}
