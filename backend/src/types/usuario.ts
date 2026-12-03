
export type Perfil = "ADMIN" | "OPERADOR" | "CONSULTA";

export interface Usuario {
  nome: string;
  email: string;
  perfil: Perfil;
  ativo: boolean;
}
