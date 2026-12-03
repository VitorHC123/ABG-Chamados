
import { Usuario } from "../types/usuario.js";

export const usuariosPermitidos: Usuario[] = [
  {
    nome: "Administrador TI",
    email: "vcorreia@cabg.com.br",
    perfil: "ADMIN",
    ativo: true
  },
  {
    nome: "Operador TI",
    email: "lamorim@cabg.com.br",
    perfil: "OPERADOR",
    ativo: true
  },
  {
    nome: "Gestor 1",
    email: "pbernardo@cabg.com.br",
    perfil: "CONSULTA",
    ativo: true
  },
  {
    nome: "Gestor 2",
    email: "EMAIL_GESTOR_2",
    perfil: "CONSULTA",
    ativo: true
  },
  {
    nome: "Gestor 3",
    email: "EMAIL_GESTOR_3",
    perfil: "CONSULTA",
    ativo: true
  }
];
