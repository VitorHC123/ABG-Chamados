
import type { Request, Response, NextFunction } from "express";
import type { Perfil } from "../types/usuario.js";
import { msal, scopes } from "../auth.js";

export interface UsuarioAutenticado {
  nome: string;
  email: string;
  perfil: Perfil;
}

export async function exigirLogin(
  req: Request,
  res: Response,
  next: NextFunction
) {
  if (
    !req.session?.usuario ||
    !req.session.homeAccountId
  ) {
    return res.status(401).json({
      erro: "Sua sessão expirou. Faça login novamente."
    });
  }

  try {
    // Localiza a conta Microsoft no cache do MSAL
    const conta = await msal
      .getTokenCache()
      .getAccountByHomeId(req.session.homeAccountId);

    if (!conta) {
      return res.status(401).json({
        erro: "Não foi possível recuperar sua autenticação. Faça login novamente."
      });
    }

    // Tenta renovar o token sem solicitar novo login
    const resultado = await msal.acquireTokenSilent({
      account: conta,
      scopes
    });

    if (!resultado?.accessToken) {
      return res.status(401).json({
        erro: "Não foi possível renovar sua autenticação. Faça login novamente."
      });
    }

    // Atualiza o token armazenado na sessão
    req.session.accessToken = resultado.accessToken;

    next();

  } catch (error) {
    console.error("Erro ao renovar token Microsoft:", error);

    return res.status(401).json({
      erro: "Sua autenticação precisa ser renovada. Faça login novamente."
    });
  }
}

export function exigirPerfil(...perfis: Perfil[]) {
  return (req: Request, res: Response, next: NextFunction) => {
    const usuario = req.session?.usuario;

    if (!usuario || !perfis.includes(usuario.perfil)) {
      return res.status(403).json({
        erro: "Você não tem permissão para realizar esta ação."
      });
    }

    next();
  };
}
