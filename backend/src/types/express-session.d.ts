import "express-session";
import type { UsuarioAutenticado } from "../middlewares/autorizacao.js";

declare module "express-session" {
  interface SessionData {
    usuario?: UsuarioAutenticado;
    accessToken?: string;
    homeAccountId?: string;
  }
}
