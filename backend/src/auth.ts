
import "dotenv/config";
import { Router } from "express";
import { ConfidentialClientApplication } from "@azure/msal-node";

const router = Router();

export const msal = new ConfidentialClientApplication({
  auth: {
    clientId: process.env.CLIENT_ID!,
    authority: `https://login.microsoftonline.com/${process.env.TENANT_ID}`,
    clientSecret: process.env.CLIENT_SECRET!,
  },
});

// Permissões solicitadas ao Microsoft Graph
export const scopes = [
  "User.Read",
  "Files.Read",
  "Files.ReadWrite",
  "Sites.Read.All",
  "Sites.ReadWrite.All",
  "Mail.Send",
  "offline_access"
];

// Iniciar login Microsoft
router.get("/login", async (_req, res) => {
  try {
    const url = await msal.getAuthCodeUrl({
      scopes,
      redirectUri: process.env.REDIRECT_URI!,
    });

    res.redirect(url);
  } catch (error) {
    console.error("Erro ao iniciar login:", error);
    res.status(500).send("Não foi possível iniciar o login Microsoft.");
  }
});

// Retorno da autenticação Microsoft
router.get("/callback", async (req, res) => {
  try {
    const code = req.query.code;

    if (typeof code !== "string") {
      return res.status(400).send("Código de autenticação não recebido.");
    }

    const resultado = await msal.acquireTokenByCode({
      code,
      scopes,
      redirectUri: process.env.REDIRECT_URI!,
    });

    if (!resultado?.accessToken || !resultado.account) {
      return res.status(401).send("Não foi possível obter o token.");
    }

    console.log("Escopos recebidos no token:", resultado.scopes);
    console.log("Conta autenticada:", resultado.account.username);
    console.log("Tenant:", resultado.tenantId);
    console.log("Token recebido:", !!resultado.accessToken);

    const email = resultado.account.username?.toLowerCase();

    if (!email || !resultado.account.homeAccountId) {
      return res.status(401).send("Não foi possível identificar sua conta.");
    }

    const { usuariosPermitidos } = await import("./config/usuarios.js");

    const usuario = usuariosPermitidos.find(
      (u) => u.email.toLowerCase() === email && u.ativo
    );

    if (!usuario) {
      return res.status(403).send(
        "Seu usuário não está autorizado a acessar o ABG Chamados."
      );
    }

    req.session.usuario = {
      nome: usuario.nome,
      email: usuario.email,
      perfil: usuario.perfil
    };

    req.session.accessToken = resultado.accessToken;
    req.session.homeAccountId = resultado.account.homeAccountId;

    res.redirect("http://localhost:5173");

  } catch (error) {
    console.error("Erro no retorno Microsoft:", error);
    res.status(500).send("Falha na autenticação Microsoft.");
  }
});

export default router;
