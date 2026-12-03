
import { Client } from "@microsoft/microsoft-graph-client";
import { ConfidentialClientApplication } from "@azure/msal-node";

const msalConfig = {
  auth: {
    clientId: process.env.CLIENT_ID!,
    authority: `https://login.microsoftonline.com/${process.env.TENANT_ID}`,
    clientSecret: process.env.CLIENT_SECRET!,
  },
};

const msalClient = new ConfidentialClientApplication(msalConfig);

export async function conectarGraph() {
  const resultado = await msalClient.acquireTokenByClientCredential({
    scopes: ["https://graph.microsoft.com/.default"],
  });

  if (!resultado?.accessToken) {
    throw new Error("Não foi possível obter o token do Microsoft Graph.");
  }

  return Client.init({
    authProvider: (done) => {
      done(null, resultado.accessToken);
    },
  });
}
