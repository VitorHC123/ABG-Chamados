
import type { Chamado } from "../types/chamado.js";

function escaparHtml(texto: string): string {
  return texto
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}

export async function enviarEmailChamado(
  accessToken: string,
  chamado: Chamado
): Promise<void> {
  if (!chamado.email) {
    throw new Error("O chamado não possui e-mail do solicitante.");
  }

  const nome = escaparHtml(chamado.nome);
  const problema = escaparHtml(chamado.problema);
  const id = chamado.id;

  const assunto = `✅ CHAMADO CONCLUÍDO COM SUCESSO - #${id}`;

  const mensagem = `
    Informamos que seu chamado nº ${id} foi concluído pela equipe de TI.<br><br>
    O atendimento foi finalizado. Caso volte a apresentar dificuldades, entre em contato com nossa equipe.
  `;

  const conteudo = `
    <p>Prezado(a) ${nome},</p>
    <p>${mensagem}</p>
    <p><strong>Problema:</strong> ${problema}</p>
    <br>
    <p>
      Atenciosamente,<br>
      <strong>Suporte Helpdesk</strong><br>
      WhatsApp Business: (14) 2106-1575<br>
      Fixo: (14) 2106-1551
    </p>
  `;

  const resposta = await fetch(
    "https://graph.microsoft.com/v1.0/me/sendMail",
    {
      method: "POST",
      headers: {
        Authorization: `Bearer ${accessToken}`,
        "Content-Type": "application/json"
      },
      body: JSON.stringify({
        message: {
          subject: assunto,
          body: {
            contentType: "HTML",
            content: conteudo
          },
          toRecipients: [
            {
              emailAddress: {
                address: chamado.email
              }
            }
          ]
        },
        saveToSentItems: true
      })
    }
  );

  if (!resposta.ok) {
    const erro = await resposta.text();

    throw new Error(
      `Falha ao enviar e-mail: ${resposta.status} - ${erro}`
    );
  }
}
