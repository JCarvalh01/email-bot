import fs from "fs";
import XLSX from "xlsx";
import { Resend } from "resend";

// TROQUE PELA SUA NOVA API KEY
const RESEND_API_KEY = "re_bFQ8yhfD_3ofHTNjG2q3fhKePHxQuo8PQ";

const REMETENTE = "MVP Automação Fiscal <contato@mvp-automacao.com>";
const ASSUNTO = "Você ainda emite nota manualmente?";
const LINK_SITE_BASE = "https://mvp-automacao.com/oferta";

const ARQUIVO_XLSX = "leads.xlsx";
const ARQUIVO_CONTROLE = "controle-envio.json";

const LIMITE_POR_DIA = 200;
const TAMANHO_LOTE = 5;
const PAUSA_ENTRE_LOTES_MS = 15000;

const resend = new Resend(RESEND_API_KEY);

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function hojeISO() {
  return new Date().toISOString().slice(0, 10);
}

function carregarControle() {
  const hoje = hojeISO();

  if (!fs.existsSync(ARQUIVO_CONTROLE)) {
    const controleInicial = {
      data: hoje,
      enviadosHoje: 0,
      enviados: []
    };

    salvarControle(controleInicial);
    return controleInicial;
  }

  let controle;

  try {
    controle = JSON.parse(fs.readFileSync(ARQUIVO_CONTROLE, "utf-8"));
  } catch (erro) {
    console.error("Erro ao ler controle-envio.json. Verifique se o JSON está válido.");
    throw erro;
  }

  if (!controle || typeof controle !== "object") {
    controle = {};
  }

  if (!Array.isArray(controle.enviados)) {
    controle.enviados = [];
  }

  if (controle.data !== hoje) {
    controle.data = hoje;
    controle.enviadosHoje = 0;
    salvarControle(controle);
  }

  if (typeof controle.enviadosHoje !== "number" || Number.isNaN(controle.enviadosHoje)) {
    controle.enviadosHoje = 0;
    salvarControle(controle);
  }

  return controle;
}

function salvarControle(controle) {
  fs.writeFileSync(
    ARQUIVO_CONTROLE,
    JSON.stringify(controle, null, 2),
    "utf-8"
  );
}

function carregarLeads() {
  const workbook = XLSX.readFile(ARQUIVO_XLSX);
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  return XLSX.utils.sheet_to_json(sheet, { defval: "" });
}

function emailValido(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(email || "").trim());
}

function primeiroNome(nomeCompleto) {
  return String(nomeCompleto || "").trim().split(/\s+/)[0] || "";
}

function montarLinkRastreado(lead) {
  const params = new URLSearchParams({
    utm_source: "email",
    utm_medium: "outbound",
    utm_campaign: "mei_base",
    utm_content: "botao_email",
    lead_email: String(lead["Endereço de e-mail"] || "").trim(),
    lead_nome: String(lead["Nome Completo"] || "").trim()
  });

  return `${LINK_SITE_BASE}?${params.toString()}`;
}

function gerarEmail(nomeCompleto, email) {
  const nome = primeiroNome(nomeCompleto);
  const saudacao = nome ? `Olá, ${nome}.` : "Olá,";
  const linkRastreado = `${LINK_SITE_BASE}?${new URLSearchParams({
    utm_source: "email",
    utm_medium: "outbound",
    utm_campaign: "mei_base",
    utm_content: "botao_email",
    lead_email: email,
    lead_nome: nomeCompleto
  }).toString()}`;

  return {
    html: `
      <div style="font-family: Arial, Helvetica, sans-serif; background:#f5f7fb; margin:0; padding:24px;">
        <div style="max-width:640px; margin:0 auto; background:#ffffff; border:1px solid #e5e7eb; border-radius:14px; padding:32px; color:#111827; line-height:1.6;">
          
          <div style="margin-bottom:24px;">
            <div style="font-size:12px; letter-spacing:.08em; text-transform:uppercase; color:#4f46e5; font-weight:700;">
              MVP Automação Fiscal
            </div>
            <h1 style="margin:10px 0 0 0; font-size:28px; line-height:1.2; color:#111827;">
              Você ainda emite nota manualmente?
            </h1>
          </div>

          <p style="margin:0 0 16px 0;">${saudacao}</p>

          <p style="margin:0 0 16px 0;">
            Muitos MEIs ainda perdem tempo emitindo NFS-e manualmente e repetindo o mesmo processo todos os meses.
          </p>

          <p style="margin:0 0 16px 0;">
            A plataforma foi criada para deixar essa rotina mais rápida, mais organizada e com menos retrabalho.
          </p>

          <div style="background:#f9fafb; border:1px solid #e5e7eb; border-radius:12px; padding:18px 20px; margin:20px 0;">
            <div style="font-weight:700; margin-bottom:10px;">O que você consegue fazer:</div>
            <ul style="padding-left:20px; margin:0;">
              <li>Emitir NFS-e com mais agilidade</li>
              <li>Ter PDF e XML organizados em um só lugar</li>
              <li>Reduzir retrabalho operacional no dia a dia</li>
            </ul>
          </div>

          <p style="margin:0 0 16px 0;">
            Dependendo do plano, você ainda pode contar com suporte especializado e até opção com contador.
          </p>

          <p style="margin:24px 0 16px 0;">
            <a
              href="${linkRastreado}"
              style="
                display:inline-block;
                padding:14px 22px;
                background:#4f46e5;
                color:#ffffff;
                text-decoration:none;
                border-radius:10px;
                font-weight:700;
                font-size:15px;
              "
            >
              Criar conta e começar
            </a>
          </p>

          <p style="margin:0 0 8px 0; font-size:14px; color:#6b7280;">
            Caso prefira, acesse diretamente:
          </p>

          <p style="margin:0; font-size:13px; word-break:break-all;">
            <a href="${linkRastreado}" style="color:#4f46e5; text-decoration:none;">
              ${linkRastreado}
            </a>
          </p>

        </div>
      </div>
    `
  };
}

async function enviarEmail(lead) {
  const nome = String(lead["Nome Completo"] || "").trim();
  const email = String(lead["Endereço de e-mail"] || "").trim().toLowerCase();

  const { html } = gerarEmail(nome, email);

  return await resend.emails.send({
    from: REMETENTE,
    to: email,
    subject: ASSUNTO,
    html
  });
}

async function main() {
  try {
    const controle = carregarControle();
    const leads = carregarLeads();

    const leadsValidos = leads.filter((lead) =>
      emailValido(lead["Endereço de e-mail"])
    );

    const emailsUnicos = new Set();
    const leadsSemDuplicados = leadsValidos.filter((lead) => {
      const email = String(lead["Endereço de e-mail"] || "").trim().toLowerCase();

      if (!email || emailsUnicos.has(email)) {
        return false;
      }

      emailsUnicos.add(email);
      return true;
    });

    const pendentes = leadsSemDuplicados.filter(
      (lead) =>
        !controle.enviados.includes(
          String(lead["Endereço de e-mail"]).trim().toLowerCase()
        )
    );

    console.log(`Data do controle: ${controle.data}`);
    console.log(`Leads carregados: ${leads.length}`);
    console.log(`Leads válidos: ${leadsValidos.length}`);
    console.log(`Leads únicos: ${leadsSemDuplicados.length}`);
    console.log(`Pendentes: ${pendentes.length}`);
    console.log(`Enviados hoje: ${controle.enviadosHoje}/${LIMITE_POR_DIA}`);

    if (controle.enviadosHoje >= LIMITE_POR_DIA) {
      console.log("Limite diário já atingido.");
      return;
    }

    const filaHoje = pendentes.slice(
      0,
      LIMITE_POR_DIA - controle.enviadosHoje
    );

    console.log(`Fila de hoje: ${filaHoje.length}`);

    for (let i = 0; i < filaHoje.length; i += TAMANHO_LOTE) {
      const lote = filaHoje.slice(i, i + TAMANHO_LOTE);

      console.log(
        `Enviando lote ${Math.floor(i / TAMANHO_LOTE) + 1} com ${lote.length} email(s)...`
      );

      for (const lead of lote) {
        const emailAtual = String(lead["Endereço de e-mail"] || "")
          .trim()
          .toLowerCase();

        if (controle.enviados.includes(emailAtual)) {
          console.log(`IGNORADO: ${emailAtual} já consta no controle.`);
          continue;
        }

        try {
          const resposta = await enviarEmail(lead);

          console.log(
            `OK: ${lead["Nome Completo"]} - ${lead["Endereço de e-mail"]}`,
            resposta?.data?.id || ""
          );

          controle.enviados.push(emailAtual);
          controle.enviadosHoje += 1;
          salvarControle(controle);
        } catch (erro) {
          console.error(
            `ERRO: ${lead["Nome Completo"]} - ${lead["Endereço de e-mail"]}`,
            erro?.message || erro
          );
        }
      }

      if (i + TAMANHO_LOTE < filaHoje.length) {
        console.log(
          `Pausa de ${PAUSA_ENTRE_LOTES_MS / 1000}s antes do próximo lote...`
        );
        await sleep(PAUSA_ENTRE_LOTES_MS);
      }
    }

    console.log("Envio finalizado.");
    console.log(`Total enviado hoje: ${controle.enviadosHoje}`);
  } catch (erro) {
    console.error("Falha geral no bot:", erro?.message || erro);
  }
}

main();