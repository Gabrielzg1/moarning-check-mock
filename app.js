const contextOutput = document.getElementById("contextOutput");
const tokenOutput = document.getElementById("tokenOutput");
const tableBody = document.getElementById("tableBody");
const cardBody = document.getElementById("cardBody");
const sdkStatusBadge = document.getElementById("sdkStatusBadge");
const summaryBadge = document.getElementById("summaryBadge");

let teamsReady = false;
let cachedContext = null;

const morningChecks = [
  {
    servidor: "server 1",
    status: "OK",
    servico: "API Gateway",
    latencia: "42 ms",
    ultimaVerificacao: "09:02",
  },
  {
    servidor: "server 2",
    status: "NOK",
    servico: "Banco de Dados",
    latencia: "timeout",
    ultimaVerificacao: "09:02",
  },
];

function pretty(value) {
  return JSON.stringify(value, null, 2);
}

function setStatus(text, ok = false) {
  sdkStatusBadge.textContent = text;
  sdkStatusBadge.className = `text-xs px-2 py-1 rounded-full ${ok ? "bg-emerald-100 text-emerald-700" : "bg-amber-100 text-amber-700"}`;
}

function getStatusBadge(status) {
  const isOk = status === "OK";
  const color = isOk
    ? "bg-emerald-100 text-emerald-700 border-emerald-200"
    : "bg-rose-100 text-rose-700 border-rose-200";

  return `<span class="inline-flex items-center rounded-full border px-2.5 py-1 text-xs font-semibold ${color}">${status}</span>`;
}

async function initializeTeamsContext() {
  try {
    if (!window.microsoftTeams || !window.microsoftTeams.app) {
      throw new Error("Teams SDK não encontrado no browser.");
    }

    await window.microsoftTeams.app.initialize();
    teamsReady = true;
    setStatus("SDK inicializado", true);

    cachedContext = await window.microsoftTeams.app.getContext();
    contextOutput.textContent = pretty({
      source: "teams",
      context: cachedContext,
    });
  } catch (error) {
    teamsReady = false;
    setStatus("Fallback local (fora do Teams)", false);

    cachedContext = {
      app: {
        locale: "pt-BR",
        theme: "default",
      },
      page: {
        id: "morning-check-tab-local",
        subPageId: "demo",
      },
      user: {
        id: "local-user-001",
        displayName: "Gabriel (Demo Local)",
      },
      team: {
        groupId: "team-demo-123",
        displayName: "Time Produto X",
      },
    };

    contextOutput.textContent = pretty({
      source: "fallback",
      reason: String(error?.message || error),
      context: cachedContext,
    });
  }
}

async function getTeamsToken() {
  if (!cachedContext) {
    await initializeTeamsContext();
  }

  try {
    if (!teamsReady) {
      throw new Error("Não está rodando dentro do Microsoft Teams.");
    }

    const token = await window.microsoftTeams.authentication.getAuthToken();

    tokenOutput.textContent = pretty({
      source: "teams-authentication.getAuthToken",
      token,
    });
  } catch (error) {
    const fakeToken = "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.mock-morning-check-token.signature";

    tokenOutput.textContent = pretty({
      source: "fallback",
      reason: String(error?.message || error),
      token: fakeToken,
      note: "Token fictício apenas para mock visual em ambiente local.",
    });
  }
}

function loadMockData() {
  tableBody.innerHTML = "";

  for (const check of morningChecks) {
    const row = document.createElement("tr");
    row.className = "hover:bg-slate-50 transition-colors";
    row.innerHTML = `
      <td class="py-3 px-3 font-semibold text-slate-800">${check.servidor}</td>
      <td class="py-3 px-3">${getStatusBadge(check.status)}</td>
      <td class="py-3 px-3 text-slate-700">${check.servico}</td>
      <td class="py-3 px-3 text-slate-700">${check.latencia}</td>
      <td class="py-3 px-3 text-slate-500">${check.ultimaVerificacao}</td>
    `;
    tableBody.appendChild(row);

    const card = document.createElement("article");
    card.className = "lg:hidden p-4 rounded-xl border border-slate-200 bg-slate-50 shadow-sm";
    card.innerHTML = `
      <div class="flex items-center justify-between mb-2">
        <h3 class="font-semibold text-slate-800">${check.servidor}</h3>
        ${getStatusBadge(check.status)}
      </div>
      <div class="text-slate-700 text-sm">
        <div><strong>Serviço:</strong> ${check.servico}</div>
        <div><strong>Latência:</strong> ${check.latencia}</div>
        <div><strong>Última verificação:</strong> ${check.ultimaVerificacao}</div>
      </div>
    `;
    cardBody.appendChild(card);
  }

  const okCount = morningChecks.filter((item) => item.status === "OK").length;
  const nokCount = morningChecks.filter((item) => item.status === "NOK").length;

  summaryBadge.textContent = `${okCount} OK · ${nokCount} NOK`;
  summaryBadge.className = "text-xs px-2 py-1 rounded-full bg-violet-100 text-violet-700";
}

window.addEventListener("DOMContentLoaded", async () => {
  await initializeTeamsContext();
  await getTeamsToken();
  loadMockData();
});
