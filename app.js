
// ===== Helpers =====
const byId = (id) => document.getElementById(id);

const formatBRL = (valor) =>
  (isNaN(valor) ? 0 : valor).toLocaleString("pt-BR", {
    style: "currency",
    currency: "BRL",
    minimumFractionDigits: 2
  });

/**
 * Tenta converter valores de "Data Carga" para Date,
 * lidando com string ISO, dd/mm/aaaa e serial Excel.
 */
function toDateSafe(value) {
  if (!value) return null;

  // Já é Date
  if (Object.prototype.toString.call(value) === "[object Date]") return value;

  // Número: pode ser serial Excel
  if (typeof value === "number") {
    // Excel serial date (base 1900), compensando bug do Excel (1900 leap)
    const excelEpoch = new Date(Date.UTC(1899, 11, 30));
    const ms = value * 86400000; // dias -> ms
    return new Date(excelEpoch.getTime() + ms);
  }

  // String ISO (2024-01-20) ou 2024/01/20
  if (/^\d{4}[-/]\d{2}[-/]\d{2}$/.test(value)) {
    return new Date(value);
  }

  // String pt-BR dd/mm/aaaa
  if (/^\d{2}\/\d{2}\/\d{4}$/.test(value)) {
    const [d, m, a] = value.split("/").map(Number);
    return new Date(a, m - 1, d);
  }

  // Fallback
  const tryDate = new Date(value);
  return isNaN(tryDate) ? null : tryDate;
}

// ===== Estado =====
let dadosGlobais = [];
let dadosFiltrados = [];

// ===== Tema Plotly (dark/clear) =====
function getPlotLayout(base = {}) {
  const dark = document.body.classList.contains("dark");
  const textColor = dark ? "#f1f1f1" : "#1f2937";
  const gridColor = dark ? "#444" : "#e2e8f0";
  return {
    paper_bgcolor: "rgba(0,0,0,0)",
    plot_bgcolor: "rgba(0,0,0,0)",
    font: { color: textColor },
    xaxis: { gridcolor: gridColor, zerolinecolor: gridColor },
    yaxis: { gridcolor: gridColor, zerolinecolor: gridColor },
    margin: { t: 10, r: 10, b: 40, l: 50 },
    ...base
  };
}

// ===== Inicialização =====
document.addEventListener("DOMContentLoaded", () => {
  // ---- Toggle de tema (compatível com botão OU checkbox) ----
  const toggleCtrl = byId("toggleTheme");
  const savedTheme = localStorage.getItem("theme");
  const isDarkSaved = savedTheme === "dark";

  // Aplica tema salvo
  document.body.classList.toggle("dark", isDarkSaved);

  // Sincroniza controle visual (botão -> texto | checkbox -> checked)
  syncThemeToggleUI(toggleCtrl);

  if (toggleCtrl) {
    const isCheckbox = toggleCtrl.tagName === "INPUT" && toggleCtrl.type === "checkbox";

    if (isCheckbox) {
      // Switch iOS (checkbox)
      toggleCtrl.checked = document.body.classList.contains("dark");
      toggleCtrl.addEventListener("change", () => {
        setDark(toggleCtrl.checked);
      });
    } else {
      // Botão com texto 🌙/☀️ (modelo antigo)
      toggleCtrl.addEventListener("click", () => {
        setDark(!document.body.classList.contains("dark"));
      });
    }
  }

  // Upload planilha
  byId("upload").addEventListener("change", onUpload);
  // Filtro
  byId("btnAplicarFiltro").addEventListener("click", aplicarFiltro);
});

// Helpers de tema
function setDark(enable) {
  document.body.classList.toggle("dark", enable);
  localStorage.setItem("theme", enable ? "dark" : "light");
  syncThemeToggleUI(byId("toggleTheme"));
  // Redesenha gráficos no novo tema
  atualizarGraficos();
}

function syncThemeToggleUI(ctrl) {
  if (!ctrl) return;
  const dark = document.body.classList.contains("dark");
  if (ctrl.tagName === "INPUT" && ctrl.type === "checkbox") {
    // switch iOS
    ctrl.checked = dark;
  } else {
    // botão de texto
    ctrl.textContent = dark ? "☀️ Modo Claro" : "🌙 Modo Escuro";
  }
}

// ===== Leitura de arquivo XLSX =====
function onUpload(e) {
  const file = e.target.files[0];
  if (!file) return;

  const reader = new FileReader();
  reader.onload = (evt) => {
    const data = new Uint8Array(evt.target.result);
    const workbook = XLSX.read(data, { type: "array" });

    const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
    const jsonData = XLSX.utils.sheet_to_json(firstSheet, { raw: true });

    dadosGlobais = jsonData;
    dadosFiltrados = jsonData;

    atualizarResumo();
    atualizarGraficos();
    byId("detalhes").innerHTML = "<em>Clique em uma transportadora para ver os detalhes aqui.</em>";
  };

  reader.readAsArrayBuffer(file);
}

// ===== Filtro por data =====
function aplicarFiltro() {
  const inicio = byId("dataInicio").value;
  const fim = byId("dataFim").value;

  if (!inicio || !fim) {
    dadosFiltrados = dadosGlobais;
  } else {
    const dataInicio = new Date(inicio);
    const dataFim = new Date(fim);
    // normaliza fim para fim do dia
    dataFim.setHours(23, 59, 59, 999);

    dadosFiltrados = dadosGlobais.filter((r) => {
      const d = toDateSafe(r["Data Carga"]);
      return d && d >= dataInicio && d <= dataFim;
    });
  }

  atualizarResumo();
  atualizarGraficos();
  byId("detalhes").innerHTML = "<em>Clique em uma transportadora para ver os detalhes aqui.</em>";
}

// ===== Resumo =====
function atualizarResumo() {
  const total = dadosFiltrados.reduce((acc, r) => acc + (parseFloat(r["Valor"]) || 0), 0);
  const qtdCTes = dadosFiltrados.length;
  const transportadores = new Set(dadosFiltrados.map((r) => r["Transportador"])).size;

  byId("resumoValor").textContent = formatBRL(total);
  byId("resumoCTes").textContent = `${qtdCTes}`;
  byId("resumoTransportadores").textContent = `${transportadores}`;
}

// ===== Gráficos =====
function atualizarGraficos() {
  // --- Gráfico 1: Situação
  const situacoes = {};
  dadosFiltrados.forEach((row) => {
    const s = row["Situação"];
    if (s) situacoes[s] = (situacoes[s] || 0) + 1;
  });

  const situacaoTrace = {
    x: Object.keys(situacoes),
    y: Object.values(situacoes),
    type: "bar",
    marker: { color: "#4A90E2" }
  };
  Plotly.newPlot("graficoSituacao", [situacaoTrace], getPlotLayout());

  // --- Gráfico 2: Valor por Transportador
  const valores = {};
  dadosFiltrados.forEach((row) => {
    const t = row["Transportador"];
    const v = parseFloat(row["Valor"]);
    if (t && !isNaN(v)) valores[t] = (valores[t] || 0) + v;
  });

  const valorTotal = Object.values(valores).reduce((a, b) => a + b, 0);
  const percentuais = Object.keys(valores).map((t) =>
    valorTotal > 0 ? ((valores[t] / valorTotal) * 100).toFixed(1) : "0.0"
  );

  const valorTrace = {
    x: Object.keys(valores),
    y: Object.values(valores),
    type: "bar",
    text: percentuais.map((p) => `${p}%`),
    textposition: "auto",
    marker: { color: "#FFA500" }
  };
  Plotly.newPlot("graficoValor", [valorTrace], getPlotLayout());

  // Clique no gráfico de valor por transportador
  const graficoValorEl = byId("graficoValor");
  graficoValorEl.on("plotly_click", (data) => {
    const transportador = data.points?.[0]?.x;
    if (transportador) mostrarDetalhes(transportador);
  });
}

// ===== Detalhes da transportadora =====
function mostrarDetalhes(transportador) {
  const filtrados = dadosFiltrados.filter((r) => r["Transportador"] === transportador);
  const valorTotal = filtrados.reduce((acc, r) => acc + (parseFloat(r["Valor"]) || 0), 0);
  const qtdCTes = filtrados.length;

  // Situações
  const situacoes = {};
  filtrados.forEach((r) => {
    const s = r["Situação"];
    if (s) situacoes[s] = (situacoes[s] || 0) + 1;
  });

  // Percentual no total geral filtrado
  const valorTotalGeral = dadosFiltrados.reduce((acc, r) => acc + (parseFloat(r["Valor"]) || 0), 0);
  const percentual = valorTotalGeral > 0 ? ((valorTotal / valorTotalGeral) * 100).toFixed(1) : "0.0";

  // Atualiza resumo (KPI) para a seleção
  byId("resumoValor").textContent = formatBRL(valorTotal);
  byId("resumoCTes").textContent = `${qtdCTes}`;
  byId("resumoTransportadores").textContent = "1";

  // Monta HTML de detalhes
  let html = `<h3>${transportador}</h3>`;
  html += `<p><strong>Valor Total:</strong> ${formatBRL(valorTotal)}</p>`;
  html += `<p><strong>Participação no Total:</strong> ${percentual}%</p>`;
  html += `<p><strong>Quantidade de CT-es:</strong> ${qtdCTes}</p>`;
  html += `<p><strong>Situações:</strong></p><ul>`;
  for (const [sit, qtd] of Object.entries(situacoes)) {
    html += `<li>${sit}: ${qtd}</li>`;
  }
  html += `</ul>`;

  byId("detalhes").innerHTML = html;
}
