// COOPANEST-PE — Painel do Fluxo SES — funções compartilhadas pelas duas páginas
const MODO_DEMO = typeof APPS_URL === "undefined" || !APPS_URL || APPS_URL.includes("COLE_AQUI");

// Leitura: GET ?payload= (como no acionamentos). Escrita: POST text/plain (sem preflight de CORS;
// evita o limite de tamanho de URL no registro em lote).
// Escritas e qualquer chamada com token vão por POST (o token não fica em URL/histórico).
function usaPost(req) {
  return !!req.token || ["registrarLote", "criarProcesso", "atualizarProcesso", "pedirCodigo", "entrar", "sair"].includes(req.action);
}
async function api(req) {
  if (MODO_DEMO) {
    if (typeof DEMO_API !== "function") throw new Error("Modo demonstração sem demo.js");
    return DEMO_API(req);
  }
  const r = usaPost(req)
    ? await fetch(APPS_URL, { method: "POST", headers: { "Content-Type": "text/plain;charset=utf-8" }, body: JSON.stringify(req), redirect: "follow" })
    : await fetch(APPS_URL + "?payload=" + encodeURIComponent(JSON.stringify(req)), { redirect: "follow" });
  if (!r.ok) throw new Error("HTTP " + r.status);
  return r.json();
}

const MESES_ABREV = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"];
const MESES_NOME = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"];
function fmtData(iso) { if (!iso) return "—"; const [y, m, d] = iso.split("-"); return `${d}/${m}/${y}`; }
function fmtDataCurta(iso) { if (!iso) return "—"; const [, m, d] = iso.split("-"); return `${d}/${m}`; }
function fmtComp(c, longo) { const [y, m] = String(c).split("-"); return (longo ? MESES_NOME : MESES_ABREV)[+m - 1] + "/" + y; }
function fmtBRL(v) { return v == null || v === "" ? "—" : Number(v).toLocaleString("pt-BR", { style: "currency", currency: "BRL" }); }
function fmtBRLc(v) { // compacto para KPIs
  if (v == null) return "—"; const n = Number(v);
  if (Math.abs(n) >= 1e6) return "R$ " + (n / 1e6).toLocaleString("pt-BR", { maximumFractionDigits: 2 }) + " mi";
  if (Math.abs(n) >= 1e3) return "R$ " + (n / 1e3).toLocaleString("pt-BR", { maximumFractionDigits: 0 }) + " mil";
  return fmtBRL(n);
}
const TIPO_ROTULO = {
  "PISO E PRODUCAO DO PLANTAO": "Piso e produção do plantão",
  "PISO E PRODUCAO DO PLANTAO COMPLEMENTO": "Complemento do plantão",
  "ELETIVAS": "Eletivas",
  "ELETIVAS COMPLEMENTO": "Eletivas complemento"
};
function fmtTipo(t) { return TIPO_ROTULO[t] || (t ? t.charAt(0) + t.slice(1).toLowerCase() : ""); }
function esc(s) { return String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c])); }
function hojeISO() { const d = new Date(); return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0"); }

function toast(msg, erro) {
  let w = document.querySelector(".toast-wrap");
  if (!w) { w = document.createElement("div"); w.className = "toast-wrap"; document.body.appendChild(w); }
  const t = document.createElement("div"); t.className = "toast" + (erro ? " erro" : ""); t.textContent = msg;
  w.appendChild(t); setTimeout(() => t.remove(), erro ? 6000 : 3500);
}
function setStatus(estado, txt) {
  const dot = document.getElementById("hdr-dot"), lbl = document.getElementById("hdr-status-txt");
  if (dot) dot.className = "hdr-dot " + estado;
  if (lbl) lbl.textContent = txt;
}
function mostrarFaixaDemo() {
  if (!MODO_DEMO) return;
  const f = document.createElement("div"); f.className = "demo-faixa";
  f.textContent = "Modo demonstração — dados da carga inicial (11/12/2026). Nada é gravado. Para usar de verdade, configure APPS_URL em config.js.";
  const h = document.querySelector(".hdr"); h ? h.after(f) : document.body.prepend(f);
}
