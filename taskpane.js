// AUTOSAJ 3.000 · suplemento do Excel (painel lateral)
// - lê as abas de cada local (coluna A = sequencial, C = foro) a partir do último amarelo;
// - manda para a extensão AUTOSAJ (que consulta o SAJ);
// - executa o que a extensão pedir: criar linhas, pintar o último de amarelo, escrever o nome na coluna F.

const AMARELO = "#FFFF00";
const BLOCO = 1500;           // linhas lidas por vez, de baixo para cima
const MAX_LINHAS_LIDAS = 20000;
const $ = (id) => document.getElementById(id);

let extensao = false;
let ocupado = false;
let cancelado = false;     // clicou em Cancelar durante a leitura/envio
let varrendo = false;      // a ferramenta está conferindo o SAJ agora
function checarCancelado() { if (cancelado) throw new Error("Cancelado"); }
function mostrarCancelar() { $("btnCancelar").hidden = !(ocupado || varrendo); }

// ---------- ponte com a extensão (via content script da extensão nesta página) ----------
let idPedido = 0;
const pendentes = new Map();
function pedir(tipo, dados = {}, espera = 10000) {
  return new Promise((ok, falha) => {
    const id = ++idPedido;
    pendentes.set(id, { ok, falha });
    window.postMessage({ autosaj: "pedido", id, tipo, dados }, "*");
    setTimeout(() => { if (pendentes.delete(id)) falha(new Error("A extensão não respondeu")); }, espera);
  });
}
window.addEventListener("message", (e) => {
  const d = e.data;
  if (!d || d.autosaj !== "resposta") return;
  const p = pendentes.get(d.id);
  if (!p) return;
  pendentes.delete(d.id);
  d.erro ? p.falha(new Error(d.erro)) : p.ok(d.resposta);
});

// ---------- registro na tela ----------
function registrar(texto) {
  const ol = $("registro");
  if (ol.firstElementChild?.classList.contains("muted")) ol.textContent = "";
  const li = document.createElement("li");
  li.textContent = `${new Date().toLocaleTimeString("pt-BR", { hour: "2-digit", minute: "2-digit" })} · ${texto}`;
  ol.prepend(li);
}

// ---------- leitura da planilha ----------
// O Excel pode devolver a cor como código ("#FFFF00", "FFFF00") ou pelo nome ("yellow")
const ehAmarelo = (cor) => ["#FFFF00", "FFFF00", "YELLOW"].includes(String(cor || "").trim().toUpperCase());
const ehCodigoForo = (cc) => /^826\d{4}$/.test(String(cc).trim()); // coluna C = 8 26 OOOO (Justiça Estadual de SP)

// Só os nomes das abas de local (rápido: olha 8 linhas do fim de cada aba)
async function lerLocais() {
  return Excel.run(async (ctx) => {
    const planilhas = ctx.workbook.worksheets;
    planilhas.load("items/name");
    await ctx.sync();
    const usados = planilhas.items.map((ws) => { const u = ws.getUsedRangeOrNullObject(true); u.load("rowIndex,rowCount"); return [ws, u]; });
    await ctx.sync();
    checarCancelado();
    const fins = usados.filter(([, u]) => !u.isNullObject).map(([ws, u]) => {
      const ultima = u.rowIndex + u.rowCount, ini = Math.max(u.rowIndex + 1, ultima - 7);
      const r = ws.getRange(`A${ini}:C${ultima}`); r.load("values");
      return [ws.name, r];
    });
    await ctx.sync();
    const locais = [];
    for (const [aba, r] of fins) {
      const linha = [...r.values].reverse().find(([a, , cc]) => Number.isInteger(Number(a)) && Number(a) > 0 && ehCodigoForo(cc));
      if (linha) locais.push({ aba, ano: Number(linha[1]), c: Number(linha[2]) });
    }
    return locais;
  });
}

// Linhas a partir do último amarelo — só das abas pedidas (os locais marcados)
async function lerPlanilha(nomes, aoLerAba) {
  const quero = new Set(nomes);
  return Excel.run(async (ctx) => {
    const planilhas = ctx.workbook.worksheets;
    planilhas.load("items/name");
    await ctx.sync();
    const abas = [];
    for (const ws of planilhas.items) {
      if (!quero.has(ws.name)) continue;
      checarCancelado();
      const usado = ws.getUsedRangeOrNullObject(true);
      usado.load("rowIndex,rowCount");
      await ctx.sync();
      if (usado.isNullObject) continue;
      const primeira = usado.rowIndex + 1;
      const ultimaUsada = usado.rowIndex + usado.rowCount;

      let topo = ultimaUsada, ehLocal = null, ultima = null, amarelo = null, ano = null, c = null;
      const linhas = [];
      while (topo >= primeira && !amarelo && ehLocal !== false && ultimaUsada - topo < MAX_LINHAS_LIDAS) {
        checarCancelado();
        const ini = Math.max(primeira, topo - BLOCO + 1);
        const r = ws.getRange(`A${ini}:F${topo}`);
        r.load("values");
        const props = r.getCellProperties({ format: { fill: { color: true } } });
        await ctx.sync();
        for (let i = r.values.length - 1; i >= 0; i--) {
          const [a, b, cc, , , f] = r.values[i];
          const seq = Number(a);
          if (!Number.isInteger(seq) || seq <= 0) continue;
          if (ehLocal === null) {
            ehLocal = ehCodigoForo(cc);
            if (!ehLocal) break;
            ano = Number(b); c = Number(cc);
          }
          const linha = ini + i;
          if (!ultima) ultima = { linha, seq };
          const pintada = props.value[i].some((x) => ehAmarelo(x?.format?.fill?.color));
          if (pintada) { amarelo = { linha, seq }; break; }
          linhas.push({ linha, seq, temNome: String(f ?? "").trim() !== "" });
        }
        topo = ini - 1;
      }
      if (!ehLocal || !ultima) continue;
      abas.push({ aba: ws.name, ano, c, ultimaLinha: ultima, ultimoAmarelo: amarelo, linhas: linhas.reverse() });
      aoLerAba?.(ws.name, abas.length, quero.size);
    }
    return abas;
  });
}

function travar(sim) {
  ocupado = sim;
  if (sim) cancelado = false;
  mostrarCancelar();
  $("btnAbrir").disabled = $("btnAtualizar").disabled = sim || !extensao;
}

// Botão "Carregar locais": manda só os nomes das abas e abre a Análise para marcar
async function carregarLocais() {
  if (ocupado) return;
  travar(true);
  try {
    $("textoPlanilha").textContent = "Lendo os nomes das abas…";
    const locais = await lerLocais();
    checarCancelado();
    await pedir("locais", { locais });
    $("textoPlanilha").textContent = `${locais.length} locais carregados. Marque na ferramenta quais acompanhar.`;
    registrar(`Carreguei ${locais.length} locais (só os nomes)`);
    await pedir("abrir", { acao: "analise" });
    atualizarEstado();
  } catch (e) {
    $("textoPlanilha").textContent = cancelado ? "Cancelado: nada foi enviado para a ferramenta." : `Não deu certo: ${e.message}`;
  } finally { travar(false); }
}

// Botão "Atualizar": lê só os locais marcados e manda a ferramenta conferir
async function atualizar() {
  if (ocupado) return;
  travar(true);
  try {
    const { locais = [] } = await pedir("estado");
    if (!locais.length) {
      $("textoPlanilha").textContent = "Nenhum local marcado. Clique em Carregar locais e marque na ferramenta quais acompanhar.";
      return;
    }
    $("textoPlanilha").textContent = `Lendo ${locais.length} ${locais.length === 1 ? "local marcado" : "locais marcados"}…`;
    const abas = await lerPlanilha(locais, (nome, n, total) => { $("textoPlanilha").textContent = `Lendo os locais marcados… ${n} de ${total} (${nome})`; });
    checarCancelado();
    await pedir("planilha", { abas }, 20000);
    const semAmarelo = abas.filter((a) => !a.ultimoAmarelo).map((a) => a.aba);
    $("textoPlanilha").textContent = `${abas.length} ${abas.length === 1 ? "local enviado" : "locais enviados"} para conferir.` +
      (semAmarelo.length ? ` Sem amarelo (começa do fim): ${semAmarelo.join(", ")}.` : "");
    registrar(`Enviei ${abas.length} ${abas.length === 1 ? "local marcado" : "locais marcados"} para conferir`);
    for (const a of abas.filter((x) => !x.ultimoAmarelo)) registrar(`${a.aba}: não achei amarelo, comecei do fim (linha ${a.ultimaLinha.linha})`);
    checarCancelado();
    await pedir("abrir", { acao: "atualizar" });
  } catch (e) {
    $("textoPlanilha").textContent = cancelado ? "Cancelado: nada foi enviado para a ferramenta." : `Não deu certo: ${e.message}`;
    if (cancelado) registrar("Cancelei a leitura e o envio da planilha");
  } finally { travar(false); }
}
$("btnAbrir").addEventListener("click", carregarLocais);
$("btnAjuda").addEventListener("click", () => {
  const abrir = $("ajuda").hidden;
  $("ajuda").hidden = !abrir;
  $("btnAjuda").setAttribute("aria-expanded", abrir);
});
$("btnCancelar").addEventListener("click", async () => {
  cancelado = true;                       // para a leitura/envio, se estiver acontecendo
  $("btnCancelar").disabled = true;
  try {
    if (varrendo) { await pedir("cancelar"); registrar("Pedi para a ferramenta parar a conferência no SAJ"); }
  } catch { /* extensão ocupada */ }
  setTimeout(() => { $("btnCancelar").disabled = false; atualizarEstado(); }, 1500);
});
$("btnAtualizar").addEventListener("click", atualizar);

// ---------- executar o que a extensão pediu ----------
async function executarComandos() {
  if (!extensao || ocupado) return;
  let cmds;
  try { cmds = await pedir("comandos"); } catch { return; }
  if (!cmds?.length) return;
  ocupado = true;
  const feitos = [];
  try {
    await Excel.run(async (ctx) => {
      for (const cmd of cmds) {
        const ws = ctx.workbook.worksheets.getItemOrNullObject(cmd.aba);
        await ctx.sync();
        if (ws.isNullObject) { feitos.push(cmd.id); continue; }
        if (cmd.tipo === "linhas") {
          // igual a "puxar para baixo": copia B:E (ano, foro e fórmulas) e escreve o sequencial na A
          const n = cmd.ate - cmd.de;
          if (n > 0) {
            ws.getRange(`B${cmd.de + 1}:E${cmd.ate}`).copyFrom(ws.getRange(`B${cmd.de}:E${cmd.de}`), Excel.RangeCopyType.formulas);
            ws.getRange(`A${cmd.de + 1}:A${cmd.ate}`).values = Array.from({ length: n }, (_, i) => [cmd.seqDe + 1 + i]);
            registrar(`${cmd.aba}: criei ${n} ${n === 1 ? "linha" : "linhas"} (até a ${cmd.ate})`);
          }
        } else if (cmd.tipo === "amarelo") {
          ws.getRange(`A${cmd.linha}:F${cmd.linha}`).format.fill.color = AMARELO;
          registrar(`${cmd.aba}: pintei a linha ${cmd.linha} de amarelo (último: ${cmd.numero})`);
        } else if (cmd.tipo === "tirarAmarelo") {
          ws.getRange(`A${cmd.linha}:F${cmd.linha}`).format.fill.clear();
          registrar(`${cmd.aba}: tirei o amarelo adiantado da linha ${cmd.linha}`);
        } else if (cmd.tipo === "nome") {
          const f = ws.getRange(`F${cmd.linha}`);
          f.load("values");
          await ctx.sync();
          if (String(f.values[0][0] ?? "").trim() === "") {
            f.values = [[cmd.nome]];
            registrar(`${cmd.aba}: escrevi "${cmd.nome}" na linha ${cmd.linha}`);
          }
        }
        await ctx.sync();
        feitos.push(cmd.id);
      }
    });
  } catch (e) {
    registrar(`Erro ao mexer na planilha: ${e.message}`);
  } finally {
    ocupado = false;
    if (feitos.length) pedir("feitos", { ids: feitos }).catch(() => {});
  }
}

// ---------- francesinha de números novos ----------
async function atualizarEstado() {
  if (!extensao) return;
  try {
    const { novos = {}, verificadoEm, locais = [], conferindo = false, alertas = [], versaoNova = null } = await pedir("estado");
    $("alertaAmarelo").hidden = !alertas.length;
    $("alertaAmarelo").textContent = alertas.length ? `Amarelo adiantado em ${alertas.join(", ")}. Abra a ferramenta (tela Coleta) e clique em "Recomeçar da linha…".` : "";
    $("versaoNova").hidden = !versaoNova;
    if (versaoNova) $("versaoNova").textContent = `Versão nova do AUTOSAJ (${versaoNova.versao}) disponível. Veja como atualizar na tela Coleta da ferramenta.`;
    varrendo = conferindo;
    mostrarCancelar();
    const el = $("locaisMarcados");
    el.classList.toggle("vazio", !locais.length);
    el.textContent = locais.length
      ? `Vai conferir: ${locais.join(", ")}`
      : "Nenhum local marcado. Clique em Carregar locais e marque na ferramenta quais acompanhar.";
    const comNovos = Object.keys(novos);
    $("francesinha").hidden = !comNovos.length;
    $("textoNovos").textContent = comNovos.length
      ? `Há números novos em: ${comNovos.join(", ")}.`
      : `Nenhum número novo${verificadoEm ? ` (conferido às ${new Date(verificadoEm).toLocaleTimeString("pt-BR", { hour: "2-digit", minute: "2-digit" })})` : ""}.`;
  } catch { /* extensão ocupada */ }
}

// ---------- início ----------
// A extensão avisa quando a ponte dela carrega nesta página (pode ser depois do painel abrir)
window.addEventListener("message", (e) => {
  if (e.data?.autosaj === "ponte-pronta" && !extensao) aoConectar(e.data.versao);
});

let iniciado = false;
function aoConectar(versao) {
  extensao = true;
  $("conexao").textContent = `Conectado à extensão${versao ? ` (v${versao})` : ""}`;
  $("conexao").classList.add("ok");
  $("semExtensao").hidden = true;
  $("btnAbrir").disabled = $("btnAtualizar").disabled = false;
  if (iniciado) return;
  iniciado = true;
  atualizarEstado();
  setInterval(atualizarEstado, 10000);
  window.addEventListener("focus", atualizarEstado);
  setInterval(executarComandos, 4000);
  executarComandos();
}

// Procura a extensão algumas vezes antes de desistir
async function procurarExtensao() {
  if (extensao) return; // a extensão já avisou que está aqui
  $("conexao").textContent = "Procurando a extensão…";
  $("semExtensao").hidden = true;
  for (let tentativa = 1; tentativa <= 6 && !extensao; tentativa++) {
    try { const r = await pedir("ola", {}, 1500); aoConectar(r.versao); return; }
    catch { /* tenta de novo */ }
  }
  if (!extensao) {
    $("conexao").textContent = "Extensão não encontrada";
    $("semExtensao").hidden = false;
  }
}
$("btnTentarDeNovo").addEventListener("click", procurarExtensao);

Office.onReady(() => procurarExtensao());
