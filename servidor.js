// Backend do descritor de fotos.
// Uso: node servidor.js   ->  abra http://localhost:3000
//
// Usa as mesmas pastas do robô de terminal:
//   fotos/<lote>/...   fotos de cada lote
//   descricoes.xlsx    descrições geradas/editadas

const fs = require("fs");
const path = require("path");
const express = require("express");
const multer = require("multer");
const Anthropic = require("@anthropic-ai/sdk").default;
const robo = require("./robo");

const PORTA = process.env.PORTA || 3000;
const app = express();
app.use(express.json());
app.use(express.static(path.join(__dirname, "public")));
app.use("/fotos", express.static(robo.PASTA_FOTOS));

const upload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 40 * 1024 * 1024, files: 30 },
});

// ---------- Estado carregado uma vez ----------
let instrucoes = null;
let totalExemplos = 0;
async function obterInstrucoes() {
  if (!instrucoes) {
    const exemplos = await robo.lerExemplos();
    totalExemplos = exemplos.length;
    instrucoes = robo.montarInstrucoes(exemplos);
  }
  return instrucoes;
}

// Gravações no Excel uma de cada vez, para não corromper o arquivo
let fila = Promise.resolve();
function naFila(fn) {
  const p = fila.then(fn, fn);
  fila = p.catch(() => {});
  return p;
}

// ---------- Utilitários ----------
function nomeSeguro(nome) {
  const limpo = String(nome ?? "")
    .replace(/[\\/:*?"<>|\x00-\x1f]/g, " ")
    .replace(/\s+/g, " ")
    .replace(/^[.\s]+|[.\s]+$/g, "")
    .trim()
    .slice(0, 80);
  if (!limpo || limpo === "." || limpo === "..") return null;
  return limpo;
}

function acharLote(nome) {
  return robo.listarLotes().find((l) => l.nome === nome) || null;
}

function urlFoto(arquivo) {
  const rel = path.relative(robo.PASTA_FOTOS, arquivo).split(path.sep).map(encodeURIComponent).join("/");
  return "/fotos/" + rel;
}

async function lerDescricoes() {
  const { ws } = await robo.abrirSaida();
  const mapa = new Map();
  ws.eachRow((row, n) => {
    if (n > 1 && row.getCell(1).text) mapa.set(row.getCell(1).text, row.getCell(3).text);
  });
  return mapa;
}

function gravarDescricao(lote, descricao) {
  return naFila(async () => {
    const { wb, ws, feitos } = await robo.abrirSaida();
    const valores = [lote.nome, lote.fotos.map((f) => path.basename(f)).join(", "), descricao];
    if (feitos.has(lote.nome)) ws.getRow(feitos.get(lote.nome)).values = valores;
    else ws.addRow(valores);
    await robo.salvar(wb);
  });
}

function apagarDescricao(nome) {
  return naFila(async () => {
    const { wb, ws, feitos } = await robo.abrirSaida();
    if (!feitos.has(nome)) return;
    ws.spliceRows(feitos.get(nome), 1);
    await robo.salvar(wb);
  });
}

const rota = (fn) => (req, res) =>
  fn(req, res).catch((e) => {
    console.error(e);
    let msg = e.message;
    if (e instanceof Anthropic.AuthenticationError) msg = "Chave da API inválida.";
    else if (e instanceof Anthropic.RateLimitError) msg = "Limite de uso da API atingido. Tente de novo em instantes.";
    else if (e instanceof Anthropic.APIError) msg = `Erro da API (${e.status}): ${e.message}`;
    res.status(500).json({ erro: msg });
  });

// ---------- Rotas ----------
app.get(
  "/api/status",
  rota(async (req, res) => {
    await obterInstrucoes();
    res.json({ modo: robo.modoAtual(), exemplos: totalExemplos });
  })
);

app.get(
  "/api/lotes",
  rota(async (req, res) => {
    const descricoes = await lerDescricoes();
    const lotes = robo.listarLotes().map((l) => ({
      nome: l.nome,
      fotos: l.fotos.map(urlFoto),
      descricao: descricoes.get(l.nome) || "",
    }));
    res.json(lotes);
  })
);

// Cria um lote novo (ou adiciona fotos a um existente)
app.post(
  "/api/lotes",
  upload.array("fotos"),
  rota(async (req, res) => {
    const nome = nomeSeguro(req.body.nome);
    if (!nome) return res.status(400).json({ erro: "Informe um nome válido para o lote." });
    const arquivos = (req.files || []).filter((f) => robo.EXTENSOES.has(path.extname(f.originalname).toLowerCase()));
    if (!arquivos.length) return res.status(400).json({ erro: "Envie ao menos uma foto (jpg, png, webp...)." });

    const existente = acharLote(nome);
    if (existente && existente.fotos.length === 1 && path.dirname(existente.fotos[0]) === robo.PASTA_FOTOS) {
      return res.status(409).json({ erro: `Já existe uma foto solta chamada "${nome}". Use outro nome.` });
    }
    const pasta = path.join(robo.PASTA_FOTOS, nome);
    fs.mkdirSync(pasta, { recursive: true });
    let n = fs.readdirSync(pasta).length;
    for (const f of arquivos) {
      n++;
      const ext = path.extname(f.originalname).toLowerCase();
      const base = nomeSeguro(path.parse(f.originalname).name) || "foto";
      fs.writeFileSync(path.join(pasta, `${String(n).padStart(2, "0")} - ${base}${ext}`), f.buffer);
    }
    res.json({ ok: true, nome });
  })
);

app.post(
  "/api/lotes/:nome/descrever",
  rota(async (req, res) => {
    const lote = acharLote(req.params.nome);
    if (!lote) return res.status(404).json({ erro: "Lote não encontrado." });
    const descricao = await robo.descrever(await obterInstrucoes(), lote);
    await gravarDescricao(lote, descricao);
    res.json({ descricao });
  })
);

app.put(
  "/api/lotes/:nome",
  rota(async (req, res) => {
    const lote = acharLote(req.params.nome);
    if (!lote) return res.status(404).json({ erro: "Lote não encontrado." });
    await gravarDescricao(lote, String(req.body.descricao ?? "").trim());
    res.json({ ok: true });
  })
);

app.delete(
  "/api/lotes/:nome",
  rota(async (req, res) => {
    const lote = acharLote(req.params.nome);
    if (!lote) return res.status(404).json({ erro: "Lote não encontrado." });
    const pasta = path.join(robo.PASTA_FOTOS, lote.nome);
    if (fs.existsSync(pasta) && fs.statSync(pasta).isDirectory()) fs.rmSync(pasta, { recursive: true });
    else for (const f of lote.fotos) fs.rmSync(f);
    await apagarDescricao(lote.nome);
    res.json({ ok: true });
  })
);

app.get(
  "/api/exportar",
  rota(async (req, res) => {
    await fila;
    if (!fs.existsSync(robo.ARQUIVO_SAIDA)) return res.status(404).json({ erro: "Nenhuma descrição gerada ainda." });
    res.download(robo.ARQUIVO_SAIDA, "descricoes.xlsx");
  })
);

app.use((err, req, res, next) => {
  if (err instanceof multer.MulterError) return res.status(400).json({ erro: "Arquivo muito grande ou fotos demais (máx. 30 por envio, 40 MB cada)." });
  next(err);
});

app.listen(PORTA, async () => {
  await obterInstrucoes();
  console.log(`${totalExemplos} descrições de exemplo carregadas.`);
  const modo = robo.modoAtual();
  if (modo === "conta") console.log("Usando sua conta do Claude (via Claude Code).");
  else if (modo === "api") console.log("Usando a chave da API (ANTHROPIC_API_KEY).");
  else console.log("ATENÇÃO: Claude Code não encontrado - não será possível gerar descrições.");
  console.log(`Abra no navegador: http://localhost:${PORTA}`);
});
