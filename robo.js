// Robô que descreve fotos de lotes no estilo das planilhas de exemplo.
//
// Uso:
//   node robo.js            -> descreve todas as fotos novas da pasta "fotos"
//   node robo.js --refazer  -> descreve tudo de novo, ignorando o que já foi feito
//
// Organização das fotos (pasta "fotos"):
//   - Uma foto solta = um lote.            Ex.: fotos/vaso.jpg
//   - Uma subpasta   = um lote com várias fotos (frente, verso, marca...).
//                                          Ex.: fotos/lote 12/1.jpg, fotos/lote 12/2.jpg
//
// O resultado vai para "descricoes.xlsx" (colunas: Lote, Fotos, Descrição).

const fs = require("fs");
const path = require("path");
const os = require("os");
const { spawn } = require("child_process");
const Anthropic = require("@anthropic-ai/sdk").default;
const ExcelJS = require("exceljs");
const sharp = require("sharp");

const PASTA_EXEMPLOS = path.join(__dirname, "acesso");
const PASTA_FOTOS = path.join(__dirname, "fotos");
const ARQUIVO_SAIDA = path.join(__dirname, "descricoes.xlsx");
const MODELO = "claude-opus-5-5";
const EXTENSOES = new Set([".jpg", ".jpeg", ".png", ".webp", ".gif", ".bmp", ".tif", ".tiff", ".heic"]);
const MAX_FOTOS_POR_LOTE = 10;

// ---------- 1. Ler as descrições de exemplo ----------
async function lerExemplos() {
  const arquivos = fs
    .readdirSync(PASTA_EXEMPLOS)
    .filter((f) => f.toLowerCase().endsWith(".xlsx") && !f.startsWith("~$"))
    .sort();
  const exemplos = [];
  for (const arq of arquivos) {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(path.join(PASTA_EXEMPLOS, arq));
    wb.eachSheet((ws) => {
      ws.eachRow((row) => {
        row.eachCell((cell) => {
          const t = String(cell.text ?? "").trim();
          if (t.length > 15 && t.toLowerCase() !== "descrição") exemplos.push(t);
        });
      });
    });
  }
  // Remove repetidas (ex.: avisos padrão) mantendo a ordem
  return [...new Set(exemplos)];
}

function montarInstrucoes(exemplos) {
  return `Você é catalogador de uma casa de leilões brasileira. Sua tarefa é escrever a descrição de um lote a partir das fotos recebidas, exatamente no estilo do catálogo da casa.

Regras de estilo (aprendidas dos exemplos abaixo):
- SEJA CURTO E DIRETO: no máximo 2 frases curtas, cerca de 25 palavras (sem contar as medidas). Diga só o essencial: o que é, material, marca/autor e defeito relevante. Nada de detalhes decorativos longos ou adjetivos desnecessários. Prefira o tamanho dos exemplos mais curtos, como "Tapete Ardebil oriental feito a mão. Med.: 144 x 73 cm."
- Escreva em português do Brasil, em um único parágrafo, sem títulos, sem markdown, sem aspas em volta do texto.
- Artista, fabricante ou marca vêm em MAIÚSCULAS no início quando identificáveis pela assinatura, marca ou selo (ex.: "CHRISTOFLE - Sineta em metal espessurado a prata.").
- Obras de arte: ARTISTA - "Título" - técnica (OST, OSM, AST, gravura, etc.). Assinado no CID/CIE/CSD/CSE quando a assinatura estiver visível.
- Vários itens: "Lote composto por N ...". Pares: "Par de ...".
- Use o vocabulário do catálogo: policromia, guarnições em metal, espessurado a prata, lapidações, bicados, cinzelado, contrastada, marcado no verso, apresenta sinais de uso, no estado, etc.
- Mencione defeitos visíveis (bicados, trincados, falhas, desgaste) com "Apresenta ...".
- Não invente: só afirme marca, autor, material, época ou técnica se estiver visível na foto ou for evidente. Na dúvida, use termos neutros ("em metal", "assinatura ilegível").
- Medidas não podem ser vistas na foto: termine com "Med.: ___ x ___ cm." para a equipe preencher. Se houver uma régua ou etiqueta com medida visível na foto, use o valor visto.
- Responda SOMENTE com o texto da descrição.

Exemplos reais do catálogo (${exemplos.length} descrições):
${exemplos.map((e) => "- " + e).join("\n")}`;
}

// ---------- 2. Encontrar os lotes na pasta de fotos ----------
function ehFoto(nome) {
  return EXTENSOES.has(path.extname(nome).toLowerCase());
}

function listarLotes() {
  if (!fs.existsSync(PASTA_FOTOS)) fs.mkdirSync(PASTA_FOTOS);
  const ordem = new Intl.Collator("pt-BR", { numeric: true }).compare;
  const lotes = [];
  for (const item of fs.readdirSync(PASTA_FOTOS).sort(ordem)) {
    const caminho = path.join(PASTA_FOTOS, item);
    if (fs.statSync(caminho).isDirectory()) {
      const fotos = fs.readdirSync(caminho).filter(ehFoto).sort(ordem).map((f) => path.join(caminho, f));
      if (fotos.length) lotes.push({ nome: item, fotos });
    } else if (ehFoto(item)) {
      lotes.push({ nome: path.parse(item).name, fotos: [caminho] });
    }
  }
  return lotes;
}

// Reduz e converte para JPEG (a API aceita até ~5 MB por imagem)
async function prepararFoto(arquivo) {
  const buf = await sharp(arquivo)
    .rotate()
    .resize({ width: 1568, height: 1568, fit: "inside", withoutEnlargement: true })
    .jpeg({ quality: 85 })
    .toBuffer();
  return { type: "image", source: { type: "base64", media_type: "image/jpeg", data: buf.toString("base64") } };
}

// ---------- 3. Pedir a descrição ao Claude ----------
// Dois modos:
//   "conta": usa o Claude Code logado na sua conta do Claude (assinatura Pro/Max). Padrão.
//   "api":   usa uma chave da API (ANTHROPIC_API_KEY), cobrada por uso.

function acharClaudeCode() {
  if (process.env.CLAUDE_EXE && fs.existsSync(process.env.CLAUDE_EXE)) return process.env.CLAUDE_EXE;
  const home = os.homedir();
  const candidatos = [];
  for (const pastaExt of [".vscode", ".vscode-insiders", ".cursor", ".windsurf"]) {
    const dir = path.join(home, pastaExt, "extensions");
    if (!fs.existsSync(dir)) continue;
    for (const ext of fs.readdirSync(dir).filter((d) => d.startsWith("anthropic.claude-code-"))) {
      const exe = path.join(dir, ext, "resources", "native-binary", process.platform === "win32" ? "claude.exe" : "claude");
      if (fs.existsSync(exe)) candidatos.push({ exe, data: fs.statSync(exe).mtimeMs });
    }
  }
  for (const exe of [path.join(home, ".local", "bin", "claude.exe"), path.join(home, ".local", "bin", "claude")]) {
    if (fs.existsSync(exe)) candidatos.push({ exe, data: fs.statSync(exe).mtimeMs });
  }
  candidatos.sort((a, b) => b.data - a.data); // versão mais nova primeiro
  return candidatos[0]?.exe || null;
}

function modoAtual() {
  const forcado = (process.env.MODO || "").toLowerCase();
  const temChave = Boolean(process.env.ANTHROPIC_API_KEY || process.env.ANTHROPIC_AUTH_TOKEN);
  if (forcado === "api") return temChave ? "api" : null;
  if (forcado === "conta") return acharClaudeCode() ? "conta" : null;
  if (acharClaudeCode()) return "conta";
  return temChave ? "api" : null;
}

const MSG_SEM_MODO =
  "Claude Code não encontrado. Instale a extensão Claude Code no VS Code e faça login com sua conta do Claude " +
  "(ou configure uma chave da API em ANTHROPIC_API_KEY).";

let arquivoInstrucoes = null;
function salvarInstrucoes(instrucoes) {
  if (arquivoInstrucoes?.texto !== instrucoes) {
    const caminho = path.join(os.tmpdir(), `descritor_instrucoes_${process.pid}.txt`);
    fs.writeFileSync(caminho, instrucoes, "utf8");
    arquivoInstrucoes = { texto: instrucoes, caminho };
  }
  return arquivoInstrucoes.caminho;
}

function descreverPelaConta(instrucoes, imagens, pedido) {
  const exe = acharClaudeCode();
  if (!exe) throw new Error(MSG_SEM_MODO);
  const args = [
    "-p",
    "--input-format", "stream-json",
    "--output-format", "stream-json",
    "--verbose",
    "--tools", "",
    "--system-prompt-file", salvarInstrucoes(instrucoes),
    "--model", MODELO,
    "--effort", "medium",
    "--no-session-persistence",
    "--setting-sources", "",
  ];
  const env = { ...process.env };
  delete env.ANTHROPIC_API_KEY; // garante que vai usar o login da conta
  delete env.ANTHROPIC_AUTH_TOKEN;

  return new Promise((resolve, reject) => {
    const proc = spawn(exe, args, { cwd: os.tmpdir(), env, windowsHide: true });
    let saida = "", erros = "";
    const limite = setTimeout(() => { proc.kill(); reject(new Error("o Claude demorou demais para responder (5 min)")); }, 5 * 60 * 1000);
    proc.stdout.on("data", (d) => (saida += d));
    proc.stderr.on("data", (d) => (erros += d));
    proc.on("error", (e) => { clearTimeout(limite); reject(new Error("não foi possível abrir o Claude Code: " + e.message)); });
    proc.on("close", () => {
      clearTimeout(limite);
      let resultado = null;
      for (const linha of saida.split("\n")) {
        try { const j = JSON.parse(linha); if (j.type === "result") resultado = j; } catch {}
      }
      if (!resultado) return reject(new Error((erros || "o Claude Code não respondeu").trim().slice(0, 400)));
      const texto = String(resultado.result || "").trim();
      if (resultado.is_error) {
        const msg = /log ?in|auth|credential|401/i.test(texto)
          ? "Claude Code não está logado. Abra o Claude Code no VS Code e entre com sua conta do Claude."
          : /limit|quota|usage/i.test(texto)
            ? "Limite de uso da sua conta do Claude atingido. Aguarde o limite renovar e tente de novo."
            : texto || "erro no Claude Code";
        return reject(new Error(msg));
      }
      if (!texto) return reject(new Error("resposta vazia"));
      resolve(texto);
    });
    const mensagem = { type: "user", message: { role: "user", content: [...imagens, { type: "text", text: pedido }] } };
    proc.stdin.end(JSON.stringify(mensagem) + "\n");
  });
}

let clienteApi = null;
async function descrever(instrucoes, lote) {
  const fotos = lote.fotos.slice(0, MAX_FOTOS_POR_LOTE);
  const imagens = [];
  for (const f of fotos) imagens.push(await prepararFoto(f));
  const pedido = `Descreva este lote (${fotos.length} foto${fotos.length > 1 ? "s" : ""} do mesmo lote).`;

  const modo = modoAtual();
  if (!modo) throw new Error(MSG_SEM_MODO);
  if (modo === "conta") return descreverPelaConta(instrucoes, imagens, pedido);

  const client = (clienteApi ??= new Anthropic());
  const resposta = await client.beta.messages.create({
    model: MODELO,
    max_tokens: 16000,
    betas: ["server-side-fallback-2026-07-01"],
    fallbacks: "default",
    output_config: { effort: "medium" },
    // Os exemplos ficam em cache: só a primeira foto paga por eles inteiros
    system: [{ type: "text", text: instrucoes, cache_control: { type: "ephemeral", ttl: "1h" } }],
    messages: [
      {
        role: "user",
        content: [...imagens, { type: "text", text: pedido }],
      },
    ],
  });

  if (resposta.stop_reason === "refusal") throw new Error("o modelo recusou descrever esta foto");
  const texto = resposta.content
    .filter((b) => b.type === "text")
    .map((b) => b.text)
    .join("")
    .trim();
  if (!texto) throw new Error(`resposta vazia (stop_reason: ${resposta.stop_reason})`);
  return texto;
}

// ---------- 4. Planilha de saída ----------
async function abrirSaida() {
  const wb = new ExcelJS.Workbook();
  let ws;
  if (fs.existsSync(ARQUIVO_SAIDA)) {
    await wb.xlsx.readFile(ARQUIVO_SAIDA);
    ws = wb.getWorksheet("Descrições") || wb.worksheets[0];
  } else {
    ws = wb.addWorksheet("Descrições");
  }
  ws.columns = [
    { header: "Lote", key: "lote", width: 20 },
    { header: "Fotos", key: "fotos", width: 30 },
    { header: "Descrição", key: "descricao", width: 110 },
  ];
  ws.getRow(1).font = { bold: true };
  ws.getColumn("descricao").alignment = { wrapText: true, vertical: "top" };
  const feitos = new Map();
  ws.eachRow((row, n) => {
    if (n > 1 && row.getCell(1).text) feitos.set(row.getCell(1).text, n);
  });
  return { wb, ws, feitos };
}

async function salvar(wb) {
  try {
    await wb.xlsx.writeFile(ARQUIVO_SAIDA);
  } catch (e) {
    if (e.code === "EBUSY") throw new Error("feche o arquivo descricoes.xlsx no Excel e rode de novo");
    throw e;
  }
}

// ---------- Programa principal ----------
async function main() {
  const refazer = process.argv.includes("--refazer");
  const modo = modoAtual();
  if (!modo) throw new Error(MSG_SEM_MODO);
  const exemplos = await lerExemplos();
  if (!exemplos.length) throw new Error("nenhuma descrição encontrada nos Excel da pasta acesso");
  const instrucoes = montarInstrucoes(exemplos);

  const lotes = listarLotes();
  if (!lotes.length) {
    console.log(`Nenhuma foto encontrada. Coloque as fotos em: ${PASTA_FOTOS}`);
    return;
  }

  const { wb, ws, feitos } = await abrirSaida();
  const pendentes = refazer ? lotes : lotes.filter((l) => !feitos.has(l.nome));
  console.log(`${exemplos.length} descrições de exemplo carregadas.`);
  console.log(`Usando: ${modo === "conta" ? "sua conta do Claude (via Claude Code)" : "chave da API"}`);
  console.log(`${lotes.length} lote(s) na pasta fotos, ${pendentes.length} para descrever.\n`);

  let ok = 0, falhas = 0;
  for (const [i, lote] of pendentes.entries()) {
    process.stdout.write(`[${i + 1}/${pendentes.length}] ${lote.nome} ... `);
    try {
      const descricao = await descrever(instrucoes, lote);
      const valores = [lote.nome, lote.fotos.map((f) => path.basename(f)).join(", "), descricao];
      if (feitos.has(lote.nome)) ws.getRow(feitos.get(lote.nome)).values = valores;
      else feitos.set(lote.nome, ws.addRow(valores).number);
      await salvar(wb); // salva a cada lote, para não perder nada se parar no meio
      console.log("ok");
      console.log("   " + descricao + "\n");
      ok++;
    } catch (e) {
      if (e instanceof Anthropic.AuthenticationError) {
        throw new Error("chave da API inválida ou ausente (defina ANTHROPIC_API_KEY)");
      }
      console.log("ERRO: " + e.message);
      falhas++;
    }
  }
  console.log(`\nPronto: ${ok} descrito(s), ${falhas} com erro. Resultado em ${ARQUIVO_SAIDA}`);
}

if (require.main === module) {
  main().catch((e) => {
    console.error("\nErro: " + e.message);
    process.exit(1);
  });
}

module.exports = {
  PASTA_FOTOS,
  ARQUIVO_SAIDA,
  EXTENSOES,
  lerExemplos,
  montarInstrucoes,
  listarLotes,
  descrever,
  modoAtual,
  abrirSaida,
  salvar,
};
