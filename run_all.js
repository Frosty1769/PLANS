const fs = require("fs");
const path = require("path");
const { build } = require("./lib.js");

const dir = __dirname;
const txtFiles = fs.readdirSync(dir + "/data/")
  .filter((f) => f.toLowerCase().endsWith(".txt"))
  .sort();

if (!txtFiles.length) {
  console.log("Нет .txt-конфигов в папке:", dir);
  process.exit(0);
}
console.log("Найдено конфигов:", txtFiles.length);

// ---- Чтение одного in.txt: строки «ключ=значение» ----
function readCfg(file) {
  const lines = fs.readFileSync(file, "utf8")
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter((l) => l && !l.startsWith("#"));

  const kv = {};
  for (const line of lines) {
    const idx = line.indexOf("=");
    if (idx === -1) continue;
    const key = line.slice(0, idx).trim();
    const val = line.slice(idx + 1).trim();
    if (key) kv[key] = val;
  }

  const questions = [];
  const questionTexts = [];
  for (let n = 1; kv["q" + n] !== undefined; n++) {
    questions.push(kv["q" + n]);
    questionTexts.push(kv["q" + n + "text"] || "");
  }

  const cfg = {
    subject: kv.subject,
    dateTitle: kv.dateTitle,
    themeNum: parseInt(kv.themeNum, 10),
    lessonNum: parseInt(kv.lessonNum, 10),
    theme: kv.theme,
    lesson: kv.lesson,
    goal: kv.goal,
    questions,
    questionTexts,
    totalMin: parseInt(kv.totalMin, 10),
    introText: kv.introText,
    finalText: kv.finalText,
    approver: kv.approver || "Беленков",
    creator: kv.creator || "Табаров",
    approveDate: kv.approveDate,
    filename: __dirname + "/OUT/" + kv.filename + ".docx",
    squad: kv.squad || "бпла"
  };
  return { file, cfg };
}

(async () => {
  let ok = 0, fail = 0;
  for (const f of txtFiles) {
    const full = path.join(dir, "data", f);
    try {
      const { cfg } = readCfg(full);
      const out = await build(cfg);
      console.log(`[OK]   ${f} → ${out.filename}`);
      ok++;
    } catch (err) {
      console.error(`[FAIL] ${f}: ${err.message}`);
      fail++;
    }
  }
  console.log(`Готово: успешно ${ok}, ошибок ${fail}.`);
  if (fail) process.exit(1);
})();