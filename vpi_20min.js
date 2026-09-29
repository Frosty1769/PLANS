const fs = require("fs");
const { build } = require("./lib.js");

// ---- Парсинг аргументов: node vpi_20min.js -cfg in.txt ----
function arg(name) {
  const i = process.argv.indexOf(name);
  return i !== -1 && process.argv[i + 1] ? process.argv[i + 1] : null;
}
const cfgFile = arg("-cfg") || arg("--cfg") || "in.txt";

// ---- Чтение in.txt: строки «ключ=значение» ----
const lines = fs.readFileSync(cfgFile, "utf8")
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

// ---- Сборка cfg из kv ----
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
  filename: cfgFile.replace(".txt", ".docx"),
};

const missing = ["subject", "theme", "lesson", "filename"].filter((k) => !cfg[k]);
if (missing.length) {
  console.error("Ошибка: в", cfgFile, "не хватает полей:", missing.join(", "));
  process.exit(1);
}
if (!questions.length) {
  console.error("Ошибка: в", cfgFile, "нет учебных вопросов (q1=, q2=...)");
  process.exit(1);
}

build(cfg).catch((err) => {
  console.error("Сборка не удалась:", err);
  process.exit(1);
});