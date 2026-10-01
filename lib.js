const os = require("os");
const path = require("path");
const fs = require("fs");

// Приоритет: локальный vendor/ в проекте → DOTOOL_DOCX_BUNDLE → скилл word.
// Так lib.js автономно работает на VPS без ~/.config.
function resolveDocxBundle() {
  const local = path.join(__dirname, "vendor", "docx.bundle.cjs");
  if (fs.existsSync(local)) return local;
  if (process.env.DOTOOL_DOCX_BUNDLE && fs.existsSync(process.env.DOTOOL_DOCX_BUNDLE)) {
    return process.env.DOTOOL_DOCX_BUNDLE;
  }
  const CFG = process.env.XDG_CONFIG_HOME || path.join(os.homedir(), ".config");
  return path.join(CFG, "gigatool", "skills", "word", "vendor", "docx.bundle.cjs");
}
const docx = require(resolveDocxBundle());

const SQUAD = {
  "бпла": "роты (противодействия БпЛА)",
  "буис": "батареи управления (и связи)"
}

const CREATOR = {
  "Беленков_З": { post: "Заместитель командира роты (противодействия БпЛА) по вооружению", rank: "старший лейтенант", name: "Е. Беленков" },
  "Беленков_К": { post: "Врио командира роты (противодействия БпЛА)", rank: "старший лейтенант", name: "Е. Беленков" },
  "Петайкин": { post: "Старшина роты (противодействия БпЛА)", rank: "прапорщик", name: "Д. Петайкин" },
  "Павлов": { post: "Начальник группы боевого управления роты (противодействия БпЛА)", rank: "старший лейтенант", name: "И. Павлов" },
  "Табаров": { post: "Заместитель командира роты (противодействия БпЛА) по ВПР", rank: "лейтенант", name: "Б. Табаров" },
  "Яблоков": { post: "Командир взвода (противодействия БпЛА)", post2: " роты(противодействия БпЛА)", rank: "прапорщик", name: "К. Яблоков" },
  "Ермолаев": { post: "Командир взвода (противодействия БпЛА)", post2: " роты(противодействия БпЛА)", rank: "прапорщик", name: "Е. Ермолаев" },
  "Бадалов_К": { post: "Врио командира батареи управления (и связи)", rank: "старший лейтенант", name: "А. Бадалов" },
  "Бадалов_З": { post: "Заместитель командира батареи управления (и связи) по ВПР", rank: "старший лейтенант", name: "А. Бадалов" },
  "Караблин": { post: "Врио командир батареи управления (и связи)", rank: "старший лейтенант", name: "Р. Караблин" },
  "Трофимов": { post: "Старшина батареи управления (и связи)", rank: "прапорщик", name: "А. Трофимов" },
}

const APPROVER = {
  "Беленков": { post: "Врио командира роты (противодействия БпЛА)", rank: "старший лейтенант", name: "Е. Беленков" },
  "Буянов": { post: "Командир роты (противодействия БпЛА)", rank: "старший лейтенант", name: "А. Буянов" },
  "Бадалов_К": { post: "Врио командир батареи управления (и связи)", rank: "старший лейтенант", name: "А. Бадалов" },
  "Бадалов_З": { post: "Заместитель командира батареи управления (и связи)", rank: "старший лейтенант", name: "А. Бадалов" },
  "Караблин": { post: "Врио командир батареи управления (и связи)", rank: "старший лейтенант", name: "Р. Караблин" },
}


const {
  Document, Packer, Paragraph, TextRun, AlignmentType, Table, TableRow,
  TableCell, WidthType, BorderStyle, VerticalAlign,
} = docx;

const FONT = "Times New Roman";
const SZ = 28;    // 14pt — титульник
const TBL_SZ = 20; // 10pt — таблица «Ход занятия»
const BIG = 32;   // 16pt — «ПЛАН-КОНСПЕКТ»

function r(text, o = {}) {
  return new TextRun({ text: String(text), font: FONT, size: o.size || SZ, bold: !!o.bold });
}
function rt(text, o = {}) {
  return new TextRun({ text: String(text), font: FONT, size: TBL_SZ, bold: !!o.bold });
}
function par(children, o = {}) {
  const opts = {
    alignment: o.align,
    indent: o.indent ? { left: o.indent } : undefined,
    spacing: { after: o.after == null ? 0 : o.after, line: 240, lineRule: "auto" },
  };
  if (o.pageBreakBefore) opts.pageBreakBefore = true;
  return new Paragraph({ ...opts, children });
}
function labelPar(label, rest, o = {}) {
  return par([r(label, { bold: true }), r(rest)], o);
}

const BORDER = { style: BorderStyle.SINGLE, size: 8, color: "000000" };
const TBL_BORDERS = {
  top: BORDER, bottom: BORDER, left: BORDER, right: BORDER,
  insideHorizontal: BORDER, insideVertical: BORDER,
};
const COLW = [1482, 787, 6357, 1454];

function cell(paras, w, o = {}) {
  return new TableCell({
    width: { size: w, type: WidthType.DXA },
    verticalAlign: o.va || VerticalAlign.TOP,
    margins: { top: 40, bottom: 40, left: 90, right: 90 },
    children: paras,
  });
}
function ccellT(textLines, w, o = {}) {
  const ps = textLines.map((t) => par([rt(t, o)], { align: AlignmentType.CENTER }));
  return cell(ps, w, { va: o.va });
}
function contentCol(lines, w) {
  const ps = lines.map((l) => par([rt(l.text, { bold: !!l.bold })], { align: AlignmentType.BOTH }));
  return cell(ps, w);
}
function traineesCol(text, w) {
  return cell([par([rt(text)], { align: AlignmentType.CENTER })], w, { va: VerticalAlign.CENTER });
}

// Парсинг текста конфига («ключ=значение», вопросы q1=, тексты q1text=, подразделение squad=).
// Возвращает { kv, cfg }. То же, что чтение in.txt в run_all.js/vpi_20min.js.
function parseCfgText(text) {
  const lines = String(text || "")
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

  return {
    kv,
    cfg: {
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
      squad: kv.squad || "бпла",
      filename: kv.filename,
    },
  };
}

// Время на учебный вопрос: (всего − вводная 5 − заключительная 5) / число вопросов.
// 50 мин /2 → 20; 100 мин /2 → 45; 20 мин /1 → 10; 30 мин /2 → 10.
function timePerQuestion(totalMinutes, questionCount) {
  return Math.floor((totalMinutes - 10) / (questionCount || 1));
}

/**
 * Собрать план-конспект. cfg:
 *   subject      — «по тактической подготовке» (для шапки)
 *   dateTitle    — ««01» июня 2026 г.» (учебная дата на титульнике)
 *   themeNum, lessonNum — номера темы и занятия (цифры)
 *   theme        — тема без слова «Тема №»
 *   lesson       — занятие без слова «Занятие №»
 *   goal         — текст после «Цели: »
 *   questions    — [строка, ...] учебные вопросы (титульник)
 *   totalMin     — 50 или 100
 *   introText, finalText, questionTexts[] — содержание
 *   approver     — { post, rank, name } (пост без «Врио/командира…», напр. «Врио командира роты»)
 *   approveDate  — ««___» июня 2026 г.»
 *   filename     — имя .docx
 */
async function build(cfg) {
  const children = [];

  // ===== ШАПКА =====
  children.push(par([r("УТВЕРЖДАЮ")], { align: AlignmentType.CENTER, indent: 4111 }));
  children.push(par([r(APPROVER[cfg.approver].post)], { indent: 4111 }));
  children.push(par([r(APPROVER[cfg.approver].rank)], { indent: 4111 }));
  children.push(par([r(APPROVER[cfg.approver].name)], { align: AlignmentType.RIGHT, indent: 4111 }));
  children.push(par([r(cfg.approveDate)], { indent: 4111 }));

  children.push(par([r("")]));
  children.push(par([r("")]));
  children.push(par([r("")]));
  children.push(par([r("")]));

  children.push(par([r("ПЛАН-КОНСПЕКТ", { size: BIG, bold: true })], { align: AlignmentType.CENTER }));
  children.push(par([r("проведения занятия " + cfg.subject + " ", { bold: true })], { align: AlignmentType.CENTER }));
  children.push(par([r("с личным составом " + SQUAD[cfg.squad], { bold: true })], { align: AlignmentType.CENTER }));
  children.push(par([r(cfg.dateTitle)], { align: AlignmentType.CENTER }));

  children.push(par([r("")]));

  children.push(par([r("Тема №" + (cfg.themeNum || 1) + ": ", { bold: true }), r("«" + cfg.theme + "»")]));
  children.push(par([r("Занятие №" + (cfg.lessonNum || 1) + ": ", { bold: true }), r("«" + cfg.lesson + "»")]));
  children.push(labelPar("Цели: ", cfg.goal));

  children.push(par([r("Учебные вопросы:", { bold: true })]));
  cfg.questions.forEach((q) => {
    children.push(new Paragraph({
      numbering: { reference: "questions", level: 0 },
      spacing: { after: 0, line: 240, lineRule: "auto" },
      children: [r(q)],
    }));
  });

  const tq = timePerQuestion(cfg.totalMin, cfg.questions.length);
  children.push(labelPar("Время: ", cfg.totalMin + " мин."));
  children.push(labelPar("Место: ", "КИиД"));
  children.push(labelPar("Руководства и пособия: ", "План-конспект"));
  children.push(labelPar("Материальное обеспечение: ", "План-конспект"));

  // ===== ХОД ЗАНЯТИЯ =====
  children.push(par([r("ХОД ЗАНЯТИЯ", { bold: true })], { align: AlignmentType.CENTER, pageBreakBefore: true }));

  const headerRow = new TableRow({
    tableHeader: true,
    children: [
      cell([par([rt("Учебные", { bold: true })], { align: AlignmentType.CENTER }),
      par([rt("вопросы", { bold: true })], { align: AlignmentType.CENTER })], COLW[0]),
      cell([par([rt("Время", { bold: true })], { align: AlignmentType.CENTER })], COLW[1]),
      cell([par([rt("Действия руководителя", { bold: true })], { align: AlignmentType.CENTER })], COLW[2]),
      cell([par([rt("Действия обучаемых", { bold: true })], { align: AlignmentType.CENTER })], COLW[3]),
    ],
  });

  const introRow = new TableRow({
    children: [
      ccellT(["I.Вводная", "часть"], COLW[0], { bold: true, va: VerticalAlign.CENTER }),
      ccellT(["5", "мин."], COLW[1], { va: VerticalAlign.CENTER }),
      contentCol([{ text: cfg.introText }], COLW[2]),
      traineesCol("Обучаемые занимают места и внимательно слушают руководителя", COLW[3]),
    ],
  });

  const qRows = cfg.questions.map((q, i) => new TableRow({
    children: [
      ccellT([(i === 0 ? "II. Основная часть" : ""), (i + 1) + " учебный вопрос:"].filter(Boolean), COLW[0], { bold: true, va: VerticalAlign.CENTER }),
      ccellT([String(tq), "мин"], COLW[1], { va: VerticalAlign.CENTER }),
      contentCol([{ text: q, bold: true }, { text: cfg.questionTexts[i] }], COLW[2]),
      traineesCol("Внимательно слушают руководителя", COLW[3]),
    ],
  }));

  const finalRow = new TableRow({
    children: [
      ccellT(["III.Заключительная", "часть"], COLW[0], { bold: true, va: VerticalAlign.CENTER }),
      ccellT(["5", "мин."], COLW[1], { va: VerticalAlign.CENTER }),
      contentCol([{ text: cfg.finalText }], COLW[2]),
      traineesCol("Внимательно слушают руководителя", COLW[3]),
    ],
  });

  children.push(new Table({
    width: { size: 10080, type: WidthType.DXA },
    borders: TBL_BORDERS,
    layout: "fixed",
    rows: [headerRow, introRow, ...qRows, finalRow],
  }));

  children.push(par([r("")]));

  children.push(par([r(CREATOR[cfg.creator].post)], { align: AlignmentType.CENTER }));
  CREATOR[cfg.creator].post2 && children.push(par([r(CREATOR[cfg.creator].post2)], { align: AlignmentType.CENTER }));
  children.push(par([r(CREATOR[cfg.creator].rank)], { align: AlignmentType.CENTER }));
  children.push(par([r(CREATOR[cfg.creator].name)], { align: AlignmentType.RIGHT }));
  children.push(par([r(cfg.approveDate)]));

  const doc = new Document({
    creator: "Frosty",
    title: "План-конспект " + cfg.filename,
    styles: { default: { document: { run: { font: FONT, size: SZ } } } },
    numbering: {
      config: [
        {
          reference: "questions",
          levels: [
            { level: 0, format: "decimal", text: "%1.", alignment: AlignmentType.START },
          ],
        },
      ],
    },
    sections: [
      {
        properties: {
          page: {
            size: { width: 11906, height: 16838 },
            margin: { top: 1134, right: 850, bottom: 1134, left: 1134 },
          },
        },
        children,
      },
    ],
  });

  const buf = await Packer.toBuffer(doc);
  const outPath = cfg.filename;
  if (cfg.writeToDisk !== false) {
    fs.writeFileSync(outPath, buf);
    console.log("wrote " + outPath);
  }
  return { filename: outPath, buffer: buf };
}

module.exports = { build, parseCfgText, FONT };