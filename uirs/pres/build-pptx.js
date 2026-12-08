const pptxgen = require("pptxgenjs");
const React = require("react");
const RDS = require("react-dom/server");
const sharp = require("sharp");
const fa = require("react-icons/fa");
const path = require("path");
const { applyTheme } = require("/root/.claude/skills/synced/17dca9c0-5094-4e43-8cac-6b8bbe6f2b6b_ec31d81a-465c-42de-ae7e-9951f1ec21f8/pptx/scripts/apply_theme.js");

const DIR = "/home/user/https-shop4764.wordpress.com-/uirs/pres";
const OUT = path.join(DIR, "Prezentaciya-UIRS-krovetvorenie.pptx");

const THEME = {
  name: "Кровь",
  headFontFace: "Cambria",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "1F1A1C", lt1: "FFFFFF", dk2: "7A0E1E", lt2: "F7EEF0",
    accent1: "A3122A", accent2: "2F3C7E", accent3: "D98A97", accent4: "5B6475",
    accent5: "E9C7CD", accent6: "2E7D5B", hlink: "2F3C7E", folHlink: "6D2E46",
  },
};
const HEX = { red: "A3122A", dark: "7A0E1E", pale: "F7EEF0", navy: "2F3C7E", white: "FFFFFF", text: "1F1A1C", grey: "5B6475" };

async function icon(name, color) {
  const svg = RDS.renderToStaticMarkup(React.createElement(fa[name], { color: "#" + color, size: 256 }));
  const buf = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}
async function crop(file, l, t, w, h) {
  const buf = await sharp(path.join(DIR, file)).extract({ left: l, top: t, width: w, height: h }).jpeg({ quality: 85 }).toBuffer();
  return "image/jpeg;base64," + buf.toString("base64");
}

(async () => {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_16x9";
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  pres.title = "Сестринский процесс при патологии органов кроветворения у детей";
  const C = pres.SchemeColor;

  pres.defineSlideMaster({
    title: "TITLE_DARK",
    background: { color: C.text2 },
    objects: [],
  });
  pres.defineSlideMaster({
    title: "CONTENT",
    background: { color: C.background1 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.5, y: 0.25, w: 9, h: 0.75, fontFace: THEME.headFontFace, fontSize: 30, bold: true, color: C.text2, valign: "middle", margin: 0 }, text: "" } },
    ],
    slideNumber: { x: 9.2, y: 5.2, w: 0.5, h: 0.3, fontSize: 10, color: C.accent5 },
  });

  const card = (s, x, y, w, h, name) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, {
    x, y, w, h, rectRadius: 0.12, fill: { color: C.background2 }, line: { color: C.background2 }, objectName: name,
  });
  const circleIcon = async (s, x, y, d, ic, name) => {
    s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: C.accent1 }, line: { color: C.accent1 }, objectName: name + " circle" });
    s.addImage({ data: await icon(ic, "FFFFFF"), x: x + d * 0.25, y: y + d * 0.25, w: d * 0.5, h: d * 0.5, objectName: name + " icon", altText: "" });
  };
  const src = (s, t) => s.addText(t, { x: 0.5, y: 5.2, w: 8.4, h: 0.3, fontSize: 10, italic: true, color: C.accent4, margin: 0, isTextBox: true, objectName: "source" });

  // 1. Title
  pres.addSection({ title: "Введение" });
  let s = pres.addSlide({ masterName: "TITLE_DARK", sectionTitle: "Введение" });
  s.addImage({ data: await crop("a22.jpg", 150, 0, 800, 700), x: 6.2, y: 0.9, w: 3.3, h: 2.89, rounding: true, objectName: "blood smear", altText: "Мазок крови при анемии" });
  s.addText("Учебно-исследовательская работа", { x: 0.6, y: 0.7, w: 5.4, h: 0.4, fontSize: 14, color: C.accent5, charSpacing: 2, margin: 0, isTextBox: true });
  s.addText("Особенности организации сестринского процесса при работе с детьми с патологией органов кроветворения", { x: 0.6, y: 1.2, w: 5.4, h: 2.4, fontFace: THEME.headFontFace, fontSize: 26, bold: true, color: C.background1, valign: "top", margin: 0, isTextBox: true });
  s.addText([
    { text: "Выполнил(а): студент(ка) группы ____  ________________", options: { breakLine: true } },
    { text: "Руководитель: преподаватель Фукалова Н.В.", options: { breakLine: true } },
    { text: "КрасГМУ им. проф. В.Ф. Войно-Ясенецкого, Фармацевтический колледж · Красноярск, 2026" },
  ], { x: 0.6, y: 4.0, w: 8.8, h: 1.1, fontSize: 13, color: C.background1, paraSpaceAfter: 4, margin: 0, isTextBox: true });
  s.addNotes("Здравствуйте! Тема моей работы: «Особенности организации сестринского процесса при работе с детьми с патологией органов кроветворения».");

  // 2. Актуальность
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Введение" });
  s.addText("Актуальность темы", { placeholder: "title" });
  const stats = [
    ["50 %", "детей в мире страдают анемией"],
    ["89,3 %", "случаев ЖДА — дети 0–14 лет"],
    ["80–100", "новых случаев рака у детей в год в Красноярском крае"],
    ["5 млн", "человек в мире с геморрагическими диатезами"],
  ];
  stats.forEach(([n, l], i) => {
    const x = 0.5 + i * 2.3;
    card(s, x, 1.35, 2.1, 2.6, "stat card " + (i + 1));
    s.addText(n, { x: x + 0.15, y: 1.55, w: 1.8, h: 0.9, fontFace: THEME.headFontFace, fontSize: 34, bold: true, color: C.accent1, margin: 0, isTextBox: true });
    s.addText(l, { x: x + 0.15, y: 2.5, w: 1.8, h: 1.3, fontSize: 14, color: C.text1, valign: "top", margin: 0, isTextBox: true });
  });
  s.addText("Болезни крови длятся долго. Медсестра всё время рядом с ребёнком: наблюдает, выполняет назначения, предупреждает осложнения и учит родителей.", { x: 0.5, y: 4.2, w: 9, h: 0.8, fontSize: 15, color: C.text1, margin: 0, isTextBox: true });
  src(s, "Источники: лекция № 6, презентации к лекциям № 6 и № 16, методические указания (тема 13)");
  s.addNotes("Заболевания крови часто встречаются у детей. Анемией страдает около половины детей в мире. 89,3 % всех случаев железодефицитной анемии — это дети до 14 лет. В Красноярском крае каждый год выявляют 80–100 новых случаев рака у детей, чаще всего это гемобластозы. Геморрагическими диатезами в мире страдают около 5 миллионов человек. Эти болезни длятся долго, и медсестра всё время рядом с ребёнком. Поэтому её работа очень важна.");

  // 3. Цель и задачи
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Введение" });
  s.addText("Цель и задачи работы", { placeholder: "title" });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y: 1.3, w: 3.6, h: 3.7, rectRadius: 0.12, fill: { color: C.text2 }, line: { color: C.text2 }, objectName: "goal card" });
  s.addText([
    { text: "Цель", options: { bold: true, fontSize: 18, color: C.accent5, breakLine: true } },
    { text: "изучить особенности организации сестринского процесса при работе с детьми с патологией органов кроветворения", options: { fontSize: 15, color: C.background1, breakLine: true } },
    { text: " ", options: { fontSize: 8, breakLine: true } },
    { text: "Объект: ", options: { bold: true, fontSize: 14, color: C.accent5 } },
    { text: "сестринский процесс при заболеваниях крови у детей", options: { fontSize: 14, color: C.background1 } },
  ], { x: 0.75, y: 1.5, w: 3.1, h: 3.3, valign: "top", margin: 0, isTextBox: true });
  const tasks = [
    "Изучить особенности кроветворения у детей",
    "Изучить ЖДА, лейкоз и геморрагические диатезы",
    "Выявить проблемы пациентов",
    "Описать особенности ухода",
    "Разобрать ситуационную задачу",
    "Составить памятки для родителей",
  ];
  tasks.forEach((t, i) => {
    const y = 1.3 + i * 0.62;
    s.addShape(pres.shapes.OVAL, { x: 4.5, y: y + 0.04, w: 0.42, h: 0.42, fill: { color: C.accent1 }, line: { color: C.accent1 }, objectName: "task num " + (i + 1) });
    s.addText(String(i + 1), { x: 4.5, y: y + 0.04, w: 0.42, h: 0.42, fontSize: 14, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true });
    s.addText(t, { x: 5.1, y, w: 4.4, h: 0.5, fontSize: 15, color: C.text1, valign: "middle", margin: 0, isTextBox: true });
  });
  s.addNotes("Цель работы — изучить особенности организации сестринского процесса при работе с детьми с патологией органов кроветворения. Для этого я поставил(а) шесть задач: изучить особенности кроветворения у детей; изучить три группы болезней — железодефицитную анемию, лейкоз и геморрагические диатезы; выявить проблемы пациентов; описать особенности ухода; разобрать ситуационную задачу и составить памятки для родителей.");

  // 4. Сестринский процесс
  pres.addSection({ title: "Основная часть" });
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Основная часть" });
  s.addText("Сестринский процесс: 5 этапов", { placeholder: "title" });
  const steps = [
    ["FaSearch", "Обследование", "жалобы, анамнез, осмотр, пульс, АД, ЧДД, t°"],
    ["FaClipboardList", "Диагностика", "нарушенные потребности и проблемы пациента"],
    ["FaBullseye", "Планирование", "краткосрочные и долгосрочные цели, план ухода"],
    ["FaHandsHelping", "Реализация", "выполнение сестринских вмешательств"],
    ["FaCheckCircle", "Оценка", "достигнута ли цель, нужно ли менять план"],
  ];
  for (let i = 0; i < steps.length; i++) {
    const [ic, h, d] = steps[i];
    const x = 0.5 + i * 1.85;
    await circleIcon(s, x + 0.45, 1.45, 0.8, ic, "step " + (i + 1));
    if (i < 4) s.addShape(pres.shapes.LINE, { x: x + 1.35, y: 1.85, w: 0.85, h: 0, line: { color: C.accent3, width: 2, endArrowType: "triangle" }, objectName: "arrow " + (i + 1) });
    s.addText(`${i + 1}. ${h}`, { x, y: 2.4, w: 1.7, h: 0.45, fontSize: 15, bold: true, color: C.text2, align: "center", margin: 0, isTextBox: true });
    s.addText(d, { x, y: 2.9, w: 1.7, h: 1.2, fontSize: 13, color: C.text1, align: "center", valign: "top", margin: 0, isTextBox: true });
  }
  card(s, 0.5, 4.25, 9, 0.75, "family card");
  s.addText("В педиатрии медсестра работает не только с ребёнком, но и с родителями: они должны уметь ухаживать за ребёнком дома.", { x: 0.7, y: 4.3, w: 8.6, h: 0.65, fontSize: 14, color: C.text1, valign: "middle", margin: 0, isTextBox: true });
  src(s, "Источник: Педиатрия / под ред. М. Ю. Рыкова, И. С. Долгополова, 2023");
  s.addNotes("Сестринский процесс — это метод организации работы медсестры. Он состоит из пяти этапов: обследование, сестринская диагностика, то есть выявление проблем, планирование, реализация плана и оценка результатов. В педиатрии важно работать не только с ребёнком, но и с его родителями.");

  // 5. ЖДА
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Основная часть" });
  s.addText("Железодефицитная анемия", { placeholder: "title" });
  s.addImage({ data: await crop("a22.jpg", 150, 0, 800, 700), x: 0.5, y: 1.3, w: 3.2, h: 2.8, rounding: true, objectName: "anemia smear", altText: "Мазок крови при анемии: анизоцитоз и пойкилоцитоз" });
  s.addText("Мазок крови: эритроциты разного размера и формы", { x: 0.5, y: 4.2, w: 3.2, h: 0.5, fontSize: 11, italic: true, color: C.accent4, margin: 0, isTextBox: true });
  card(s, 4.0, 1.3, 5.5, 1.05, "problems card");
  s.addText([
    { text: "Проблемы ребёнка: ", options: { bold: true, color: C.text2 } },
    { text: "слабость, утомляемость, бледность, плохой аппетит, раздражительность" },
  ], { x: 4.2, y: 1.35, w: 5.1, h: 0.95, fontSize: 14, color: C.text1, valign: "middle", margin: 0, isTextBox: true });
  const jda = [
    ["FaSun", "Режим, сон, прогулки на свежем воздухе"],
    ["FaPills", "Железо до еды, с соком или витамином С; не запивать молоком"],
    ["FaAppleAlt", "Питание: мясо, печень, желток, гречка, яблоки"],
    ["FaChalkboardTeacher", "Обучение мамы, диспансерное наблюдение 1 год"],
  ];
  for (let i = 0; i < jda.length; i++) {
    const y = 2.55 + i * 0.62;
    await circleIcon(s, 4.0, y, 0.48, jda[i][0], "jda " + i);
    s.addText(jda[i][1], { x: 4.65, y, w: 4.85, h: 0.48, fontSize: 14, color: C.text1, valign: "middle", margin: 0, isTextBox: true });
  }
  src(s, "Источники: лекция № 6; презентация к лекции № 6");
  s.addNotes("Самая частая анемия у детей — железодефицитная. Это болезнь, при которой мало железа в крови, костном мозге и депо, поэтому плохо образуются гемоглобин и эритроциты. Основные проблемы ребёнка — слабость, утомляемость, бледность, плохой аппетит. Медсестра организует режим дня и прогулки. Она правильно даёт препараты железа: до еды, с соком или витамином С, нельзя запивать молоком. Медсестра учит маму правильно кормить ребёнка продуктами, богатыми железом. Диспансерное наблюдение длится один год.");

  // 6. Лейкоз
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Основная часть" });
  s.addText("Лейкоз: особенности ухода", { placeholder: "title" });
  const lk = [
    ["FaShieldAlt", "Асептика", "бокс, бактерицидные лампы, уборка 3 раза в день"],
    ["FaHandHoldingHeart", "Кожа", "мягкая губка, без горячей ванны, бельё каждый день"],
    ["FaTooth", "Полость рта", "полоскание утром и после каждой еды, без щётки при кровоточивости"],
    ["FaUtensils", "Питание", "высококалорийное, белка в 1,5 раза больше"],
    ["FaFlask", "Цитостатики", "вытяжной шкаф, респиратор, перчатки"],
    ["FaUsers", "Семья", "поддержка, шкала боли, обучение родителей"],
  ];
  for (let i = 0; i < lk.length; i++) {
    const col = i % 2, row = Math.floor(i / 2);
    const x = 0.5 + col * 3.05, y = 1.3 + row * 1.25;
    card(s, x, y, 2.9, 1.1, "leuk card " + i);
    await circleIcon(s, x + 0.15, y + 0.22, 0.6, lk[i][0], "leuk " + i);
    s.addText([
      { text: lk[i][1], options: { bold: true, color: C.text2, fontSize: 14, breakLine: true } },
      { text: lk[i][2], options: { fontSize: 11, color: C.text1 } },
    ], { x: x + 0.9, y: y + 0.08, w: 1.9, h: 0.95, valign: "middle", margin: 0, isTextBox: true });
  }
  s.addImage({ data: await crop("a51.jpg", 140, 0, 820, 825), x: 6.75, y: 1.3, w: 2.75, h: 2.77, rounding: true, objectName: "nurse cytostatics", altText: "Медсестра разводит цитостатики в вытяжном шкафу" });
  s.addText("Главная проблема — риск инфекции: иммунитет снижен", { x: 6.75, y: 4.15, w: 2.75, h: 0.75, fontSize: 13, bold: true, color: C.accent1, margin: 0, isTextBox: true });
  src(s, "Источники: лекция № 6; презентация к лекции № 6");
  s.addNotes("Лейкоз — злокачественное заболевание кроветворной ткани. У ребёнка снижен иммунитет, поэтому главная проблема — риск инфекции. Медсестра создаёт асептические условия: бокс с бактерицидными лампами, влажная уборка три раза в день. Уход за кожей бережный: мягкая губка, нельзя горячую ванну. Полость рта полощут утром и после каждой еды. Питание высококалорийное. При работе с цитостатиками медсестра защищает себя: вытяжной шкаф, респиратор, перчатки. И очень важно поддерживать семью ребёнка.");

  // 7. Геморрагические диатезы
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Основная часть" });
  s.addText("Геморрагические диатезы", { placeholder: "title" });
  const H = { bold: true, color: C.background1, fill: { color: C.text2 }, fontSize: 13, valign: "middle" };
  const R = (t, o = {}) => ({ text: t, options: Object.assign({ fontSize: 12, color: C.text1, valign: "middle" }, o) });
  const rows = [
    [{ text: "", options: H }, { text: "Васкулит", options: H }, { text: "Тромбоцито-пения (ТП)", options: H }, { text: "Гемофилия А", options: H }],
    [R("Звено", { bold: true }), R("сосуды"), R("тромбоциты"), R("VIII фактор")],
    [R("Сыпь", { bold: true }), R("симметричная, на ногах"), R("несимметричная, «шкура леопарда»"), R("гематомы, кровь в суставах")],
    [R("Уход", { bold: true }), R("строгий постельный режим, гипоаллергенная диета"), R("постельный режим, нельзя аспирин"), R("антитравматический режим, нельзя в/м уколы")],
  ];
  s.addTable(rows, { x: 0.5, y: 1.3, w: 6.2, colW: [1.0, 1.7, 1.75, 1.75], border: { type: "solid", pt: 0.75, color: "E9C7CD" }, fill: { color: C.background1 }, margin: 0.06, objectName: "diatheses table" });
  s.addImage({ data: await crop("b25.jpg", 700, 0, 400, 825), x: 7.1, y: 1.3, w: 1.15, h: 2.38, rounding: false, objectName: "leopard skin", altText: "Симптом шкуры леопарда" });
  s.addImage({ data: await crop("b38.jpg", 0, 0, 780, 575), x: 8.35, y: 1.3, w: 1.15, h: 0.85, objectName: "hemarthrosis", altText: "Гемартроз коленного сустава" });
  s.addText("«Шкура леопарда» при ТП и гемартроз при гемофилии", { x: 7.1, y: 3.8, w: 2.4, h: 0.7, fontSize: 11, italic: true, color: C.accent4, margin: 0, isTextBox: true });
  src(s, "Источники: лекция № 16; презентация к лекции № 16");
  s.addNotes("Геморрагические диатезы — это болезни, при которых ребёнок легко кровоточит. Я рассмотрел(а) три болезни. При геморрагическом васкулите поражаются сосуды, сыпь симметричная, на ногах. Нужен строгий постельный режим и гипоаллергенная диета. При тромбоцитопенической пурпуре мало тромбоцитов, сыпь разного цвета — симптом «шкуры леопарда», нельзя давать аспирин. При гемофилии не хватает восьмого фактора свёртывания, бывают кровоизлияния в суставы. Главное в уходе — профилактика травм и запрет внутримышечных уколов.");

  // 8. Носовое кровотечение
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Основная часть" });
  s.addText("Помощь при носовом кровотечении", { placeholder: "title" });
  s.addImage({ data: await crop("b33.jpg", 135, 85, 830, 740), x: 0.5, y: 1.3, w: 3.0, h: 2.67, rounding: true, objectName: "nosebleed", altText: "Носовое кровотечение у ребёнка" });
  s.addText("Самое частое кровотечение при диатезах", { x: 0.5, y: 4.1, w: 3.0, h: 0.5, fontSize: 11, italic: true, color: C.accent4, margin: 0, isTextBox: true });
  const nb = [
    "Успокоить, усадить, голову вперёд",
    "Прижать крыло носа к перегородке",
    "Холод на переносицу",
    "Турунда с 3 % перекисью водорода",
    "Нет эффекта — лёд на затылок",
    "Измерить пульс и АД",
    "Дать прохладную воду",
    "Более 10 минут — вызвать врача",
  ];
  nb.forEach((t, i) => {
    const col = Math.floor(i / 4), row = i % 4;
    const x = 3.85 + col * 2.9, y = 1.3 + row * 0.85;
    s.addShape(pres.shapes.OVAL, { x, y: y + 0.08, w: 0.45, h: 0.45, fill: { color: C.accent1 }, line: { color: C.accent1 }, objectName: "nb num " + (i + 1) });
    s.addText(String(i + 1), { x, y: y + 0.08, w: 0.45, h: 0.45, fontSize: 14, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true });
    s.addText(nb[i], { x: x + 0.55, y, w: 2.2, h: 0.62, fontSize: 13, color: C.text1, valign: "middle", margin: 0, isTextBox: true });
  });
  s.addText([
    { text: "Нельзя: ", options: { bold: true, color: C.accent1 } },
    { text: "запрокидывать голову назад — кровь попадёт в горло" },
  ], { x: 3.85, y: 4.75, w: 5.65, h: 0.35, fontSize: 13, color: C.text1, margin: 0, isTextBox: true });
  src(s, "Источник: методические указания к практическому занятию, тема 13");
  s.addNotes("При всех геморрагических диатезах часто бывает носовое кровотечение. Медсестра должна уметь его остановить. Нужно успокоить ребёнка, усадить и наклонить голову вперёд. Прижать крыло носа к перегородке, положить холод на переносицу. Ввести турунду с перекисью водорода. Если не помогает — положить лёд на затылок. Измерить пульс и давление, дать попить прохладной воды. Если кровотечение не останавливается больше десяти минут — вызвать врача. Голову назад запрокидывать нельзя.");

  // 9. Выводы
  pres.addSection({ title: "Заключение" });
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Заключение" });
  s.addText("Выводы", { placeholder: "title" });
  const vy = [
    ["FaTint", "Нормы крови у детей зависят от возраста — медсестра должна их знать"],
    ["FaAppleAlt", "ЖДА: режим, питание и правильный приём железа"],
    ["FaShieldAlt", "Лейкоз: асептика, бережный уход, безопасность с цитостатиками"],
    ["FaBandAid", "Диатезы: профилактика травм, нет в/м уколов, остановка кровотечения"],
    ["FaChalkboardTeacher", "Обучение семьи — главная часть сестринского процесса"],
  ];
  for (let i = 0; i < vy.length; i++) {
    const y = 1.25 + i * 0.76;
    card(s, 0.5, y, 9, 0.64, "concl card " + i);
    await circleIcon(s, 0.62, y + 0.07, 0.5, vy[i][0], "concl " + i);
    s.addText(vy[i][1], { x: 1.3, y, w: 8.0, h: 0.64, fontSize: 15, color: C.text1, valign: "middle", margin: 0, isTextBox: true });
  }
  s.addNotes("Выводы. Первое: нормы крови у детей зависят от возраста, медсестра должна их знать. Второе: при железодефицитной анемии главное — режим, питание и правильный приём железа. Третье: при лейкозе — асептика, бережный уход и безопасная работа с цитостатиками. Четвёртое: при геморрагических диатезах — профилактика травм, запрет внутримышечных уколов и умение остановить кровотечение. И главное: эти болезни длятся долго, поэтому медсестра должна учить ребёнка и родителей. Для родителей я составил(а) две памятки: о приёме препаратов железа и о жизни с гемофилией.");

  // 10. Литература + спасибо
  s = pres.addSlide({ masterName: "TITLE_DARK", sectionTitle: "Заключение" });
  s.addText("Спасибо за внимание!", { x: 0.6, y: 0.5, w: 8.8, h: 0.9, fontFace: THEME.headFontFace, fontSize: 36, bold: true, color: C.background1, margin: 0, isTextBox: true });
  s.addText("Литература", { x: 0.6, y: 1.65, w: 8.8, h: 0.4, fontSize: 16, bold: true, color: C.accent5, margin: 0, isTextBox: true });
  const lit = [
    "Педиатрия : учебник / под ред. М. Ю. Рыкова, И. С. Долгополова. — М. : ГЭОТАР-Медиа, 2023.",
    "Колпикова А. Г. и др. Сборник манипуляций по педиатрии. — СПб. : Лань, 2024.",
    "Пономарева Л. А., Старикова С. М. Сестринский уход в педиатрии. Тестовые задания и ситуационные задачи. — СПб. : Лань, 2024.",
    "Поликлиническая и неотложная педиатрия / под ред. А. С. Калмыкова. — М. : ГЭОТАР-Медиа, 2023.",
    "Фукалова Н. В. Лекции № 6 и № 16, презентации к лекциям. — Красноярск : КрасГМУ, 2026.",
    "Методические указания к практическим занятиям, Раздел 2. Сестринский уход в педиатрии / сост. Н. Л. Филенкова, Н. В. Фукалова. — Красноярск, 2023.",
  ];
  s.addText(lit.map((t, i) => ({ text: t, options: { bullet: { type: "number" }, breakLine: i < lit.length - 1 } })), { x: 0.6, y: 2.1, w: 8.8, h: 3.1, fontSize: 12, color: C.background1, paraSpaceAfter: 4, valign: "top", margin: 0, isTextBox: true });
  s.addNotes("Спасибо за внимание! Готов(а) ответить на ваши вопросы.");

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("written", OUT);
})();
