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
  headFontFace: "Times New Roman",
  bodyFontFace: "Times New Roman",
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
  pres.title = "Сестринский уход при заболеваниях органов кроветворения у детей";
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
  s.addText("Сестринский уход при заболеваниях органов кроветворения у детей", { x: 0.6, y: 1.2, w: 5.4, h: 2.4, fontFace: THEME.headFontFace, fontSize: 30, bold: true, color: C.background1, valign: "top", margin: 0, isTextBox: true });
  s.addText([
    { text: "Выполнил(а): студент(ка) группы ____  ________________", options: { breakLine: true } },
    { text: "Руководитель: Шарифова Лайла Видади кызы", options: { breakLine: true } },
    { text: "КрасГМУ им. проф. В.Ф. Войно-Ясенецкого, Фармацевтический колледж · Красноярск, 2026" },
  ], { x: 0.6, y: 4.0, w: 8.8, h: 1.1, fontSize: 13, color: C.background1, paraSpaceAfter: 4, margin: 0, isTextBox: true });
  s.addNotes("Здравствуйте! Тема моей работы: «Сестринский уход при заболеваниях органов кроветворения у детей».");

  // 2. Актуальность + цель
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Введение" });
  s.addText("Актуальность и цель работы", { placeholder: "title" });
  const stats = [
    ["40 %", "детей 6–59 месяцев в мире страдают анемией (ВОЗ)"],
    ["89,3 %", "случаев ЖДА — дети 0–14 лет"],
    ["≈ 4", "ребёнка из 100 000 заболевают острым лейкозом"],
    ["80–100", "новых случаев рака у детей в год в Красноярском крае"],
  ];
  stats.forEach(([n, l], i) => {
    const x = 0.5 + i * 2.3;
    card(s, x, 1.25, 2.1, 2.1, "stat card " + (i + 1));
    s.addText(n, { x: x + 0.15, y: 1.4, w: 1.8, h: 0.75, fontFace: THEME.headFontFace, fontSize: 32, bold: true, color: C.accent1, margin: 0, isTextBox: true });
    s.addText(l, { x: x + 0.15, y: 2.2, w: 1.8, h: 1.05, fontSize: 14, color: C.text1, valign: "top", margin: 0, isTextBox: true });
  });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y: 3.6, w: 9, h: 1.4, rectRadius: 0.12, fill: { color: C.text2 }, line: { color: C.text2 }, objectName: "goal card" });
  s.addText([
    { text: "Цель: ", options: { bold: true, color: C.accent5 } },
    { text: "изучить особенности сестринского ухода при заболеваниях органов кроветворения у детей.", options: { color: C.background1, breakLine: true } },
    { text: "План: ", options: { bold: true, color: C.accent5 } },
    { text: "общие сведения → примеры болезней (ЖДА, лейкоз, геморрагические диатезы) → сестринский уход.", options: { color: C.background1 } },
  ], { x: 0.75, y: 3.7, w: 8.5, h: 1.2, fontSize: 15, valign: "middle", paraSpaceAfter: 6, margin: 0, isTextBox: true });
  src(s, "Источники: ВОЗ (2023); клин. рекомендации «ОЛЛ» (2024); презентация к лекции № 6");
  s.addNotes("Заболевания крови часто встречаются у детей. Анемией страдает около половины детей в мире. 89,3 % случаев железодефицитной анемии — это дети до 14 лет. В Красноярском крае каждый год выявляют 80–100 новых случаев рака у детей, чаще всего это болезни крови. Геморрагическими диатезами в мире страдают около 5 миллионов человек. Цель моей работы — изучить особенности организации сестринского процесса при работе с детьми с патологией органов кроветворения. Сначала я расскажу об этой патологии в общем, потом приведу три примера болезней, а в конце расскажу о сестринском процессе.");

  // 3. Общее
  pres.addSection({ title: "Общие сведения" });
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Общие сведения" });
  s.addText("Заболевания органов кроветворения", { placeholder: "title" });
  card(s, 0.5, 1.25, 3.7, 3.0, "general card");
  s.addText([
    { text: "Кроветворение до рождения", options: { bold: true, color: C.text2, fontSize: 16, breakLine: true } },
    { text: "с 19-го дня — мегалобластический период", options: { bullet: true, breakLine: true } },
    { text: "с 6 недель — печёночный", options: { bullet: true, breakLine: true } },
    { text: "с 4–5 месяцев — костномозговой", options: { bullet: true, breakLine: true } },
    { text: "После рождения — красный костный мозг. Нормы крови зависят от возраста." },
  ], { x: 0.7, y: 1.4, w: 3.3, h: 2.75, fontSize: 14, color: C.text1, valign: "top", margin: 0, isTextBox: true });
  const groups = [
    ["FaTint", "Анемии", "мало эритроцитов и гемоглобина"],
    ["FaDna", "Гемобластозы (лейкоз)", "опухоль кроветворной ткани"],
    ["FaBandAid", "Геморрагические диатезы", "склонность к кровотечениям"],
  ];
  s.addText("Три группы болезней", { x: 4.5, y: 1.25, w: 5, h: 0.4, fontSize: 16, bold: true, color: C.text2, margin: 0, isTextBox: true });
  for (let i = 0; i < groups.length; i++) {
    const y = 1.75 + i * 0.85;
    await circleIcon(s, 4.5, y, 0.65, groups[i][0], "group " + i);
    s.addText([
      { text: groups[i][1], options: { bold: true, color: C.text1, fontSize: 15, breakLine: true } },
      { text: groups[i][2], options: { color: C.text1, fontSize: 14 } },
    ], { x: 5.3, y: y - 0.02, w: 4.2, h: 0.7, valign: "middle", margin: 0, isTextBox: true });
  }
  s.addText([
    { text: "Общие признаки: ", options: { bold: true, color: C.accent1 } },
    { text: "бледность, слабость, кровоточивость, частые инфекции. Болезни длятся долго." },
  ], { x: 0.5, y: 4.45, w: 9, h: 0.5, fontSize: 14, color: C.text1, margin: 0, isTextBox: true });
  src(s, "Источники: учебный материал «Сестринский уход при заболеваниях органов кроветворения у детей»; лекция № 6");
  s.addNotes("Сначала общие сведения. До рождения кроветворение проходит три периода: с 19-го дня — мегалобластический, с 6 недель — печёночный, с 4–5 месяцев — костномозговой. После рождения главный орган кроветворения — красный костный мозг. Нормы крови у детей зависят от возраста. Болезни органов кроветворения делят на три группы: анемии — когда мало эритроцитов и гемоглобина; гемобластозы, например лейкоз, — это опухоль кроветворной ткани; и геморрагические диатезы — склонность к кровотечениям. Общие признаки — бледность, слабость, кровоточивость, частые инфекции. Эти болезни длятся долго.");

  // 4. Пример 1: ЖДА
  pres.addSection({ title: "Примеры" });
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Примеры" });
  s.addText("Пример 1. Анемия (ЖДА)", { placeholder: "title" });
  s.addImage({ data: await crop("a22.jpg", 150, 0, 800, 700), x: 0.5, y: 1.3, w: 3.0, h: 2.63, rounding: true, objectName: "anemia smear", altText: "Мазок крови при анемии" });
  s.addText("Мазок крови: эритроциты разного размера и формы", { x: 0.5, y: 4.05, w: 3.0, h: 0.5, fontSize: 11, italic: true, color: C.accent4, margin: 0, isTextBox: true });
  card(s, 3.85, 1.25, 5.65, 0.95, "def card");
  s.addText("Мало железа в организме → плохо образуются гемоглобин и эритроциты. Анемия: Hb < 110 г/л до 5 лет, < 115 г/л в 6–11 лет.", { x: 4.05, y: 1.3, w: 5.25, h: 0.85, fontSize: 14, color: C.text1, valign: "middle", margin: 0, isTextBox: true });
  s.addText([
    { text: "Причины", options: { bold: true, color: C.text2, fontSize: 15, breakLine: true } },
    { text: "до рождения: анемия у мамы, недоношенность", options: { bullet: true, breakLine: true } },
    { text: "в родах: кровопотеря", options: { bullet: true, breakLine: true } },
    { text: "после: коровье молоко, поздний прикорм, кровотечения", options: { bullet: true } },
  ], { x: 3.85, y: 2.4, w: 2.75, h: 2.3, fontSize: 14, color: C.text1, valign: "top", paraSpaceAfter: 3, margin: 0, isTextBox: true });
  s.addText([
    { text: "Признаки", options: { bold: true, color: C.text2, fontSize: 15, breakLine: true } },
    { text: "бледность, симптом Филатова", options: { bullet: true, breakLine: true } },
    { text: "слабость, утомляемость", options: { bullet: true, breakLine: true } },
    { text: "ломкие волосы и ногти", options: { bullet: true, breakLine: true } },
    { text: "плохой аппетит", options: { bullet: true } },
  ], { x: 6.75, y: 2.4, w: 2.75, h: 2.3, fontSize: 14, color: C.text1, valign: "top", paraSpaceAfter: 3, margin: 0, isTextBox: true });
  src(s, "Источники: клин. рекомендации «ЖДА» (2021); учебный материал гр. 306; лекция № 6");
  s.addNotes("Первый пример — железодефицитная анемия, самая частая анемия у детей. В организме мало железа, поэтому плохо образуются гемоглобин и эритроциты. Анемию ставят, если гемоглобин ниже 110 г/л у детей до 5 лет и ниже 115 г/л в 6–11 лет. Причины бывают до рождения — анемия у мамы, недоношенность; в родах — кровопотеря; после рождения — кормление коровьим молоком, поздний прикорм, кровотечения. Признаки: бледность, симптом Филатова — бледные мочки ушей на свет, слабость, ломкие волосы и ногти, плохой аппетит. На фото — мазок крови: эритроциты разного размера и формы.");

  // 5. Пример 2: Лейкоз
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Примеры" });
  s.addText("Пример 2. Лейкоз", { placeholder: "title" });
  s.addImage({ data: await crop("a39.jpg", 0, 60, 1100, 765), x: 0.5, y: 1.25, w: 4.0, h: 2.78, objectName: "leukemia symptoms", altText: "Симптомы лейкоза" });
  card(s, 4.8, 1.25, 4.7, 0.95, "def card");
  s.addText("Злокачественная болезнь кроветворной ткани. Начинается в костном мозге, потом поражает другие органы.", { x: 5.0, y: 1.3, w: 4.3, h: 0.85, fontSize: 14, color: C.text1, valign: "middle", margin: 0, isTextBox: true });
  const syn = [
    ["Анемический", "бледность, слабость"],
    ["Костно-суставной", "боли в костях"],
    ["Пролиферативный", "большие печень, селезёнка, лимфоузлы"],
    ["Геморрагический", "кровотечения, синяки"],
  ];
  syn.forEach((t, i) => {
    const col = i % 2, row = Math.floor(i / 2);
    const x = 4.8 + col * 2.4, y = 2.4 + row * 1.05;
    card(s, x, y, 2.3, 0.9, "syn " + i);
    s.addText([
      { text: t[0], options: { bold: true, color: C.text2, fontSize: 14, breakLine: true } },
      { text: t[1], options: { fontSize: 12, color: C.text1 } },
    ], { x: x + 0.12, y: y + 0.05, w: 2.06, h: 0.8, valign: "middle", margin: 0, isTextBox: true });
  });
  s.addText("Диагноз: бласты в крови; в костном мозге — больше 25 % бластов", { x: 0.5, y: 4.2, w: 4.0, h: 0.6, fontSize: 13, bold: true, color: C.accent1, margin: 0, isTextBox: true });
  src(s, "Источники: клин. рекомендации «ОЛЛ у детей» (2020); лекция № 6");
  s.addNotes("Второй пример — лейкоз. Это злокачественная болезнь кроветворной ткани. Она начинается в костном мозге, а потом поражает другие органы. У ребёнка четыре синдрома: анемический — бледность и слабость; костно-суставной — боли в костях; пролиферативный — увеличены печень, селезёнка и лимфоузлы; геморрагический — кровотечения и синяки. Диагноз ставят по анализу крови и пункции костного мозга: если бластов больше 25 %, это острый лейкоз.");

  // 6. Пример 3: Геморрагические диатезы
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Примеры" });
  s.addText("Пример 3. Геморрагические диатезы", { placeholder: "title" });
  const H = { bold: true, color: C.background1, fill: { color: C.text2 }, fontSize: 13, valign: "middle" };
  const R = (t, o = {}) => ({ text: t, options: Object.assign({ fontSize: 12, color: C.text1, valign: "middle" }, o) });
  const rows = [
    [{ text: "", options: H }, { text: "Васкулит", options: H }, { text: "Тромбоцито-пения (ТП)", options: H }, { text: "Гемофилия А", options: H }],
    [R("Что поражено", { bold: true }), R("стенка сосудов"), R("тромбоцитов мало"), R("нет VIII фактора")],
    [R("Причина", { bold: true }), R("инфекция, аллергия"), R("антитела против тромбоцитов"), R("наследственная, болеют мальчики")],
    [R("Признаки", { bold: true }), R("симметричная сыпь на ногах, боли в животе"), R("синяки разного цвета, кровь из носа"), R("гематомы, кровь в суставах")],
  ];
  s.addTable(rows, { x: 0.5, y: 1.25, w: 6.2, colW: [1.15, 1.65, 1.7, 1.7], border: { type: "solid", pt: 0.75, color: "E9C7CD" }, fill: { color: C.background1 }, margin: 0.06, objectName: "diatheses table" });
  s.addImage({ data: await crop("b25.jpg", 700, 0, 400, 825), x: 7.0, y: 1.25, w: 1.2, h: 2.48, objectName: "leopard skin", altText: "Симптом шкуры леопарда" });
  s.addImage({ data: await crop("b38.jpg", 0, 0, 780, 575), x: 8.3, y: 1.25, w: 1.2, h: 0.88, objectName: "hemarthrosis", altText: "Гемартроз коленного сустава" });
  s.addText("«Шкура леопарда» при ТП и гемартроз при гемофилии", { x: 7.0, y: 3.85, w: 2.5, h: 0.6, fontSize: 11, italic: true, color: C.accent4, margin: 0, isTextBox: true });
  s.addText("Общее: склонность к повторным кровотечениям и кровоизлияниям", { x: 0.5, y: 4.55, w: 9, h: 0.4, fontSize: 14, bold: true, color: C.accent1, margin: 0, isTextBox: true });
  src(s, "Источники: лекция № 16; презентация к лекции № 16");
  s.addNotes("Третий пример — геморрагические диатезы. Это болезни, при которых ребёнок легко кровоточит. При геморрагическом васкулите поражается стенка сосудов, причина — инфекция и аллергия, сыпь симметричная, на ногах, бывают боли в животе. При тромбоцитопенической пурпуре мало тромбоцитов: синяки разного цвета — симптом «шкуры леопарда» — и кровотечения из носа. Гемофилия — наследственная болезнь мальчиков, не хватает восьмого фактора свёртывания, бывают гематомы и кровь в суставах.");

  // 7. Сестринский процесс
  pres.addSection({ title: "Сестринский процесс" });
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Сестринский процесс" });
  s.addText("Сестринский процесс: 5 этапов", { placeholder: "title" });
  const steps = [
    ["FaSearch", "Обследование", "жалобы, осмотр, пульс, АД, t°"],
    ["FaClipboardList", "Диагностика", "проблемы пациента"],
    ["FaBullseye", "Планирование", "цели и план ухода"],
    ["FaHandsHelping", "Реализация", "сестринские вмешательства"],
    ["FaCheckCircle", "Оценка", "достигнута ли цель"],
  ];
  for (let i = 0; i < steps.length; i++) {
    const [ic, h, d] = steps[i];
    const x = 0.5 + i * 1.85;
    await circleIcon(s, x + 0.5, 1.2, 0.7, ic, "step " + (i + 1));
    if (i < 4) s.addShape(pres.shapes.LINE, { x: x + 1.3, y: 1.55, w: 0.95, h: 0, line: { color: C.accent3, width: 2, endArrowType: "triangle" }, objectName: "arrow " + (i + 1) });
    s.addText(`${i + 1}. ${h}`, { x, y: 2.0, w: 1.7, h: 0.4, fontSize: 14, bold: true, color: C.text2, align: "center", margin: 0, isTextBox: true });
    s.addText(d, { x, y: 2.4, w: 1.7, h: 0.6, fontSize: 12, color: C.text1, align: "center", valign: "top", margin: 0, isTextBox: true });
  }
  card(s, 0.5, 3.3, 4.4, 1.35, "real problems");
  s.addText([
    { text: "Настоящие проблемы", options: { bold: true, color: C.text2, fontSize: 15, breakLine: true } },
    { text: "слабость, бледность, кровотечения, боль, страх ребёнка и родителей" },
  ], { x: 0.7, y: 3.4, w: 4.0, h: 1.15, fontSize: 14, color: C.text1, valign: "top", margin: 0, isTextBox: true });
  card(s, 5.1, 3.3, 4.4, 1.35, "potential problems");
  s.addText([
    { text: "Потенциальные проблемы", options: { bold: true, color: C.text2, fontSize: 15, breakLine: true } },
    { text: "инфекции, большая кровопотеря, анемия, геморрагический шок, отставание в развитии" },
  ], { x: 5.3, y: 3.4, w: 4.0, h: 1.15, fontSize: 14, color: C.text1, valign: "top", margin: 0, isTextBox: true });
  src(s, "Источник: Педиатрия / под ред. М. Ю. Рыкова, И. С. Долгополова, 2023");
  s.addNotes("Теперь о сестринском процессе. Это метод работы медсестры, он состоит из пяти этапов: обследование, диагностика — то есть выявление проблем, планирование, реализация и оценка. При болезнях крови у ребёнка есть общие проблемы. Настоящие: слабость, бледность, кровотечения, боль, страх ребёнка и родителей. Потенциальные: инфекции, большая кровопотеря, анемия, геморрагический шок, отставание в развитии.");

  // 8. Уход по заболеваниям
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Сестринский процесс" });
  s.addText("Сестринский уход: главное", { placeholder: "title" });
  const care = [
    ["FaAppleAlt", "ЖДА", ["режим дня, прогулки", "железо до еды, с соком, не с молоком", "питание: мясо, печень, гречка", "наблюдение 1 год"]],
    ["FaShieldAlt", "Лейкоз", ["асептика, бокс, уборка 3 раза в день", "мягкий уход за кожей и ртом", "цитостатики: шкаф, респиратор", "поддержка семьи"]],
    ["FaBandAid", "Диатезы", ["профилактика травм", "нельзя в/м уколы и аспирин", "постельный режим при кровотечении", "умение остановить кровотечение"]],
  ];
  for (let i = 0; i < care.length; i++) {
    const x = 0.5 + i * 3.05;
    card(s, x, 1.25, 2.9, 3.1, "care " + i);
    await circleIcon(s, x + 0.2, 1.4, 0.6, care[i][0], "care icon " + i);
    s.addText(care[i][1], { x: x + 0.95, y: 1.45, w: 1.8, h: 0.5, fontSize: 18, bold: true, color: C.text2, valign: "middle", margin: 0, isTextBox: true });
    s.addText(care[i][2].map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < 3 } })), { x: x + 0.2, y: 2.2, w: 2.55, h: 2.05, fontSize: 13, color: C.text1, valign: "top", paraSpaceAfter: 4, margin: 0, isTextBox: true });
  }
  s.addText([
    { text: "Для всех: ", options: { bold: true, color: C.accent1 } },
    { text: "обучение семьи. Я составил(а) памятки: «Приём препаратов железа» и «Ребёнок с гемофилией»." },
  ], { x: 0.5, y: 4.5, w: 9, h: 0.5, fontSize: 14, color: C.text1, margin: 0, isTextBox: true });
  src(s, "Источники: лекции № 6 и № 16; методические указания (тема 13)");
  s.addNotes("Для каждой болезни у сестринского ухода есть свои особенности. При железодефицитной анемии: режим дня и прогулки, правильный приём железа — до еды, с соком, не запивать молоком, питание с мясом и печенью, наблюдение один год. При лейкозе: асептика, бокс, уборка три раза в день, бережный уход за кожей и ртом, безопасная работа с цитостатиками и поддержка семьи. При геморрагических диатезах: профилактика травм, нельзя внутримышечные уколы и аспирин, постельный режим при кровотечении. Для всех болезней важно обучение семьи. Я составил(а) две памятки для родителей.");

  // 9. Носовое кровотечение
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Сестринский процесс" });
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

  // 10. Выводы + литература
  pres.addSection({ title: "Заключение" });
  s = pres.addSlide({ masterName: "TITLE_DARK", sectionTitle: "Заключение" });
  s.addText("Выводы", { x: 0.5, y: 0.35, w: 5, h: 0.6, fontFace: THEME.headFontFace, fontSize: 30, bold: true, color: C.background1, margin: 0, isTextBox: true });
  const vy = [
    "Болезни крови у детей: анемии, лейкоз, геморрагические диатезы",
    "У каждой болезни свои особенности ухода",
    "Медсестра работает по этапам сестринского процесса",
    "Главное — предупредить осложнения и научить семью",
  ];
  s.addText(vy.map((t, i) => ({ text: t, options: { bullet: { type: "number" }, breakLine: i < vy.length - 1 } })), { x: 0.5, y: 1.1, w: 4.9, h: 2.9, fontSize: 15, color: C.background1, paraSpaceAfter: 8, valign: "top", margin: 0, isTextBox: true });
  s.addText("Спасибо за внимание!", { x: 0.5, y: 4.4, w: 4.9, h: 0.6, fontFace: THEME.headFontFace, fontSize: 24, bold: true, color: C.accent5, margin: 0, isTextBox: true });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 5.7, y: 0.35, w: 3.8, h: 4.85, rectRadius: 0.12, fill: { color: "8E1A2C" }, line: { color: "8E1A2C" }, objectName: "literature card" });
  s.addText("Литература", { x: 5.9, y: 0.5, w: 3.4, h: 0.4, fontSize: 15, bold: true, color: C.accent5, margin: 0, isTextBox: true });
  const lit = [
    "Педиатрия : учебник / под ред. М. Ю. Рыкова, И. С. Долгополова. — М., 2023.",
    "Колпикова А. Г. и др. Сборник манипуляций по педиатрии. — СПб., 2024.",
    "Пономарева Л. А., Старикова С. М. Сестринский уход в педиатрии. — СПб., 2024.",
        "Лекции № 6 и № 16, презентации. — Красноярск : КрасГМУ, 2026.",
    "Методические указания, тема 13 / сост. Н. Л. Филенкова, Н. В. Фукалова. — 2023.",
    "Сестринский уход при заболеваниях органов кроветворения у детей : учебный материал, гр. 306. — 2020.",
    "Клинические рекомендации МЗ РФ: «ЖДА» (2021), «ОЛЛ» (2024); ВОЗ: Anaemia (2023).",
  ];
  s.addText(lit.map((t, i) => ({ text: t, options: { bullet: { type: "number" }, breakLine: i < lit.length - 1 } })), { x: 5.9, y: 1.0, w: 3.45, h: 4.05, fontSize: 11, color: C.background1, paraSpaceAfter: 4, valign: "top", margin: 0, isTextBox: true });
  s.addNotes("Выводы. Болезни органов кроветворения у детей — это анемии, лейкоз и геморрагические диатезы. У каждой болезни свои особенности ухода. Медсестра работает по этапам сестринского процесса. Главное — предупредить осложнения и научить семью ухаживать за ребёнком. Спасибо за внимание! Готов(а) ответить на ваши вопросы.");

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("written", OUT);
})();
