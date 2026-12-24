const $ = (selector, root = document) => root.querySelector(selector);
const $$ = (selector, root = document) => [...root.querySelectorAll(selector)];

const model = { step: 1, stage: "新房准备装修", spaces: new Set(["衣柜"]), budgetQuick: "" };
let toastTimer;
let pickedFile = null;
const toastNode = $("#toast");

function toast(message) {
  toastNode.textContent = message;
  toastNode.classList.add("show");
  window.clearTimeout(toastTimer);
  toastTimer = window.setTimeout(() => toastNode.classList.remove("show"), 2700);
}

function setStep(step) {
  model.step = step;
  $$(".form-page").forEach(page => {
    const active = Number(page.dataset.page) === step;
    page.hidden = !active;
    page.classList.toggle("active", active);
  });
  $("#formControls").hidden = step === 3;
  $("#progressFill").style.width = `${step * 100 / 3}%`;
  $("#progressLabel").textContent = `0${step} / 03`;
  $("#backBtn").disabled = step === 1;
  $("#nextBtn").innerHTML = step === 2
    ? '生成我的需求初稿 <span aria-hidden="true">↗</span>'
    : '继续填写 <span aria-hidden="true">→</span>';
  $$("#stepList li").forEach(item => {
    const number = Number(item.dataset.step);
    item.classList.toggle("current", number === step);
    item.classList.toggle("done", number < step);
    $(".step-state", item).textContent = number === step ? "→" : number < step ? "✓" : `0${number}`;
  });
}

function setError(step, message) {
  $(`#error${step}`).textContent = message;
}

function validate(step) {
  const area = Number($("#area").value);
  if (step === 1 && (!Number.isFinite(area) || area < 20 || area > 1000)) {
    setError(1, "请填一个 20–1,000 平方米之间的大概面积。量过尺寸后再细算也可以。");
    $("#area").focus();
    return false;
  }
  setError(step, "");
  return true;
}

function areaText() {
  const value = Number($("#area").value);
  return new Intl.NumberFormat("zh-CN", { maximumFractionDigits: 0 }).format(value);
}

function roomText() {
  const rooms = Number($("#rooms").value);
  const halls = Number($("#halls").value);
  return `${rooms >= 5 ? "五室及以上" : `${rooms}室`}${halls >= 3 ? "、三厅及以上" : `${halls}厅`}`;
}

function budgetText() {
  const raw = Number($("#budget").value);
  if (model.budgetQuick) return model.budgetQuick;
  if (!raw) return "想先听听建议";
  if (raw >= 10000) return `${(raw / 10000).toLocaleString("zh-CN", { maximumFractionDigits: 1 })} 万元左右`;
  return `${raw.toLocaleString("zh-CN")} 元左右`;
}

function fillResult() {
  $("#resultHome").textContent = `${areaText()}㎡ · ${roomText()}`;
  $("#resultStage").textContent = model.stage;
  $("#resultSpaces").textContent = [...model.spaces].join("、");
  $("#resultStyle").textContent = $("#style").value;
  $("#resultBudget").textContent = budgetText();
  const spaces = [...model.spaces];
  const meaningfulBudget = Number($("#budget").value) > 0;
  const priorities = spaces.length > 1
    ? `你勾选了 ${spaces.join("、")}。建议先逐个确认每个空间的量尺范围，再把柜体、柜门、五金、安装等项目拆开写。`
    : `你目前先考虑 ${spaces[0]}。下次沟通可以补上内部尺寸、日常怎么使用，以及需要哪些柜体和五金。`;
  const budget = meaningfulBudget
    ? `全屋定制的预算预期是${budgetText()}，先确认这笔预算是仅算柜体，还是也包含五金、设计、运输和安装。`
    : "还没确定预算也可以。先让量尺与空间配置落下来，再看每个选项对应的范围和费用。";
  $("#resultNext").textContent = `${priorities} ${budget}`;
}

function summaryText() {
  return [
    "千禾全屋定制 · 我的预算规划需求",
    `房屋：${areaText()}㎡，${roomText()}`,
    `目前进度：${model.stage}`,
    `计划定制：${[...model.spaces].join("、")}`,
    `偏爱风格：${$("#style").value}`,
    `全屋定制预算预期：${budgetText()}`,
    "待确认：材料具体型号、计价面积与单位、柜体柜门五金、运输安装范围和报价有效期。",
    "这是需求整理初稿，不是 AI 单价估算或正式报价。"
  ].join("\n");
}

function escapeHTML(value) {
  return String(value).replace(/[&<>"']/g, ch => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[ch]);
}

async function copyText(text) {
  try {
    await navigator.clipboard.writeText(text);
    return true;
  } catch {
    const field = document.createElement("textarea");
    field.value = text;
    field.setAttribute("readonly", "");
    field.style.cssText = "position:fixed;left:-9999px;top:0;opacity:0";
    document.body.append(field);
    field.select();
    const success = document.execCommand("copy");
    field.remove();
    return success;
  }
}

function readZipEntries(buffer) {
  const view = new DataView(buffer);
  let end = -1;
  for (let at = view.byteLength - 22; at >= Math.max(0, view.byteLength - 65558); at--) {
    if (view.getUint32(at, true) === 0x06054b50) { end = at; break; }
  }
  if (end < 0) throw new Error("这份文件不是可识别的 Word / Excel 文档，请另存为 .docx 或 .xlsx 再试。");
  const count = view.getUint16(end + 10, true);
  let cursor = view.getUint32(end + 16, true);
  const decoder = new TextDecoder("utf-8");
  const entries = new Map();
  for (let index = 0; index < count; index++) {
    if (view.getUint32(cursor, true) !== 0x02014b50) throw new Error("文件压缩目录无法识别。");
    const flags = view.getUint16(cursor + 8, true);
    const method = view.getUint16(cursor + 10, true);
    const compressedSize = view.getUint32(cursor + 20, true);
    const nameLength = view.getUint16(cursor + 28, true);
    const extraLength = view.getUint16(cursor + 30, true);
    const commentLength = view.getUint16(cursor + 32, true);
    const localOffset = view.getUint32(cursor + 42, true);
    const name = decoder.decode(new Uint8Array(buffer, cursor + 46, nameLength));
    entries.set(name, async () => {
      const start = localOffset + 30 + view.getUint16(localOffset + 26, true) + view.getUint16(localOffset + 28, true);
      const raw = buffer.slice(start, start + compressedSize);
      if (method === 0) return raw;
      if (method !== 8 || typeof DecompressionStream === "undefined") throw new Error("当前浏览器不能打开这份压缩格式。请另存为 PDF、CSV 或文本后重试。");
      try {
        const stream = new Blob([raw]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
        return await new Response(stream).arrayBuffer();
      } catch {
        throw new Error("文档解压失败，请重新保存文件后重试。");
      }
    });
    cursor += 46 + nameLength + extraLength + commentLength;
  }
  return entries;
}

const xmlParser = new DOMParser();
function extractWordXML(xml) {
  const doc = xmlParser.parseFromString(xml, "application/xml");
  if (doc.querySelector("parsererror")) throw new Error("Word 文档内容无法识别。");
  const paragraphs = [...doc.getElementsByTagNameNS("*", "p")].map(paragraph => {
    return [...paragraph.getElementsByTagNameNS("*", "t")].map(node => node.textContent || "").join("");
  }).filter(Boolean);
  return paragraphs.join("\n");
}

async function docxText(buffer) {
  const entries = readZipEntries(buffer);
  const read = entries.get("word/document.xml");
  if (!read) throw new Error("未找到 Word 正文。请另存为 .docx 格式后再试。");
  const xml = new TextDecoder().decode(await read());
  return extractWordXML(xml);
}

async function xlsxText(buffer) {
  const entries = readZipEntries(buffer);
  const dec = new TextDecoder();
  const sharedRead = entries.get("xl/sharedStrings.xml");
  const shared = sharedRead
    ? [...xmlParser.parseFromString(dec.decode(await sharedRead()), "application/xml").getElementsByTagNameNS("*", "si")]
      .map(si => [...si.getElementsByTagNameNS("*", "t")].map(t => t.textContent || "").join(""))
    : [];
  let firstSheetName = "";
  const workbookRead = entries.get("xl/workbook.xml");
  const relationsRead = entries.get("xl/_rels/workbook.xml.rels");
  if (workbookRead && relationsRead) {
    const workbook = xmlParser.parseFromString(dec.decode(await workbookRead()), "application/xml");
    const relations = xmlParser.parseFromString(dec.decode(await relationsRead()), "application/xml");
    const firstSheet = workbook.getElementsByTagNameNS("*", "sheet")[0];
    const relId = firstSheet?.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
    const relation = [...relations.getElementsByTagNameNS("*", "Relationship")] .find(item => item.getAttribute("Id") === relId);
    const target = relation?.getAttribute("Target");
    if (target) {
      const parts = (target.startsWith("/") ? target.slice(1) : `xl/${target}`).split("/");
      const resolved = [];
      for (const part of parts) {
        if (!part || part === ".") continue;
        if (part === "..") resolved.pop(); else resolved.push(part);
      }
      firstSheetName = resolved.join("/");
    }
  }
  if (!firstSheetName) {
    firstSheetName = [...entries.keys()].filter(name => /^xl\/worksheets\/sheet\d+\.xml$/.test(name)).sort()[0] || "";
  }
  if (!firstSheetName || !entries.has(firstSheetName)) throw new Error("这份表格里没有可读的工作表。请另存为 .xlsx 或 .csv 再试。");
  const first = xmlParser.parseFromString(dec.decode(await entries.get(firstSheetName)()), "application/xml");
  return [...first.getElementsByTagNameNS("*", "row")].map(row => {
    return [...row.getElementsByTagNameNS("*", "c")].map(cell => {
      const type = cell.getAttribute("t");
      const value = cell.getElementsByTagNameNS("*", "v")[0]?.textContent || "";
      if (type === "s") return shared[Number(value)] || "";
      if (type === "inlineStr") return [...cell.getElementsByTagNameNS("*", "t")].map(t => t.textContent || "").join("");
      return value;
    }).filter(Boolean).join(" | ");
  }).filter(Boolean).join("\n");
}

async function pdfText(buffer) {
  const assetsUrl = new URL("assets/", import.meta.url);
  const pdfjs = await import(new URL("pdf.mjs", assetsUrl));
  pdfjs.GlobalWorkerOptions.workerSrc = new URL("pdf.worker.min.mjs", assetsUrl).href;
  const doc = await pdfjs.getDocument({ data: new Uint8Array(buffer), useSystemFonts: true }).promise;
  const output = [];
  for (let pageNum = 1; pageNum <= Math.min(doc.numPages, 40); pageNum++) {
    const page = await doc.getPage(pageNum);
    const content = await page.getTextContent();
    const pieces = content.items.filter(item => "str" in item).map(item => item.str);
    output.push(pieces.join(" "));
  }
  return output.join("\n");
}

async function fileText(file) {
  const ext = file.name.split(".").pop()?.toLowerCase();
  const buffer = await file.arrayBuffer();
  if (ext === "pdf") return pdfText(buffer);
  if (ext === "docx") return docxText(buffer);
  if (ext === "xlsx") return xlsxText(buffer);
  return new TextDecoder("utf-8", { fatal: false }).decode(buffer);
}

const checklist = [
  { key: "scope", title: "项目范围与包含项", groups: ["范围", "包含", "包含项目", "规格", "清单", "套餐", "范围说明", "面积", "总价", "单价", "投影", "展开"], question: "这份清单包含哪些空间与柜体？是否另有柜门、抽屉、异形或灯带未写在总价里？" },
  { key: "measure", title: "计价面积与计量单位", groups: ["投影面积", "展开面积", "延米", "米", "平方米", "平米", "计价方式", "计价面积", "结算面积", "计量单位"], question: "这里按投影面积、展开面积、延米还是其他口径算？复尺后面积怎么确认，变更如何计费？" },
  { key: "material", title: "板材的品牌、系列与型号", groups: ["板材", "基材", "颗粒板", "多层板", "生态板", "欧松板", "实木", "enf", "f4星", "检测", "环保"], question: "具体是哪家、哪个系列和型号？能否在合同和清单写一致，并提供这款板材对应的检测资料？" },
  { key: "finish", title: "柜体与门板配置", groups: ["柜体", "柜门", "门板", "封边", "背板", "厚度", "饰面", "工艺", "拉手", "见光板", "同色"], question: "柜体、门板、背板和封边分别是什么配置和工艺？报价里的“含柜体”是否也含门板？" },
  { key: "hardware", title: "五金品牌、型号和数量", groups: ["五金", "铰链", "导轨", "抽屉", "拉篮", "反弹器", "拉手", "缓冲", "海蒂诗", "百隆", "品牌"], question: "铰链、导轨、抽屉和拉篮分别用什么品牌与型号？数量、升级价格和质保范围怎样写进清单？" },
  { key: "delivery", title: "运输、安装与验收", groups: ["运输", "运费", "配送", "送货", "安装", "收口", "调试", "上楼", "验收", "清运", "安装费"], question: "运输上楼、安装收口、现场保护和验收是否包含？安装费另算的话按什么标准计费？" },
  { key: "extras", title: "可能额外收费的项目", groups: ["增项", "另计", "另算", "不含", "不包含", "拆旧", "打孔", "墙面", "水电", "搬运", "上楼", "辅料", "清运", "开孔", "保护", "偏远", "现场", "异形"], question: "哪些情况会增加费用？测量不准确、墙体不平、异形处理、开孔或现场搬运，是否分别写出触发条件和单价？" },
  { key: "service", title: "付款、工期与售后说明", groups: ["定金", "尾款", "付款", "退款", "生产周期", "交付时间", "工期", "质保", "保修", "售后", "验收", "合同", "有效期", "响应", "天"], question: "付款节点、预计生产与安装时间、报价有效期、验收流程和质保责任是什么？建议把承诺范围和起算时间写清楚。" }
];

function normalizedSlice(text) {
  return text.toLocaleLowerCase("zh-CN").replace(/\s+/g, " ").trim();
}

function findPriceLines(text) {
  const money = /(?:¥|￥)\s*\d[\d,]*(?:\.\d+)?|\d[\d,]*(?:\.\d+)?\s*(?:人民币|元|万元|万|千)(?:\s*(?:\/|每)\s*(?:平米|平方米|平|㎡|延米|米|套|项))?|\d[\d,]*(?:\.\d+)?\s*每\s*(?:平米|平方米|平|㎡|延米|米|套|项)|(?:单价|合计|总价|总计|金额|报价|预算|小计)\s*[:：=]?\s*\d[\d,]*(?:\.\d+)?/iu;
  return text.split(/\n|(?<=；)|(?<=。)/u).map(line => line.trim()).filter(line => line && money.test(line));
}

function makeReview(text, filename = "") {
  const normalized = normalizedSlice(text);
  if (!normalized) throw new Error("没有读到可识别的文字。扫描版 PDF 和照片暂不能自动识别文字，可以把报价主要内容粘贴到上面的文本框里。");
  const results = checklist.map(item => {
    let matched = false;
    if (item.key === "measure") {
      matched = /(?:投影面积|展开面积|延米|计价面积|计价方式|结算面积)/iu.test(normalized);
    } else if (item.key === "material") {
      matched = /(?:板材|基材)\s*(?::|：|是|为)|(?:具体型号|材料型号|enf|f4星|环保等级|检测报告)/iu.test(normalized);
    } else if (item.key === "finish") {
      const hasCabinet = /柜体/iu.test(normalized);
      const hasDoors = /柜门|门板/iu.test(normalized);
      matched = hasCabinet && hasDoors;
    } else if (item.key === "hardware") {
      matched = /(?:五金|铰链|导轨|拉篮|拉手|抽屉)\s*(?::|：|是|为|另计|另算|另配|含|不含)|(?:国产五金|进口五金|五金品牌)/iu.test(normalized);
    } else if (item.key === "delivery") {
      matched = /(?:运输|送货|运费|安装|安装费|验收)\s*(?::|：|是|为|另计|另算|包含|含|不含)/iu.test(normalized);
    } else if (item.key === "extras") {
      matched = /(?:增项|另计|另算|不含|不包含|含|包含|除外|另收|附加费|单独计)/iu.test(normalized);
    } else if (item.key === "service") {
      matched = /(?:付款|定金|尾款|质保|保修|售后|报价有效|有效期|生产周期|交付时间|安装排期)\s*(?::|：|是|为|共|含)/iu.test(normalized);
    } else {
      matched = /(?:橱柜|衣柜|榻榻米|玄关柜|阳台柜|餐边柜|门墙柜)/iu.test(normalized);
    }
    return { ...item, matched };
  });
  const firstMissing = results.find(item => !item.matched);
  const pricedLines = findPriceLines(text);
  const count = results.filter(item => item.matched).length;
  const estimate = pricedLines.length
    ? `识别到 ${count} 类相关说明，并找到 ${pricedLines.length} 行可能含金额的文字。只作文字定位，不代表核过价。`
    : `识别到 ${results.filter(item => item.matched).length} 类项目描述。暂未找到明确金额，请和对方确认报价总额、计算口径和有效期。`;
  const intro = firstMissing
    ? `先从这份${filename ? `「${escapeHTML(filename)}」` : "报价"}里抓出文字线索。已看到 <strong>${count}/8</strong> 类配置说明。建议优先追问“${escapeHTML(firstMissing.title)}”，没有看到对应描述也请再核对原件。<br>${escapeHTML(estimate)}`
    : `这份内容覆盖了 <strong>${count}/8</strong> 类常见配置说明。再按下方清单核对型号和计价口径。<br>${escapeHTML(estimate)}`;
  const items = results.map((item, i) => {
    const detail = item.matched
      ? `文本里提到了相关内容。对照原件确认是否写了完整范围、具体规格、数量和计算方式。`
      : `这段文字里没找到明确说明。请翻回原报价核对，有些内容可能在附件、脚注或另页。`;
    return `<article class="review-item"><span class="review-number">0${i + 1}</span><div><strong>${escapeHTML(item.title)}${item.matched ? " · 有提及" : " · 建议追问"}</strong><p>${escapeHTML(detail)}<br>可以直接问：${escapeHTML(item.question)}</p></div></article>`;
  }).join("");
  const shareText = [
    "我想逐项确认这份全屋定制报价：",
    ...results.map((item, i) => `${i + 1}. ${item.question}`),
    "这份自查只帮我整理项目，不代表自动判定报价高低或材料合格与否。"
  ].join("\n");
  return { intro, items, shareText };
}

function normalizeNewline(text) {
  return text.replace(/\r\n?/g, "\n").replace(/\n{3,}/g, "\n\n");
}

async function inspectQuote() {
  const button = $("#reviewButton");
  const input = $("#quoteText");
  const error = $("#quoteError");
  let text = input.value.trim();
  error.textContent = "";
  if (pickedFile) {
    button.disabled = true;
    button.innerHTML = "正在本机读取文字… <span aria-hidden=\"true\">↻</span>";
    try {
      const extracted = await fileText(pickedFile);
      if (extracted.trim()) text = text ? `${text}\n${extracted}` : extracted;
      if (!text.trim()) throw new Error("暂时没有读到可识别文字。如果这是扫描版 PDF，请把主要项目粘贴到上面的文字框再试。");
    } catch (failure) {
      error.textContent = failure instanceof Error ? failure.message : "文件无法读取，请试试复制文字内容。";
      button.disabled = false;
      button.innerHTML = '整理这份报价，看看该问什么 <span aria-hidden="true">↗</span>';
      return;
    }
  }
  try {
    const result = makeReview(normalizeNewline(text), pickedFile?.name || "");
    $("#reviewIntro").innerHTML = result.intro;
    $("#reviewList").innerHTML = result.items;
    $("#quoteResults").dataset.shareText = result.shareText;
    $("#quoteEntry").hidden = true;
    $("#quoteResults").hidden = false;
    $("#quoteWindow").scrollIntoView({ behavior: "smooth", block: window.innerWidth < 741 ? "center" : "nearest" });
  } catch (failure) {
    error.textContent = failure instanceof Error ? failure.message : "请检查文本格式后再试。";
  } finally {
    button.disabled = false;
    button.innerHTML = '整理这份报价，看看该问什么 <span aria-hidden="true">↗</span>';
  }
}

function updateFile(file) {
  if (!file) return;
  const ext = file.name.split(".").pop()?.toLowerCase();
  if (!["pdf", "docx", "xlsx", "txt", "csv", "tsv", "md"].includes(ext)) {
    toast("请选 PDF、DOCX、XLSX 或文本/CSV 文件。");
    return;
  }
  if (file.size > 12 * 1024 * 1024) {
    toast("文件最大 12MB。可以先删除照片或另存为较小的文档。");
    return;
  }
  pickedFile = file;
  $("#filePrompt").textContent = "文件已选择，准备在本机读取";
  $("#fileName").textContent = `${file.name} · ${(file.size / 1024 / 1024).toFixed(2)} MB`;
  $("#quoteError").textContent = "";
}

// The entry form intentionally keeps its state only in memory.
$("#nextBtn").addEventListener("click", () => {
  if (!validate(model.step)) return;
  if (model.step === 1) setStep(2);
  else {
    fillResult();
    setStep(3);
  }
});
$("#backBtn").addEventListener("click", () => { if (model.step > 1) setStep(model.step - 1); });
$("#restart").addEventListener("click", () => { setStep(1); $("#area").focus(); });
$("#briefForm").addEventListener("submit", event => { event.preventDefault(); $("#nextBtn").click(); });
$("#area").addEventListener("input", () => setError(1, ""));

$$('[data-group="stage"]').forEach(button => button.addEventListener("click", () => {
  model.stage = button.dataset.value;
  $$('[data-group="stage"]').forEach(choice => {
    const chosen = choice === button;
    choice.classList.toggle("active", chosen);
    choice.setAttribute("aria-pressed", String(chosen));
  });
}));
$$('[data-group="space"]').forEach(button => button.addEventListener("click", () => {
  const space = button.dataset.value;
  if (model.spaces.has(space)) model.spaces.delete(space); else model.spaces.add(space);
  button.classList.toggle("active", model.spaces.has(space));
  button.setAttribute("aria-pressed", String(model.spaces.has(space)));
  setError(2, "");
}));
$$('[data-budget]').forEach(button => button.addEventListener("click", () => {
  const amount = button.dataset.budget;
  $("#budget").value = amount === "0" ? "" : amount;
  model.budgetQuick = button.dataset.budgetLabel || "";
  $$('[data-budget]').forEach(option => option.classList.toggle("active", option === button));
}));
$("#budget").addEventListener("input", () => {
  model.budgetQuick = "";
  $$('[data-budget]').forEach(button => button.classList.remove("active"));
});

$("#copyBrief").addEventListener("click", async () => {
  const copied = await copyText(summaryText());
  toast(copied ? "需求摘要已复制。你可以自己保存或发给设计师。" : "这台设备暂时不能自动复制，请稍后再试。");
});
$("#reviewButton").addEventListener("click", inspectQuote);
$("#uploadButton").addEventListener("click", () => $("#quoteFile").click());
$("#fileDrop").addEventListener("click", event => { if (event.target !== $("#quoteFile") && !event.target.closest("#uploadButton")) $("#quoteFile").click(); });
$("#quoteFile").addEventListener("change", event => updateFile(event.target.files?.[0]));
$("#fileDrop").addEventListener("dragover", event => { event.preventDefault(); $("#fileDrop").classList.add("drag-over"); });
$("#fileDrop").addEventListener("dragleave", () => $("#fileDrop").classList.remove("drag-over"));
$("#fileDrop").addEventListener("drop", event => {
  event.preventDefault();
  $("#fileDrop").classList.remove("drag-over");
  updateFile(event.dataTransfer?.files?.[0]);
});
$("#copyReview").addEventListener("click", async () => {
  const text = $("#quoteResults").dataset.shareText || "";
  toast(await copyText(text) ? "问题清单已复制。" : "这台设备暂时不能自动复制，请稍后再试。");
});
$("#editReview").addEventListener("click", () => {
  $("#quoteResults").hidden = true;
  $("#quoteEntry").hidden = false;
  $("#quoteText").focus();
});
$("#sampleButton").addEventListener("click", () => {
  pickedFile = null;
  $("#filePrompt").textContent = "拖一份文件进来，或点这里选择";
  $("#fileName").textContent = "PDF · Word · Excel/CSV · 文本，最大 12MB";
  $("#quoteText").value = "虚构演示条目：以下不是千禾报价，也不代表任何客户方案。\n主卧衣柜，柜体按已量尺面积计价，尺寸按双方确认的图纸复核。\n板材为颗粒板，品牌和具体型号待写入合同。柜门另计，门板饰面和厚度待确定。\n五金含国产铰链和导轨，但型号、数量和质保范围待确认。\n报价未注明运输、上楼、安装和验收是否包含。\n付款节点与报价有效期以正式书面文件为准。";
  $("#quoteError").textContent = "";
  $("#quoteEntry").hidden = false;
  $("#quoteResults").hidden = true;
  $("#quoteText").focus();
  toast("已填入虚构演示条目，可以试用检查功能。");
});

const menu = $("#menuBtn");
const mobileNav = $("#mobileNav");
function closeMenu() {
  mobileNav.hidden = true;
  menu.setAttribute("aria-expanded", "false");
  menu.setAttribute("aria-label", "展开菜单");
  document.body.classList.remove("menu-open");
}
menu.addEventListener("click", () => {
  const shouldOpen = mobileNav.hidden;
  mobileNav.hidden = !shouldOpen;
  menu.setAttribute("aria-expanded", String(shouldOpen));
  menu.setAttribute("aria-label", shouldOpen ? "收起菜单" : "展开菜单");
  document.body.classList.toggle("menu-open", shouldOpen);
});
$$("#mobileNav a").forEach(link => link.addEventListener("click", closeMenu));
document.addEventListener("keydown", event => { if (event.key === "Escape") closeMenu(); });
window.matchMedia("(min-width: 741px)").addEventListener("change", event => { if (event.matches) closeMenu(); });

