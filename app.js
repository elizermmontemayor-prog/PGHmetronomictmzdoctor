const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

const templates = {
  protocol: { path: "public/templates/metronomic-tmz-protocol.docx", embeddedKey: "protocol" },
  endorsement: { path: "public/templates/metronomic-tmz-chemo-endorsement.docx", embeddedKey: "endorsement" },
  letters: { path: "public/templates/dswd-pcso-lstb-jl-letters.docx", embeddedKey: "letters" },
};

const filenames = {
  protocol: "Metronomic TMZ_protocol_generated.docx",
  endorsement: "Metronomic TMZ_Chemo endorsement_generated.docx",
  letters: "DSWD, PCSO, LSTB, JL Letters_generated.docx",
};

const regimens = {
  "7on7off": { label: "7 days on / 7 days off", days: "Day 1-7 and Day 15-21", windows: [[0, 7], [14, 7]] },
  "21on7off": { label: "21 days on / 7 days off", days: "Day 1-21", windows: [[0, 21]] },
  daily: { label: "Daily", days: "Day 1-28", windows: [[0, 28]] },
};
const presets = {
  ucsf: { doseBasis: 150, timing: "7on7off", cycles: 12 },
  rtog: { doseBasis: 100, timing: "21on7off", cycles: 12 },
  rescue: { doseBasis: 50, timing: "daily", cycles: 12 },
};
let selectedProtocol = null;

const form = document.querySelector("#tmzForm");
const statusEl = document.querySelector("#status");
const unitState = {
  weight: "kg",
  height: "cm",
};

const $ = (id) => document.querySelector(id);

function parseNumber(value) {
  const num = Number(value);
  return Number.isFinite(num) ? num : 0;
}

function todayIso() {
  const now = new Date();
  return new Date(now.getTime() - now.getTimezoneOffset() * 60000).toISOString().slice(0, 10);
}

function localIsoDate(date) {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, "0");
  const day = String(date.getDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
}

function escapeFilePart(value) {
  return String(value || "patient").replace(/[\\/:*?"<>|]+/g, "").replace(/\s+/g, " ").trim() || "patient";
}

function formatDate(value) {
  if (!value) return "";
  const date = new Date(`${value}T00:00:00`);
  return date.toLocaleDateString("en-US", { month: "long", day: "numeric", year: "numeric" });
}

function addDays(isoDate, days) {
  const date = new Date(`${isoDate}T00:00:00`);
  date.setDate(date.getDate() + days);
  return localIsoDate(date);
}

function formatRange(startIso, days) {
  const endIso = addDays(startIso, days - 1);
  return `${formatDate(startIso)} to ${formatDate(endIso)}`;
}

function formatIntakeWindow(startIso, days) {
  return `Take TMZ for ${days} days: ${formatRange(startIso, days)}`;
}

function currency(value) {
  return `Php ${Number(value || 0).toLocaleString("en-US", {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  })}`;
}

function nearestTwenty(value) {
  // Round to the nearest 20 mg; exact midpoints go to the lower dose.
  return Math.max(20, Math.ceil(value / 20 - 0.5) * 20);
}

function duBoisBsa(heightCm, weightKg) {
  if (!heightCm || !weightKg) return 0;
  return 0.007184 * heightCm ** 0.725 * weightKg ** 0.425;
}

function getWeightKg() {
  if (unitState.weight === "lbs") return parseNumber($("#weight-lbs").value) * 0.45359237;
  return parseNumber($("#weight-kg").value);
}

function getHeightCm() {
  if (unitState.height === "ftin") {
    return (parseNumber($("#height-ft").value) * 12 + parseNumber($("#height-in").value)) * 2.54;
  }
  return parseNumber($("#height-cm").value);
}

function buildData() {
  const fd = new FormData(form);
  const height = getHeightCm();
  const weight = getWeightKg();
  const bsa = duBoisBsa(height, weight);
  const doseBasis = parseNumber(fd.get("doseBasis"));
  const cycles = Math.max(1, Math.floor(parseNumber(fd.get("cycles")) || 1));
  const timing = String(fd.get("timing"));
  const regimen = regimens[timing];
  const daysPerCycle = regimen.windows.reduce((total, window) => total + window[1], 0);
  const assistanceCycles = Math.min(2, cycles);
  const dose = nearestTwenty(bsa * doseBasis);
  const cap100Daily = Math.floor(dose / 100);
  const cap20Daily = Math.round((dose - cap100Daily * 100) / 20);
  const treatmentDays = cycles * daysPerCycle;
  const treatmentDays2 = assistanceCycles * daysPerCycle;
  const caps100Total = cap100Daily * treatmentDays;
  const caps20Total = cap20Daily * treatmentDays;
  const caps100TwoCycles = cap100Daily * treatmentDays2;
  const caps20TwoCycles = cap20Daily * treatmentDays2;
  const price100 = Number(fd.get("price100") || 0);
  const price20 = Number(fd.get("price20") || 0);
  const pack100 = Math.max(1, parseNumber($("#pack-100").value) || 5);
  const pack20 = Math.max(1, parseNumber($("#pack-20").value) || 5);
  const cost100 = Math.ceil(caps100Total / pack100) * price100;
  const cost20 = Math.ceil(caps20Total / pack20) * price20;
  const totalCost = cost100 + cost20;
  const sex = String(fd.get("sex") || "").trim();
  const sexAbbr = sex ? sex[0].toUpperCase() : "";
  const ageSex = `${fd.get("age")}/${sexAbbr}`;
  const adjustmentCycle = parseNumber(fd.get("adjustmentCycle"));
  const adjustmentDate = String(fd.get("adjustmentDate") || "");
  const hasAdjustment = Boolean(adjustmentCycle && adjustmentDate);

  return {
    patientName: String(fd.get("patientName") || "").trim(),
    age: String(fd.get("age") || "").trim(),
    sex,
    ageSex,
    diagnosis: String(fd.get("diagnosis") || "").trim(),
    address: String(fd.get("address") || "").trim(),
    caseNumber: String(fd.get("caseNumber") || "").trim(),
    contactNumber: String(fd.get("contactNumber") || "").trim(),
    height,
    weight,
    bsa,
    startDate: String(fd.get("startDate") || todayIso()),
    dateReferred: String(fd.get("dateReferred") || todayIso()),
    letterDate: String(fd.get("letterDate") || todayIso()),
    adjustmentCycle,
    adjustmentDate,
    hasAdjustment,
    doseBasis, cycles, timing, regimen, assistanceCycles,
    dose,
    doseLine: `${dose} mg`,
    cap100Daily,
    cap20Daily,
    cap100Text: `${cap100Daily} cap${cap100Daily === 1 ? "" : "s"}`,
    cap20Text: `${cap20Daily} cap${cap20Daily === 1 ? "" : "s"}`,
    treatmentDays,
    caps100Total,
    caps20Total,
    caps100TwoCycles,
    caps20TwoCycles,
    price100,
    price20,
    pack100,
    pack20,
    cost100,
    cost20,
    totalCost,
  };
}

function updatePreview() {
  syncAdjustmentCycles();
  syncPresetHighlight();
  const data = buildData();
  $("#metric-regimen").textContent = data.regimen.label;
  $("#dose-basis").textContent = `${data.doseBasis} mg/m²`;
  const bsaField = document.querySelector('[name="bsa"]');
  if (bsaField) bsaField.value = data.bsa ? data.bsa.toFixed(2) : "";
  const metricBsa = $("#metric-bsa");
  if (metricBsa) metricBsa.textContent = data.bsa ? `${data.bsa.toFixed(2)} m2` : "-";
  $("#previewDose").textContent = data.doseLine;
  $("#previewCaps").textContent = `${data.cap100Daily} x 100 mg + ${data.cap20Daily} x 20 mg`;
  $("#daysTotal").textContent = data.treatmentDays;
  $("#caps100Total").textContent = data.caps100Total;
  $("#caps20Total").textContent = data.caps20Total;
  $("#costTotal").textContent = currency(data.totalCost);
  const adjustmentMetric = $("#metric-adjustment");
  if (adjustmentMetric) {
    adjustmentMetric.textContent = data.hasAdjustment
      ? `Cycle ${data.adjustmentCycle}: ${formatDate(data.adjustmentDate)}`
      : "None";
  }
  const scheduleTable = $("#schedule-table");
  if (scheduleTable) {
    scheduleTable.innerHTML = scheduleEntries(data.cycles, data)
      .map((entry) => `<tr><td>Cycle ${entry.cycle}<br>${entry.days}</td><td>${entry.text}</td></tr>`)
      .join("");
  }
}

function parseDocument(xml) {
  return new DOMParser().parseFromString(xml, "application/xml");
}

function serializeDocument(doc) {
  return new XMLSerializer().serializeToString(doc);
}

function textNodes(element) {
  return Array.from(element.getElementsByTagNameNS(W_NS, "t"));
}

function elementText(element) {
  return textNodes(element).map((node) => node.textContent).join("");
}

function makeRun(doc, text) {
  const r = doc.createElementNS(W_NS, "w:r");
  const t = doc.createElementNS(W_NS, "w:t");
  t.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
  t.textContent = text;
  r.appendChild(t);
  return r;
}

function makeTextParagraph(doc, text) {
  const p = doc.createElementNS(W_NS, "w:p");
  p.appendChild(makeRun(doc, text));
  return p;
}

function setElementText(element, text) {
  const nodes = textNodes(element);
  if (nodes.length) {
    nodes[0].setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
    nodes[0].textContent = text;
    nodes.slice(1).forEach((node) => {
      node.textContent = "";
    });
    return;
  }
  const paragraph = element.localName === "p" ? element : element.getElementsByTagNameNS(W_NS, "p")[0];
  if (paragraph) {
    paragraph.appendChild(makeRun(element.ownerDocument, text));
    return;
  }
  element.appendChild(makeTextParagraph(element.ownerDocument, text));
}

function setCellText(cell, text) {
  setElementText(cell, text);
}

function setCellLines(cell, lines) {
  const doc = cell.ownerDocument;
  Array.from(cell.childNodes).forEach((child) => {
    if (child.localName === "p") cell.removeChild(child);
  });
  lines.forEach((line) => cell.appendChild(makeTextParagraph(doc, line)));
}

function tableCells(row) {
  const direct = Array.from(row.childNodes).filter((cell) => cell.localName === "tc");
  return direct.length ? direct : Array.from(row.getElementsByTagNameNS(W_NS, "tc"));
}

function rows(table) {
  const direct = Array.from(table.childNodes).filter((row) => row.localName === "tr");
  return direct.length ? direct : Array.from(table.getElementsByTagNameNS(W_NS, "tr"));
}

function allParagraphs(doc) {
  return Array.from(doc.getElementsByTagNameNS(W_NS, "p"));
}

function setParagraphAfter(doc, label, text) {
  const paragraphs = allParagraphs(doc);
  const index = paragraphs.findIndex((p) => elementText(p).trim() === label);
  if (index >= 0 && paragraphs[index + 1]) setElementText(paragraphs[index + 1], text);
}

function replaceParagraphs(doc, matcher, replacement) {
  allParagraphs(doc).forEach((p) => {
    const text = elementText(p);
    if (matcher(text)) setElementText(p, replacement(text));
  });
}

function findTable(tables, matcher) {
  return tables.find((table) => matcher(elementText(table), rows(table)));
}

function xmlEscape(value) {
  return String(value ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;");
}

function xmlText(block) {
  return Array.from(block.matchAll(/<w:t(?=[\s>])[^>]*>([\s\S]*?)<\/w:t>/g))
    .map((match) => match[1])
    .join("")
    .replaceAll("&amp;", "&")
    .replaceAll("&lt;", "<")
    .replaceAll("&gt;", ">");
}

function findBlocks(xml, tagName) {
  const blocks = [];
  const pattern = new RegExp(`<(/?)w:${tagName}(?=[\\s/>])[^>]*>`, "g");
  let depth = 0, start = 0, match;
  while ((match = pattern.exec(xml))) {
    const closing = match[1] === "/";
    const selfClosing = match[0].endsWith("/>");
    if (!closing) {
      if (depth === 0) start = match.index;
      if (!selfClosing) depth++;
    } else depth--;
    if (depth === 0) blocks.push({ start, end: pattern.lastIndex, xml: xml.slice(start, pattern.lastIndex) });
  }
  return blocks;
}

function replaceBlock(source, block, replacement) {
  return source.slice(0, block.start) + replacement + source.slice(block.end);
}

function replaceIndexedBlock(source, tagName, index, replacement) {
  const block = findBlocks(source, tagName)[index];
  if (!block) return source;
  return replaceBlock(source, block, replacement);
}

function setTextInXmlBlock(block, value) {
  const escaped = xmlEscape(value);
  let usedFirst = false;
  if (/<w:t(?=[\s>])[^>]*>[\s\S]*?<\/w:t>/.test(block)) {
    return block.replace(/<w:t(?=[\s>])([^>]*)>[\s\S]*?<\/w:t>/g, (match, attrs) => {
      if (usedFirst) return `<w:t${attrs}></w:t>`;
      usedFirst = true;
      const safeAttrs = attrs.includes("xml:space") ? attrs : `${attrs} xml:space="preserve"`;
      return `<w:t${safeAttrs}>${escaped}</w:t>`;
    });
  }
  const run = `<w:r><w:t xml:space="preserve">${escaped}</w:t></w:r>`;
  const lastParagraphEnd = block.lastIndexOf("</w:p>");
  if (lastParagraphEnd !== -1) {
    return block.slice(0, lastParagraphEnd) + run + block.slice(lastParagraphEnd);
  }
  return block.replace("</w:tc>", `<w:p>${run}</w:p></w:tc>`);
}

function setTableCellTextXml(tableXml, rowIndex, cellIndex, value) {
  const row = findBlocks(tableXml, "tr")[rowIndex];
  if (!row) return tableXml;
  const newRowXml = replaceIndexedBlock(row.xml, "tc", cellIndex, setTextInXmlBlock(findBlocks(row.xml, "tc")[cellIndex]?.xml || "", value));
  return replaceBlock(tableXml, row, newRowXml);
}

function setParagraphAfterTextXml(xml, label, value) {
  const paragraphs = findBlocks(xml, "p");
  const index = paragraphs.findIndex((paragraph) => xmlText(paragraph.xml).trim() === label);
  if (index === -1 || !paragraphs[index + 1]) return xml;
  return replaceBlock(xml, paragraphs[index + 1], setTextInXmlBlock(paragraphs[index + 1].xml, value));
}

function setParagraphTextXml(xml, label, value) {
  const paragraphs = findBlocks(xml, "p");
  const paragraph = paragraphs.find((item) => xmlText(item.xml).trim().toLowerCase() === label.toLowerCase());
  if (!paragraph) return xml;
  return replaceBlock(xml, paragraph, setTextInXmlBlock(paragraph.xml, value));
}

function findTableBlockXml(xml, matcher) {
  return findBlocks(xml, "tbl").find((table) => matcher(xmlText(table.xml), findBlocks(table.xml, "tr")));
}

function forceBlackFontXml(xml) {
  return xml.replace(/<w:color\b[^>]*\/>/g, '<w:color w:val="000000"/>');
}

function getCycleStartDate(cycle, data) {
  if (data.hasAdjustment && cycle >= data.adjustmentCycle) {
    return addDays(data.adjustmentDate, (cycle - data.adjustmentCycle) * 28);
  }
  return addDays(data.startDate, (cycle - 1) * 28);
}

function scheduleEntries(cycles, data, startCycle = 1, includeInstruction = true) {
  const values = [];
  for (let cycle = startCycle; cycle < startCycle + cycles; cycle += 1) {
    for (const [offset, duration] of data.regimen.windows) {
      const range = formatRange(addDays(getCycleStartDate(cycle, data), offset), duration);
      values.push({ cycle, duration, days: `Day ${offset + 1}-${offset + duration}`,
        text: includeInstruction ? `Take TMZ for ${duration} days: ${range}` : range });
    }
  }
  return values;
}

function scheduleRows(cycles, data, startCycle = 1, includeInstruction = true) {
  return scheduleEntries(cycles, data, startCycle, includeInstruction).map(entry => entry.text);
}

function scheduleTableXml(tableXml, cycles, data, startCycle = 1) {
  const templateRows = findBlocks(tableXml, "tr");
  const prototype = templateRows[1].xml
    .replace(/<w:vMerge\b[^>]*(?:\/>|>[\s\S]*?<\/w:vMerge>)/g, "")
    .replace(/<w:trHeight\b[^>]*\/>/g, "");
  const generated = scheduleEntries(cycles, data, startCycle, false).map(entry => {
    let row = prototype;
    [String(entry.cycle), "Temozolomide", entry.days, entry.text]
      .forEach((value, index) => {
        const cell = findBlocks(row, "tc")[index];
        row = replaceBlock(row, cell, setTextInXmlBlock(cell.xml, value));
      });
    return row;
  }).join("");
  return tableXml.slice(0, templateRows[1].start) + generated + tableXml.slice(templateRows.at(-1).end);
}

function replaceParagraphsXml(xml, matcher, replacement) {
  for (const paragraph of findBlocks(xml, "p").reverse()) {
    const text = xmlText(paragraph.xml);
    if (matcher(text)) xml = replaceBlock(xml, paragraph, setTextInXmlBlock(paragraph.xml, replacement(text)));
  }
  return xml;
}

function syncAdjustmentCycles() {
  const count = Math.max(1, Math.floor(parseNumber(form.elements.cycles.value) || 1));
  const select = form.elements.adjustmentCycle;
  if (select.options.length === count + 1) return;
  const previous = Number(select.value);
  select.replaceChildren(new Option("None", ""));
  for (let cycle = 1; cycle <= count; cycle++) select.add(new Option(`Cycle ${cycle}`, String(cycle)));
  select.value = previous && previous <= count ? String(previous) : "";
  if (previous > count) form.elements.adjustmentDate.value = "";
}

function syncPresetHighlight() {
  const preset = presets[selectedProtocol];
  if (preset && Object.entries(preset).some(([name, value]) => String(form.elements[name].value) !== String(value))) selectedProtocol = null;
  document.querySelectorAll("[data-protocol]").forEach(button => {
    const active = button.dataset.protocol === selectedProtocol;
    button.classList.toggle("active", active);
    button.setAttribute("aria-pressed", String(active));
  });
}

document.querySelectorAll("[data-protocol]").forEach(button => {
  button.addEventListener("click", () => {
    selectedProtocol = button.dataset.protocol;
    Object.entries(presets[selectedProtocol]).forEach(([name, value]) => { form.elements[name].value = value; });
    updatePreview();
  });
});

function base64ToUint8Array(base64) {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

async function loadDocx(template) {
  const embedded = window.TMZ_TEMPLATE_DATA?.[template.embeddedKey];
  if (embedded) return JSZip.loadAsync(base64ToUint8Array(embedded));

  const res = await fetch(template.path);
  if (!res.ok) throw new Error(`Could not load ${template.path}`);
  return JSZip.loadAsync(await res.arrayBuffer());
}

async function docxBytes(zip) {
  return zip.generateAsync({
    type: "uint8array",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    compression: "DEFLATE",
  });
}

async function saveZip(zip, filename) {
  const blob = await zip.generateAsync({ type: "blob", mimeType: "application/zip", compression: "DEFLATE" });
  const link = document.createElement("a");
  link.href = URL.createObjectURL(blob);
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  URL.revokeObjectURL(link.href);
  link.remove();
}

async function generateProtocol(data) {
  const zip = await loadDocx(templates.protocol);
  let xml = await zip.file("word/document.xml").async("text");
  const tables = findBlocks(xml, "tbl");
  let header = tables[0].xml;
  [[0, 0, `NAME: ${data.patientName}`], [0, 1, `DATE: ${formatDate(data.letterDate)}`],
    [1, 0, `ADDRESS: ${data.address}`], [1, 1, `AGE/SEX: ${data.ageSex}`],
    [2, 0, `PWI: ${data.diagnosis}`],
    [2, 1, `Weight: ${data.weight} kg Height: ${data.height} cm BSA: ${data.bsa.toFixed(2)} m2`]]
    .forEach(([row, cell, value]) => { header = setTableCellTextXml(header, row, cell, value); });
  let drugs = tables[3].xml;
  [[2, 1, `${data.doseBasis} mg/m2`], [2, 2, data.doseLine], [2, 3, data.treatmentDays],
    [2, 5, `${data.caps100Total} x 100 mg; ${data.caps20Total} x 20 mg`],
    [2, 6, `${currency(data.price100)} for ${data.pack100} caps; ${currency(data.price20)} for ${data.pack20} caps`],
    [2, 7, `${currency(data.cost100)}; ${currency(data.cost20)}`],
    [3, 0, `TOTAL COST FOR ${data.cycles} CYCLES`], [3, 1, currency(data.totalCost)]]
    .forEach(([row, cell, value]) => { drugs = setTableCellTextXml(drugs, row, cell, value); });
  xml = replaceBlock(xml, tables[3], drugs);
  xml = replaceBlock(xml, tables[2], "");
  xml = replaceBlock(xml, tables[1], scheduleTableXml(tables[1].xml, data.cycles, data));
  xml = replaceBlock(xml, tables[0], header);
  xml = replaceParagraphsXml(xml, text => text.trim() === "METRONOMIC TEMOZOLOMIDE", () => "DOSE-DENSE/ METRONOMIC TEMOZOLOMIDE");
  // Remove template spacer paragraphs outside tables so variable schedules flow naturally.
  const tableRanges = findBlocks(xml, "tbl");
  for (const paragraph of findBlocks(xml, "p").reverse()) {
    if (tableRanges.some(table => paragraph.start >= table.start && paragraph.end <= table.end)) continue;
    if (!xmlText(paragraph.xml).trim() && !/<w:(?:drawing|pict|sectPr|br)\b/.test(paragraph.xml)) {
      xml = replaceBlock(xml, paragraph, "");
    }
  }
  xml = xml.replace(/<w:tr(?=[\s>])([^>]*)>(?!<w:trPr>)/g, '<w:tr$1><w:trPr><w:cantSplit/></w:trPr>')
    .replace(/<w:trPr>/g, "<w:trPr><w:cantSplit/>");
  zip.file("word/document.xml", xml);
  return zip;
}

async function generateEndorsement(data) {
  const zip = await loadDocx(templates.endorsement);
  let xml = await zip.file("word/document.xml").async("text");

  let infoTable = findBlocks(xml, "tbl")[0];
  if (infoTable) {
    let tableXml = infoTable.xml;
    tableXml = setTableCellTextXml(tableXml, 0, 1, data.patientName);
    tableXml = setTableCellTextXml(tableXml, 0, 3, data.caseNumber || "N/A");
    tableXml = setTableCellTextXml(tableXml, 1, 3, data.ageSex);
    tableXml = setTableCellTextXml(tableXml, 2, 3, formatDate(data.dateReferred));
    tableXml = setTableCellTextXml(tableXml, 3, 3, data.contactNumber || "N/A");
    xml = replaceBlock(xml, infoTable, tableXml);
  }

  xml = setParagraphTextXml(xml, "Diagnosis", data.diagnosis);

  let scheduleTable = findTableBlockXml(xml, (text, tableRows) => text.includes("Schedule of") && tableRows.length >= 20);
  if (scheduleTable) {
    xml = replaceBlock(xml, scheduleTable, scheduleTableXml(scheduleTable.xml, data.cycles, data));
  }

  let drugTable = findTableBlockXml(xml, (text) => text.includes("Patient’s Dose"));
  if (drugTable) {
    let tableXml = setTableCellTextXml(drugTable.xml, 1, 3, data.doseLine);
    tableXml = setTableCellTextXml(tableXml, 1, 1, `${data.doseBasis} mg/m2`);
    xml = replaceBlock(xml, drugTable, tableXml);
  }

  let protocolTable = findTableBlockXml(xml, (text) => text.includes("PRE-CHEMOTHERAPY"));
  if (protocolTable) {
    let tableXml = setTableCellTextXml(
      protocolTable.xml,
      1,
      1,
      `Administer temozolomide ${data.doseLine} (100 mg/cap x ${data.cap100Text} and 20 mg/cap x ${data.cap20Text}) once daily on ${data.regimen.days} of each 28-day cycle for ${data.cycles} cycles, with 1 glass of water. Fast 4 hours before and 2 hours after intake.`
    );
    xml = replaceBlock(xml, protocolTable, tableXml);
  }

  const plan = findBlocks(xml, "p").find(p => xmlText(p.xml).startsWith("General plan:"));
  if (plan) xml = replaceBlock(xml, plan, setTextInXmlBlock(plan.xml,
    `General plan: For Dose-Dense/ Metronomic Temozolomide (${data.doseBasis} mg/m2), ${data.regimen.label}; take TMZ on ${data.regimen.days} of each 28-day cycle for ${data.cycles} cycles or until disease progression.`));
  xml = forceBlackFontXml(xml);
  xml = xml.replace(/<w:tr(?=[\s>])([^>]*)>(?!<w:trPr>)/g, '<w:tr$1><w:trPr><w:cantSplit/></w:trPr>')
    .replace(/<w:trPr>/g, "<w:trPr><w:cantSplit/>");
  zip.file("word/document.xml", xml);
  return zip;
}

async function generateLetters(data) {
  const zip = await loadDocx(templates.letters);
  let xml = await zip.file("word/document.xml").async("text");
  const assistance = `${data.assistanceCycles} cycle${data.assistanceCycles === 1 ? "" : "s"}`;
  const replacements = [
    [text => text.trim() === "[Date today]", () => formatDate(data.letterDate)],
    [text => text.includes("Respectfully endorsing my patient"),
      () => `Respectfully endorsing my patient ${data.patientName}, ${data.age}/${data.sex}, residing at ${data.address}, currently being managed as a case of ${data.diagnosis}. They will undergo Dose-Dense/ Metronomic Temozolomide at ${data.doseBasis} mg/m2 (${data.doseLine} per treatment day), ${data.regimen.label}, for ${data.cycles} cycles of 28 days.`],
    [text => text.includes("for their 2 cycles of chemotherapy"), text => text.replace("2 cycles", assistance)],
    [text => text.includes("Temozolomide 20 mg/cap"), () => `Temozolomide 20 mg/cap - # ${data.caps20TwoCycles} (good for ${assistance})`],
    [text => text.includes("Temozolomide 100 mg/cap"), () => `Temozolomide 100 mg/cap - # ${data.caps100TwoCycles} (good for ${assistance})`],
  ];
  replacements.forEach(([matcher, replacement]) => { xml = replaceParagraphsXml(xml, matcher, replacement); });
  xml = xml.replace(/<w:tr(?=[\s>])([^>]*)>(?!<w:trPr>)/g, '<w:tr$1><w:trPr><w:cantSplit/></w:trPr>')
    .replace(/<w:trPr>/g, "<w:trPr><w:cantSplit/>");
  zip.file("word/document.xml", xml);
  return zip;
}

async function downloadAll(event) {
  event.preventDefault();
  if (!form.checkValidity()) {
    form.reportValidity();
    return;
  }
  const data = buildData();
  if ((data.adjustmentCycle && !data.adjustmentDate) || (!data.adjustmentCycle && data.adjustmentDate)) {
    statusEl.textContent = "Please enter both the latest dose adjustment cycle and date started, or leave both blank.";
    return;
  }
  statusEl.textContent = "Preparing ZIP file...";
  const prefix = escapeFilePart(data.patientName);
  const archive = new JSZip();
  archive.file(filenames.protocol, await docxBytes(await generateProtocol(data)));
  archive.file(filenames.endorsement, await docxBytes(await generateEndorsement(data)));
  archive.file(filenames.letters, await docxBytes(await generateLetters(data)));
  const stamp = new Date().toISOString().slice(0, 19).replaceAll(":", "-");
  await saveZip(archive, `${prefix} - Metronomic TMZ documents ${stamp}.zip`);
  statusEl.textContent = "ZIP download ready.";
}

document.querySelectorAll("input, select, textarea").forEach((field) => {
  field.addEventListener("input", updatePreview);
});

form.addEventListener("submit", (event) => downloadAll(event).catch(showError));

function showError(error) {
  console.error(error);
  statusEl.textContent = `Could not create the document: ${error.message}`;
}

function setWeightUnit(unit) {
  const kgWrap = $("#weight-kg-wrap");
  const lbsWrap = $("#weight-lbs-wrap");
  const currentKg = getWeightKg();
  unitState.weight = unit;
  $("#weight-toggle").querySelectorAll("button").forEach((button) => {
    button.classList.toggle("active", button.dataset.unit === unit);
  });
  kgWrap.classList.toggle("hidden", unit !== "kg");
  lbsWrap.classList.toggle("hidden", unit !== "lbs");
  if (unit === "kg") $("#weight-kg").value = currentKg ? (Math.round(currentKg * 10) / 10).toString() : "";
  if (unit === "lbs") $("#weight-lbs").value = currentKg ? (Math.round((currentKg / 0.45359237) * 10) / 10).toString() : "";
  updatePreview();
}

function setHeightUnit(unit) {
  const cmWrap = $("#height-cm-wrap");
  const ftInWrap = $("#height-ftin-wrap");
  const currentCm = getHeightCm();
  unitState.height = unit;
  $("#height-toggle").querySelectorAll("button").forEach((button) => {
    button.classList.toggle("active", button.dataset.unit === unit);
  });
  cmWrap.classList.toggle("hidden", unit !== "cm");
  ftInWrap.classList.toggle("hidden", unit !== "ftin");
  if (unit === "cm") {
    $("#height-cm").value = currentCm ? (Math.round(currentCm * 10) / 10).toString() : "";
  }
  if (unit === "ftin") {
    const totalInches = currentCm / 2.54;
    const feet = Math.floor(totalInches / 12);
    const inches = Math.round((totalInches - feet * 12) * 10) / 10;
    $("#height-ft").value = Number.isFinite(feet) ? String(feet) : "";
    $("#height-in").value = Number.isFinite(inches) ? String(inches) : "";
  }
  updatePreview();
}

document.querySelector('[name="startDate"]').value = todayIso();
document.querySelector('[name="dateReferred"]').value = todayIso();
document.querySelector('[name="letterDate"]').value = todayIso();
$("#weight-toggle").addEventListener("click", (event) => {
  if (event.target.matches("button[data-unit]")) setWeightUnit(event.target.dataset.unit);
});
$("#height-toggle").addEventListener("click", (event) => {
  if (event.target.matches("button[data-unit]")) setHeightUnit(event.target.dataset.unit);
});
updatePreview();
