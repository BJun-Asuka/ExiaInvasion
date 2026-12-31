// SPDX-License-Identifier: GPL-3.0-or-later
const labels = {
  zh: ["魔方佩戴", "账号", "角色", "角色代码", "竞技场魔方", "竞技场等级", "竞技场 ID", "普通魔方", "普通等级", "普通 ID"],
  en: ["Cube Loadouts", "Account", "Nikke", "Name code", "Arena cube", "Arena level", "Arena ID", "Battle cube", "Battle level", "Battle ID"],
};

function sheetFor(wb, lang) {
  const [title, ...headers] = labels[lang];
  const ws = wb.addWorksheet(title, { views: [{ state: "frozen", xSplit: 2, ySplit: 1 }] });
  const widths = [22, 32, 16, 28, 16, 16, 28, 16, 16];
  headers.forEach((header, i) => {
    const col = ws.getColumn(i + 1);
    col.width = widths[i];
    const cell = ws.getCell(1, i + 1);
    cell.value = header;
    cell.fill = { type: "pattern", pattern: "solid",
      fgColor: { argb: i >= 3 && i < 6 ? "FF563C91" : "FF17344B" } };
    cell.font = { bold: true, color: { argb: "FFFFFFFF" } };
  });
  ws.getRow(1).height = 24;
  return ws;
}

function addRow(ws, cells) {
  const row = ws.addRow(cells);
  row.height = 19;
  for (let i = 1; i <= 9; i++) {
    const cell = row.getCell(i);
    cell.alignment = { horizontal: [1, 2, 4, 7].includes(i) ? "left" : "center", vertical: "middle" };
    if (i === 4) cell.font = { bold: true, color: { argb: "FF553388" } };
    if (row.number % 2 === 0) {
      cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF0F5FB" } };
    }
  }
}

export function appendLoadouts(wb, dict, directory, language) {
  if (!dict.cube_loadouts?.length) return;
  const lang = language === "en" ? "en" : "zh";
  const ws = sheetFor(wb, lang);
  const title = item => lang === "en" ? item.name_en || item.name_cn : item.name_cn || item.name_en;
  const names = new Map();
  for (const item of [...(directory || []), ...Object.values(dict.elements || {}).flat()]) {
    if (item && title(item)) names.set(String(item.name_code), title(item));
  }
  const cubes = new Map((dict.cubes || []).map(c => [String(c.cube_id), title(c)]));
  function describe(slot) {
    if (slot?.status === "equipped" && slot.id) {
      return [cubes.get(String(slot.id)) || "ID " + slot.id, slot.level, slot.id];
    }
    const empty = slot?.status === "empty";
    const label = lang === "en" ? (empty ? "Unequipped" : "No data") : (empty ? "未装备" : "无数据");
    return [label, null, null];
  }
  for (const item of dict.cube_loadouts) {
    const code = String(item.name_code);
    addRow(ws, [dict.name || "", names.get(code) || "#" + code, code,
      ...describe(item.arena), ...describe(item.battle)]);
  }
  ws.autoFilter = "A1:I" + ws.rowCount;
}

export function mergeLoadouts(outWb, inWb) {
  for (const [lang, [name, ...headers]] of Object.entries(labels)) {
    const from = inWb.getWorksheet(name);
    if (!from || !headers.every((h, i) => from.getCell(1, i + 1).value === h)) continue;
    const ws = outWb.worksheets.find(s => Object.values(labels).some(l => l[0] === s.name)) || sheetFor(outWb, lang);
    for (let i = 2; i <= from.rowCount; i++) {
      const input = from.getRow(i);
      const data = headers.map((_, col) => input.getCell(col + 1).value);
      if (data.some(v => v != null)) addRow(ws, data.map(v => ["number", "string"].includes(typeof v) ? v : null));
    }
    ws.autoFilter = "A1:I" + ws.rowCount;
  }
}
