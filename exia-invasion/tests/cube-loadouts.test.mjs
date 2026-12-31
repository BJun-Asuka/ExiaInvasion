// SPDX-License-Identifier: GPL-3.0-or-later
import test from "node:test";
import assert from "node:assert/strict";
import ExcelJS from "exceljs";
import { readCubeLoadout, ownedCodes, collectLoadouts } from "../src/utils/cubeLoadouts.js";
import { appendLoadouts } from "../src/utils/cubeSheet.js";
import { mergeWorkbooks } from "../src/utils/merge.js";

const mock = {
  harmony_cube_tid: "101", harmony_cube_lv: 15,
  arena_harmony_cube_tid: 202, arena_harmony_cube_lv: "9",
};

test("Battle and Arena can differ even at the same level", () => {
  const result = readCubeLoadout({ ...mock, arena_harmony_cube_lv: 15 });
  assert.deepEqual(result.battle, { status: "equipped", id: 101, level: 15 });
  assert.deepEqual(result.arena, { status: "equipped", id: 202, level: 15 });
});

test("Only exact loadout fields can contribute to the export", () => {
  const result = readCubeLoadout({ ...mock, other_cube_tid: 400, label: "ignore" });
  assert.deepEqual(result, {
    battle: { status: "equipped", id: 101, level: 15 },
    arena: { status: "equipped", id: 202, level: 9 },
  });
  assert.equal(readCubeLoadout({ arena_harmony_cube_tid: 0, arena_harmony_cube_lv: 0 }).arena.status, "empty");
});

test("Missing, zero and unknown data do not inherit the other slot", () => {
  const one = readCubeLoadout({ harmony_cube_tid: 101, harmony_cube_lv: 15 });
  assert.equal(one.arena.status, "unknown");
  assert.equal(one.arena.id, null);
  const partial = readCubeLoadout({ harmony_cube_tid: 0, arena_harmony_cube_tid: 303 });
  assert.equal(partial.battle.status, "empty");
  assert.equal(partial.arena.id, 303);
  assert.equal(partial.arena.level, null);
  assert.equal(readCubeLoadout({ harmony_cube_tid: -1 }).battle.status, "unknown");
});

test("Owned units are deduplicated and missing details stay distinguishable", () => {
  const codes = ownedCodes([12, "12", "13", null, "", 14].map(name_code => ({ name_code })));
  const result = collectLoadouts(codes, [
    { name_code: 13, loadout: readCubeLoadout(mock) },
    { name_code: 15, loadout: readCubeLoadout(mock) }
  ]);
  assert.deepEqual(result.map(r => String(r.name_code)), ["12","13","14"]);
  assert.deepEqual(result.map(r => r.arena.id), [null,202,null]);
});

async function createFile(name, lang, legacy = false) {
  const wb = new ExcelJS.Workbook();
  const sheet = wb.addWorksheet("Player");
  sheet.getCell("B4").value = name;
  sheet.getCell("C4").value = 100;
  const dict = {
    name, elements: { Water: [{ name_code: 12, name_cn: "模板名", name_en: "Configured" }] },
    cubes: [{cube_id: 101, name_cn: "普通示例", name_en: "Battle example", cube_level: 15}],
    cube_loadouts: collectLoadouts([12, 13, 14], [
      { name_code: 12, loadout: readCubeLoadout(mock) },
      { name_code: 13, loadout: readCubeLoadout({ harmony_cube_tid: 0 }) },
    ]),
  };
  if (!legacy) appendLoadouts(wb, dict, [{ name_code: "13", name_cn: "目录名", name_en: "Catalog" }], lang);
  const buffer = await wb.xlsx.writeBuffer();
  return { name, arrayBuffer: () => buffer };
}

test("Round-trip keeps original worksheet and includes unconfigured characters", async () => {
  const file = await createFile("Example", "zh");
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(file.arrayBuffer());
  assert.equal(wb.worksheets[0].getCell("C4").value, 100);
  const ws = wb.getWorksheet("魔方佩戴");
  assert.equal(ws.rowCount, 4);
  assert.equal(ws.columnCount, 9);
  assert.deepEqual(ws.getRow(2).values.slice(1, 10), ["Example","模板名","12","ID 202",9,202,"普通示例",15,101]);
  assert.equal(ws.getCell("B3").value, "目录名");
  assert.equal(ws.getCell("G3").value, "未装备");
  assert.equal(ws.getCell("B4").value, "#14");
  assert.equal(ws.getCell("D4").value, "无数据");
  assert.equal(ws.getCell("E4").value, null);
});

test("Merge keeps slots in sorted account order alongside legacy workbooks", async () => {
  const files = await Promise.all([createFile("C", "en"), createFile("B", "zh"), createFile("A", "en", true)]);
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(await mergeWorkbooks(files));
  assert.equal(wb.worksheets[0].name, "Merged");
  assert.equal(wb.worksheets.length, 2);
  const ws = wb.worksheets[1];
  assert.equal(ws.rowCount, 7);
  assert.equal(ws.getCell("A2").value, "B");
  assert.equal(ws.getCell("A5").value, "C");
  assert.equal(ws.getCell("B6").value, "Catalog");
  assert.equal(ws.getCell("E5").value, 9);
});
