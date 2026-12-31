// SPDX-License-Identifier: GPL-3.0-or-later
// Cube slots are independent. Never fill an unknown Arena slot from Battle.
function uint(value) {
  if (typeof value === "string" && /^\d+$/.test(value)) value = Number(value);
  return Number.isSafeInteger(value) && value >= 0 ? value : null;
}

function slot(tid, lv) {
  const id = uint(tid);
  const level = uint(lv);
  if (id === 0 && !level) return { status: "empty", id: null, level: null };
  if (!id) return { status: "unknown", id: null, level: null };
  return { status: "equipped", id, level: level || null };
}

export function readCubeLoadout(char) {
  return {
    battle: slot(char.harmony_cube_tid, char.harmony_cube_lv),
    arena: slot(char.arena_harmony_cube_tid, char.arena_harmony_cube_lv),
  };
}

export function ownedCodes(characters) {
  const ids = new Map();
  for (const { name_code: code } of characters) {
    if (uint(code) && !ids.has(String(code))) ids.set(String(code), code);
  }
  return [...ids.values()];
}

export function collectLoadouts(codes, details) {
  const byCode = new Map(details.map(d => [String(d.name_code), d.loadout]));
  return codes.map(code => ({
    name_code: code,
    ...(byCode.get(String(code)) ?? { battle: slot(), arena: slot() }),
  }));
}
