import { tableKey, type Table } from './schema';

export const BOX_WIDTH = 260;
export const HEADER_HEIGHT = 30;
export const ROW_HEIGHT = 22;
const GAP_X = 80;
const GAP_Y = 24;
const MAX_COLUMN_HEIGHT = 1400;

export interface Box {
  table: Table;
  x: number;
  y: number;
  height: number;
}

export interface Edge {
  path: string;
  label: string;
}

export interface Diagram {
  boxes: Box[];
  edges: Edge[];
  width: number;
  height: number;
}

/** Referenced tables go left of the tables that reference them. */
export function layout(tables: Table[]): Diagram {
  const byKey = new Map(tables.map((t) => [tableKey(t.schema, t.name), t]));
  const levels = new Map<Table, number>();
  const level = (t: Table, seen: Set<Table>): number => {
    const known = levels.get(t);
    if (known !== undefined) return known;
    seen.add(t);
    let result = 0;
    for (const fk of t.foreignKeys) {
      const parent = byKey.get(tableKey(fk.refSchema, fk.refTable));
      if (parent && !seen.has(parent)) result = Math.max(result, level(parent, seen) + 1);
    }
    seen.delete(t);
    levels.set(t, result);
    return result;
  };
  for (const t of tables) level(t, new Set());

  const boxes: Box[] = [];
  let x = GAP_Y;
  let height = 0;
  for (const current of [...new Set(levels.values())].sort((a, b) => a - b)) {
    let y = GAP_Y;
    for (const table of tables.filter((t) => levels.get(t) === current)) {
      const boxHeight = HEADER_HEIGHT + table.columns.length * ROW_HEIGHT + 6;
      if (y > GAP_Y && y + boxHeight > MAX_COLUMN_HEIGHT) {
        x += BOX_WIDTH + GAP_X;
        y = GAP_Y;
      }
      boxes.push({ table, x, y, height: boxHeight });
      y += boxHeight + GAP_Y;
      height = Math.max(height, y);
    }
    x += BOX_WIDTH + GAP_X;
  }

  const boxOf = new Map(boxes.map((b) => [tableKey(b.table.schema, b.table.name), b]));
  const rowY = (box: Box, column: string): number => {
    const i = Math.max(0, box.table.columns.findIndex((c) => c.name === column));
    return box.y + HEADER_HEIGHT + i * ROW_HEIGHT + ROW_HEIGHT / 2;
  };
  const edges: Edge[] = [];
  for (const child of boxes) {
    for (const fk of child.table.foreignKeys) {
      const parent = boxOf.get(tableKey(fk.refSchema, fk.refTable));
      if (!parent) continue;
      const y1 = rowY(child, fk.columns[0]!);
      const y2 = rowY(parent, fk.refColumns[0]!);
      const parentLeft = parent.x < child.x;
      const x1 = parentLeft ? child.x : child.x + BOX_WIDTH;
      const x2 = parentLeft || parent.x === child.x ? parent.x + BOX_WIDTH : parent.x;
      const bend = GAP_X / 2;
      const c1 = x1 + (parentLeft ? -bend : bend);
      const c2 = x2 + (parentLeft || parent.x === child.x ? bend : -bend);
      edges.push({
        path: `M ${x1} ${y1} C ${c1} ${y1}, ${c2} ${y2}, ${x2} ${y2}`,
        label: `${child.table.name}.${fk.columns.join(', ')} → ${parent.table.name}.${fk.refColumns.join(', ')}`,
      });
    }
  }
  return { boxes, edges, width: x, height: height || GAP_Y };
}
