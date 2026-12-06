import { BOX_WIDTH, HEADER_HEIGHT, ROW_HEIGHT, layout } from '../lib/layout';
import type { Table } from '../lib/schema';
import { h, svg } from './dom';

const clip = (text: string, length: number): string => (text.length > length ? `${text.slice(0, length - 1)}…` : text);

export function diagramView(tables: Table[], label: string, open: (table: Table) => void): HTMLElement {
  const { boxes, edges, width, height } = layout(tables);
  const root = svg('svg', { width, height, viewBox: `0 0 ${width} ${height}`, role: 'group', 'aria-label': label });

  for (const edge of edges) {
    root.append(svg('path', { class: 'edge', d: edge.path, pathLength: 1 }, svg('title', {}, edge.label)));
  }

  for (const { table, x, y, height: boxHeight } of boxes) {
    const marks = (name: string): string =>
      [
        table.primaryKey.includes(name) ? 'PK' : '',
        table.foreignKeys.some((fk) => fk.columns.includes(name)) ? 'FK' : '',
      ]
        .filter(Boolean)
        .join(' ');
    const description = [
      table.name,
      ...table.columns.map((c) => `${c.name} ${c.type} ${marks(c.name)}`.trim()),
      ...table.foreignKeys.map((fk) => `${fk.columns.join(', ')} → ${fk.refTable}.${fk.refColumns.join(', ')}`),
    ].join('; ');
    const title = table.schema === 'public' ? table.name : `${table.schema}.${table.name}`;

    const group = svg(
      'g',
      {
        class: 'box',
        transform: `translate(${x} ${y})`,
        tabindex: 0,
        role: 'button',
        'aria-label': description,
        onclick: () => open(table),
        onkeydown: (event) => {
          const { key } = event as KeyboardEvent;
          if (key !== 'Enter' && key !== ' ') return;
          event.preventDefault();
          open(table);
        },
      },
      svg('rect', { width: BOX_WIDTH, height: boxHeight, rx: 8 }),
      svg('text', { class: 'title', x: 10, y: 20 }, clip(title, 30)),
      svg('line', { x1: 0, x2: BOX_WIDTH, y1: HEADER_HEIGHT, y2: HEADER_HEIGHT }),
    );
    table.columns.forEach((column, i) => {
      const textY = HEADER_HEIGHT + i * ROW_HEIGHT + 16;
      group.append(
        svg('text', { class: 'mark', x: 8, y: textY }, marks(column.name)),
        svg('text', { x: 48, y: textY }, clip(column.name, 17), svg('title', {}, column.name)),
        svg(
          'text',
          { class: 'type', x: BOX_WIDTH - 8, y: textY, 'text-anchor': 'end' },
          clip(column.type, 13),
          svg('title', {}, column.type),
        ),
      );
    });
    root.append(group);
  }

  return h('div', { class: 'scroll diagram' }, root);
}
