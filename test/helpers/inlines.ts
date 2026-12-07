import type { LayoutResult } from '../../src/layout/index.js';
import type { Block } from '../../src/model/content.js';
import type { DocxDocument } from '../../src/model/index.js';

/** Every inline of every body paragraph, table cells included. */
export function allInlines(doc: DocxDocument): Set<unknown> {
  const out = new Set<unknown>();
  const walk = (blocks: Block[]): void => {
    for (const b of blocks) {
      if (b.kind === 'paragraph') for (const i of b.inlines) out.add(i);
      else if (b.kind === 'table') for (const row of b.rows) for (const cell of row.cells) walk(cell.blocks);
    }
  };
  walk(doc.body().blocks);
  return out;
}

/** The model inlines the layout's items point at: each text item's source and each picture's inline. */
export function inlineSources(result: LayoutResult): unknown[] {
  const out: unknown[] = [];
  for (const page of result.pages) {
    for (const item of page.items) {
      if (item.type === 'text' && item.source) out.push(item.source.inline);
      else if (item.type === 'image' && item.inline) out.push(item.inline);
    }
  }
  return out;
}
