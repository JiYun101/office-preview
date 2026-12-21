import assert from 'node:assert/strict';
import { renderSheetChart } from '../src/render-sheet-chart.js';

// Record SVG geometry without needing a browser or system fonts.
export function renderChart(chart, width = 610, height = 360) {
  const previous = globalThis.document;
  globalThis.document = {
    createElement: () => ({ getContext: () => ({ measureText: text => ({ width: String(text).length * 7 }) }) }),
    createElementNS(_, tagName) {
      return {
        tagName, style: {}, attributes: {}, children: [], textContent: '',
        append(...nodes) { this.children.push(...nodes); },
        setAttribute(key, value) {
          assert.doesNotMatch(String(value), /NaN|Infinity/);
          this.attributes[key] = value;
        },
      };
    },
  };
  try {
    return renderSheetChart(chart, width, height);
  } finally {
    if (previous === undefined) delete globalThis.document;
    else globalThis.document = previous;
  }
}

export function elements(root, tag) {
  return root.children.flatMap(node => node.tagName === tag ? [node, ...elements(node, tag)] : elements(node, tag));
}
