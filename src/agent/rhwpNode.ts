import { readFile } from 'node:fs/promises';
import { HwpDocument, initSync, version } from '@rhwp/core';

// Use the installed module in the CLI and MCP server. Browser builds load a
// Vite asset instead, since they cannot read from the local Node installation.
export async function loadNodeRhwp() {
  const wasm = await readFile(import.meta.env.MODE === 'test'
    ? 'node_modules/@rhwp/core/rhwp_bg.wasm'
    : new URL(import.meta.resolve('@rhwp/core/rhwp_bg.wasm')));
  initSync({ module: wasm });
  return { HwpDocument, version };
}
