import { existsSync, readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { describe, expect, it } from 'vitest';

const readJson = (path: string) => JSON.parse(readFileSync(new URL(path, import.meta.url), 'utf8'));

describe('package.json', () => {
  it('has no runtime dependencies', () => {
    const pkg = readJson('../package.json');
    expect(Object.keys(pkg.dependencies ?? {})).toEqual([]);
    expect(Object.keys(pkg.peerDependencies ?? {})).toEqual([]);
    expect(Object.keys(pkg.optionalDependencies ?? {})).toEqual([]);
  });
});

/** The file an `exports` entry gives under these conditions: the first key that matches, in the order written. */
function target(entry: unknown, conditions: string[]): string | undefined {
  if (typeof entry === 'string') return entry;
  if (!entry || typeof entry !== 'object') return undefined;
  for (const [key, value] of Object.entries(entry)) {
    if (key !== 'default' && !conditions.includes(key)) continue;
    const found = target(value, conditions);
    if (found) return found;
  }
  return undefined;
}

describe.each([
  ['docxkeun', '../package.json'],
  ['docxkeun-fonts', '../packages/fonts/package.json'],
  ['docxkeun-mcp', '../packages/mcp/package.json'],
])('%s exports', (_name, path) => {
  const exports: Record<string, unknown> = readJson(path).exports;

  // Node 20.19+ and 22.12+ can require() ES modules, and Jest resolves packages as require() does:
  // both need an entry they match, or they stop with ERR_PACKAGE_PATH_NOT_EXPORTED / "Cannot find module".
  it.each(Object.keys(exports))('%s gives require() and Jest the file import gets', (subpath) => {
    const entry = exports[subpath];
    const imported = target(entry, ['import', 'node']);
    expect(imported).toBeDefined();
    expect(target(entry, ['require', 'node', 'module-sync'])).toBe(imported);
    expect(target(entry, ['browser', 'require'])).toBe(imported);
  });
});

const built = existsSync(new URL('../dist/index.js', import.meta.url));

describe.skipIf(!built)('require()', () => {
  it('loads docxkeun and its entry points (from the build)', () => {
    const require = createRequire(import.meta.url);
    expect(typeof require('docxkeun').openDocx).toBe('function');
    expect(typeof require('docxkeun/react').createDocxViewerComponent).toBe('function');
    expect(typeof require('docxkeun/pdf').exportPdf).toBe('function');
  });

  it('loads docxkeun-fonts, whose URLs point at its files', () => {
    const require = createRequire(new URL('../packages/fonts/index.js', import.meta.url));
    const { fontUrls } = require('docxkeun-fonts');
    expect(String(fontUrls['Carlito-Regular.ttf'])).toMatch(/^file:.*\/packages\/fonts\/Carlito-Regular\.ttf$/);
  });
});

const mcpBuilt = existsSync(new URL('../packages/mcp/dist/index.js', import.meta.url));

describe.skipIf(!mcpBuilt)('require() of docxkeun-mcp', () => {
  it('loads the server library (from the build)', () => {
    const require = createRequire(new URL('../packages/mcp/dist/index.js', import.meta.url));
    const mcp = require('docxkeun-mcp');
    expect(typeof mcp.createServer).toBe('function');
    expect(typeof mcp.startPreview).toBe('function');
  });
});
