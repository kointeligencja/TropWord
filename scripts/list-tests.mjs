#!/usr/bin/env node
/**
 * The one list of test files for `npm test` and every CI test job (.github/workflows/ci.yml).
 * A new `*.test.ts` file in one of TEST_GLOBS is picked up everywhere; there is no second copy of the globs.
 *
 * Files are split into two buckets for CI:
 *   - `soffice`: the file runs LibreOffice (directly or through tests/acceptance/soffice.ts), including the ones that
 *     only run it when installed. They run in the `test-soffice` job, the only one that installs libreoffice-writer,
 *     so an optional LibreOffice check is never skipped silently on CI.
 *   - `plain`: everything else (the sharded `test` job, no LibreOffice).
 * The buckets are disjoint and together are exactly `all` (scripts/prebuilt.test.ts checks it).
 *
 * Usage: node scripts/list-tests.mjs [all|plain|soffice]   (prints one path per line)
 */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

export const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');

export const TEST_GLOBS = [
  'src/api/*.test.ts',
  'src/core/*.test.ts',
  'src/i18n/*.test.ts',
  'src/components/*.test.ts',
  'src/hub/*.test.ts',
  'src/mcp/*.test.ts',
  'src/server/*.test.ts',
  'tests/engine-gate/*.test.ts',
  'tests/acceptance/*.test.ts',
  'tests/helpers/*.test.ts',
  'scripts/*.test.ts',
];

export const BUCKETS = ['all', 'plain', 'soffice'];

/**
 * A test file needs LibreOffice when it converts with the shared helper (`convertToPdf`), uses its `SOFFICE` binary,
 * or spawns `soffice` itself. Importing only the lock functions of tests/acceptance/soffice.ts does not count.
 */
export const SOFFICE_PATTERN = /\bconvertToPdf\s*\(|\bSOFFICE\b|\bspawn(?:Sync)?\(\s*['"`]soffice['"`]|\bexecFile(?:Sync)?\(\s*['"`]soffice['"`]/;

/** All test files, sorted, relative to the package root with `/` separators. */
export function listAllTests(root = ROOT) {
  const files = new Set();
  for (const pattern of TEST_GLOBS) {
    for (const file of fs.globSync(pattern, { cwd: root })) files.add(file.split(path.sep).join('/'));
  }
  return [...files].sort();
}

export function needsSoffice(file, root = ROOT) {
  return SOFFICE_PATTERN.test(fs.readFileSync(path.join(root, file), 'utf8'));
}

/** @returns {{ all: string[], plain: string[], soffice: string[] }} */
export function partitionTests(root = ROOT) {
  const all = listAllTests(root);
  const soffice = all.filter((file) => needsSoffice(file, root));
  const plain = all.filter((file) => !soffice.includes(file));
  return { all, plain, soffice };
}

export function listTests(bucket = 'all', root = ROOT) {
  if (!BUCKETS.includes(bucket)) throw new Error(`Unknown test bucket "${bucket}" (expected ${BUCKETS.join(', ')}).`);
  return partitionTests(root)[bucket];
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const files = listTests(process.argv[2] ?? 'all');
  if (files.length === 0) {
    console.error('No test files found.');
    process.exit(1);
  }
  process.stdout.write(`${files.join('\n')}\n`);
}
