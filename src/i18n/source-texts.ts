/** Test helper: finds the interface texts in the window's source code. Not part of the app bundle. */
import { readdirSync, readFileSync } from 'node:fs';
import path from 'node:path';
import { transformSync } from 'esbuild';
import { parseAst } from 'vite';

export interface SourceTexts {
  /** Texts passed to t(), t`…`, msg() and the word forms passed to countText(). */
  keys: Map<string, string>;
  /** Other string literals and templates: possible untranslated texts. */
  plain: Array<{ text: string; file: string }>;
}

type Node = { type: string; [key: string]: unknown };
const isNode = (value: unknown): value is Node => typeof value === 'object' && value !== null && typeof (value as Node).type === 'string';

export function windowSourceFiles(srcDir: string): string[] {
  const inDir = (dir: string): string[] =>
    readdirSync(path.join(srcDir, dir), { recursive: true, encoding: 'utf8' }).map((file) => path.join(dir, file));
  return ['App.tsx', 'theme.ts', 'main.tsx', ...inDir('components'), ...inDir('app'), ...inDir('api')]
    .filter((file) => /\.tsx?$/.test(file) && !/\.test\.tsx?$/.test(file));
}

export function sourceTexts(srcDir: string): SourceTexts {
  const result: SourceTexts = { keys: new Map(), plain: [] };
  for (const file of windowSourceFiles(srcDir)) {
    const { code } = transformSync(readFileSync(path.join(srcDir, file), 'utf8'), {
      loader: file.endsWith('x') ? 'tsx' : 'ts', target: 'esnext', charset: 'utf8', jsx: 'automatic',
    });
    const program = parseAst(code);
    const template = (node: Node) =>
      (node.quasis as Array<{ value: { cooked: string } }>).reduce((key, part, i) => (i === 0 ? part.value.cooked : `${key}{${i - 1}}${part.value.cooked}`), '');
    const visit = (node: Node) => {
      let skip: unknown[] = [];
      if (node.type === 'ImportDeclaration') return;
      if (node.type === 'CallExpression') {
        const callee = (node.callee as Node).name;
        const args = node.arguments as Node[];
        const texts = callee === 't' || callee === 'msg' ? args.slice(0, 1) : callee === 'countText' ? args.slice(1) : [];
        skip = texts.filter((arg) => arg.type === 'Literal');
        for (const arg of skip as Node[]) result.keys.set(String(arg.value), file);
      }
      if (node.type === 'TaggedTemplateExpression' && (node.tag as Node).name === 't') {
        result.keys.set(template(node.quasi as Node), file);
        for (const value of (node.quasi as Node).expressions as Node[]) visit(value);
        return;
      }
      if (node.type === 'Literal' && typeof node.value === 'string') result.plain.push({ text: node.value, file });
      if (node.type === 'TemplateLiteral') result.plain.push({ text: template(node), file });
      for (const child of Object.values(node)) {
        for (const item of Array.isArray(child) ? child : [child]) if (isNode(item) && !skip.includes(item)) visit(item);
      }
    };
    visit(program as unknown as Node);
  }
  return result;
}
