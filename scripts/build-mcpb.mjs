#!/usr/bin/env node
/**
 * Builds TropWord.mcpb: the one-click bundle for Claude Desktop (run after `npm run build`: `npm run build:mcpb`).
 *
 * Claude Desktop runs it in its built-in Node, so nothing has to be installed. The bundle is self-contained: one
 * file per entry with its JavaScript dependencies inside, the built editor page, and the few files dependencies read
 * at run time (WebAssembly, fonts, dictionaries). There are no native modules.
 */
import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const pkg = JSON.parse(fs.readFileSync(path.join(root, 'package.json'), 'utf8'));
const MCPB_CLI = '@anthropic-ai/mcpb@2.1.2';
const flag = (name) => (process.argv.includes(name) ? process.argv[process.argv.indexOf(name) + 1] : undefined);
// Tests only: `--stage <dir>` and `--ui <dir>` build elsewhere from a stand-in page, `--no-pack` stops before packing.
const stage = path.resolve(flag('--stage') ?? path.join(root, 'out', 'mcpb'));
const ui = path.resolve(flag('--ui') ?? path.join(root, 'dist'));
const dist = path.join(stage, 'dist');
// Windows is not listed in the manifest until it has been tested there.
const outFile = path.join(root, 'out', 'TropWord.mcpb');

if (!fs.existsSync(path.join(ui, 'index.html'))) {
  console.error('[build-mcpb] Brak dist/index.html. Najpierw uruchom „npm run build”.');
  process.exit(1);
}
fs.rmSync(stage, { recursive: true, force: true });
fs.mkdirSync(dist, { recursive: true });

// The editor page, without the server bundles of a normal installation.
for (const name of fs.readdirSync(ui)) {
  if (name.endsWith('.mjs') || name.endsWith('.map') || name === 'prebuilt.json') continue;
  fs.cpSync(path.join(ui, name), path.join(dist, name), { recursive: true });
}

/**
 * Dependencies find their data files with `new URL('<relative>', import.meta.url)`, which breaks once their code moves
 * into one bundle. Copy each such file (or directory) next to the bundle and point the URL at the copy.
 */
const packageAssets = {
  name: 'package-assets',
  setup(ctx) {
    ctx.onLoad({ filter: /node_modules[\\/]@stll[\\/].*\.js$/ }, (args) => {
      const source = fs.readFileSync(args.path, 'utf8');
      if (!source.includes('import.meta.url')) return undefined;
      const contents = source.replace(/new URL\((["'])([^"']+)\1,\s*import\.meta\.url\)/g, (whole, _quote, relative) => {
        const from = path.resolve(path.dirname(args.path), relative);
        if (!fs.existsSync(from) || /\.m?js$/.test(from)) return whole;
        const inPackage = path.relative(path.join(root, 'node_modules'), from).split(path.sep).join('/');
        fs.cpSync(from, path.join(dist, 'deps', inPackage), { recursive: true });
        return `new URL(${JSON.stringify(`./deps/${inPackage}${relative.endsWith('/') ? '/' : ''}`)}, import.meta.url)`;
      });
      return { contents, loader: 'js' };
    });
  },
};

const ENTRIES = {
  'tropword.mjs': 'src/mcp/desktop-entry.ts',
  'compare-worker.mjs': 'src/hub/compare-worker-main.ts',
  'pdf-worker.mjs': 'src/hub/pdf-worker-main.ts',
};
for (const [name, entry] of Object.entries(ENTRIES)) {
  await build({
    absWorkingDir: root,
    entryPoints: [entry],
    outfile: path.join(dist, name),
    bundle: true,
    platform: 'node',
    format: 'esm',
    target: 'node24',
    define: { 'process.env.TROPWORD_MCPB': '"1"' },
    // docxodus loads .NET WebAssembly from its own directory; the others are development-only.
    external: ['docxodus', 'docxodus/*', 'vite', 'tsx', 'tsx/*', 'fsevents'],
    plugins: [packageAssets],
    minify: true,
    legalComments: 'none',
    logLevel: 'warning',
    banner: {
      js: "import{createRequire as __createRequire}from'node:module';import{fileURLToPath as __toPath}from'node:url';import{dirname as __dir}from'node:path';const require=__createRequire(import.meta.url),__filename=__toPath(import.meta.url),__dirname=__dir(__filename);",
    },
  });
}

const docxodus = path.join('node_modules', 'docxodus');
fs.cpSync(path.join(root, docxodus), path.join(stage, docxodus), {
  recursive: true,
  filter: (file) => !/\.(d\.ts|map)$/.test(file) && !/\.bundle\.js$/.test(file),
});

// The Hub finds its own root by this package name.
fs.writeFileSync(path.join(stage, 'package.json'), `${JSON.stringify({ name: pkg.name, version: pkg.version, private: true, type: 'module', license: pkg.license }, null, 2)}\n`);
for (const name of ['LICENSE', 'NOTICE', 'THIRD-PARTY-NOTICES.md']) fs.copyFileSync(path.join(root, name), path.join(stage, name));
fs.copyFileSync(path.join(root, 'docs', 'brand', 'tropword-emblem.png'), path.join(stage, 'icon.png'));

const tools = {
  open_document: 'Otwiera umowę i okno edytora',
  inspect_document: 'Czyta treść, zmiany i komentarze',
  propose_edit: 'Proponuje zmianę w tekście',
  propose_insert_paragraph: 'Proponuje nowy akapit',
  propose_comment: 'Dodaje komentarz',
  propose_batch: 'Proponuje wiele zmian naraz',
  run_legal_audit: 'Sprawdza dokument przed wysłaniem',
  apply_typography: 'Poprawia polską typografię',
  save_working_copy: 'Zapisuje kopię roboczą',
};
fs.writeFileSync(path.join(stage, 'manifest.json'), `${JSON.stringify({
  manifest_version: '0.3',
  name: 'tropword',
  display_name: 'TropWord',
  version: pkg.version,
  description: 'Edytor umów .docx: Claude proponuje zmiany, Ty je przyjmujesz albo odrzucasz.',
  long_description: [
    'Napisz do Claude: „otwórz umowę…”. Okno edytora otworzy się w przeglądarce, a zmiany Claude pojawią się na kartce jako zmiany śledzone.',
    'Oryginalny plik nigdy nie jest zmieniany.',
    '**Tajemnica zawodowa:** TropWord sam niczego nie wysyła, ale Claude odczytuje treść otwartej umowy i przekazuje ją firmie Anthropic. Sprawdź warunki swojego planu, zanim otworzysz prawdziwy dokument klienta.',
  ].join('\n\n'),
  author: { name: 'TropWord', url: 'https://github.com/kointeligencja/TropWord' },
  repository: { type: 'git', url: 'https://github.com/kointeligencja/TropWord.git' },
  license: pkg.license,
  icon: 'icon.png',
  keywords: ['docx', 'umowy', 'prawnik', 'track changes'],
  server: {
    type: 'node',
    entry_point: 'dist/tropword.mjs',
    mcp_config: {
      command: 'node',
      args: ['${__dirname}/dist/tropword.mjs', '--workspace', '${user_config.workspace}', '--author', '${user_config.author}'],
    },
  },
  user_config: {
    workspace: {
      type: 'directory', title: 'Folder z umowami', required: true, default: '${HOME}/Documents/TropWord',
      description: 'Zwykły folder z plikami .docx. TropWord zapisuje obok nich kopie robocze i nie zmienia oryginałów.',
    },
    author: {
      type: 'string', title: 'Twoje imię i nazwisko', required: true,
      description: 'Tak podpisane będą zmiany w pliku dla klienta, np. r.pr. Jan Kowalski.',
    },
  },
  tools: Object.entries(tools).map(([name, description]) => ({ name, description })),
  compatibility: { platforms: ['darwin'], runtimes: { node: '>=24.0.0' } },
}, null, 2)}\n`);

if (process.argv.includes('--no-pack')) process.exit(0);
const packed = spawnSync('npx', ['--yes', MCPB_CLI, 'pack', stage, outFile], { cwd: root, stdio: 'inherit', shell: process.platform === 'win32' });
if (packed.status !== 0) process.exit(packed.status ?? 1);
console.log(`[build-mcpb] ${path.relative(root, outFile)}: ${(fs.statSync(outFile).size / 1e6).toFixed(1)} MB`);
