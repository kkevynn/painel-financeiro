import fs from 'node:fs';
import path from 'node:path';

const FORBIDDEN_EXTENSIONS = new Set([
  '.csv',
  '.xlsx',
  '.xls',
  '.xlsm',
  '.pdf',
  '.db',
  '.sqlite',
  '.zip',
]);

const PROJECT_ROOT = process.cwd();
const cliTargets = process.argv.slice(2).filter(Boolean);
const targetDirs = cliTargets.length > 0 ? cliTargets : ['public', 'dist'];

const violations = [];

function toPosixRelative(absPath) {
  return path.relative(PROJECT_ROOT, absPath).split(path.sep).join('/');
}

function scanDirectory(absDir) {
  if (!fs.existsSync(absDir)) return;

  const entries = fs.readdirSync(absDir, { withFileTypes: true });
  for (const entry of entries) {
    const fullPath = path.join(absDir, entry.name);
    if (entry.isDirectory()) {
      scanDirectory(fullPath);
      continue;
    }

    if (!entry.isFile()) continue;

    const relPosix = toPosixRelative(fullPath);
    const lowerPosix = relPosix.toLowerCase();
    const ext = path.extname(entry.name).toLowerCase();

    const isInsideAistudioAssets =
      lowerPosix.startsWith('public/assets/aistudio/') ||
      lowerPosix.startsWith('dist/assets/aistudio/');

    if (isInsideAistudioAssets) {
      violations.push({
        file: relPosix,
        reason: 'arquivo proibido dentro de assets/aistudio/',
      });
    } else if (FORBIDDEN_EXTENSIONS.has(ext)) {
      violations.push({
        file: relPosix,
        reason: `extensão de dados proibida (${ext})`,
      });
    }
  }
}

for (const dirName of targetDirs) {
  const resolvedDir = path.resolve(PROJECT_ROOT, dirName);
  if (
    resolvedDir !== PROJECT_ROOT &&
    !resolvedDir.startsWith(PROJECT_ROOT + path.sep)
  ) {
    console.error(
      `ERRO: Diretório fora da raiz do projeto ignorado por segurança: ${dirName}`
    );
    process.exit(1);
  }
  scanDirectory(resolvedDir);
}

if (violations.length > 0) {
  console.error('\n================================================================');
  console.error('BLOQUEIO DE SEGURANÇA: arquivos de dados encontrados em pasta pública/build!');
  console.error('Estes arquivos ficariam expostos publicamente sem passar pelo login:');
  for (const v of violations) {
    console.error(`  - ${v.file} (${v.reason})`);
  }
  console.error('\nRemova os arquivos acima antes de gerar o build ou publicar o app.');
  console.error('================================================================\n');
  process.exit(1);
}

const scannedExisting = targetDirs.filter((d) =>
  fs.existsSync(path.resolve(PROJECT_ROOT, d))
);
console.log(
  `[checkPublicAssets] Verificação concluída com sucesso (${scannedExisting.join(', ') || 'nenhuma pasta encontrada'}): nenhum arquivo de dados exposto.`
);
