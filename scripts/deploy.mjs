#!/usr/bin/env node
/**
 * Multi-target clasp deployment script.
 * Membaca daftar Script ID dari scripts-registry.json dan mendorong ./src ke
 * setiap bound script. Perubahan wajib di-deploy ke target env="test" dulu.
 */
import fs from 'node:fs';
import path from 'node:path';
import { execSync } from 'node:child_process';

const rootDir = process.cwd();
const registryPath = path.join(rootDir, 'scripts-registry.json');
const claspJsonPath = path.join(rootDir, '.clasp.json');

const args = process.argv.slice(2);
const envArg = args.find((a) => a.startsWith('--env='))?.split('=')[1];
const targetArg = args.find((a) => a.startsWith('--target='))?.split('=')[1];
const allFlag = args.includes('--all');
const statusFlag = args.includes('--status');

const registry = JSON.parse(fs.readFileSync(registryPath, 'utf8'));

if (statusFlag) {
  console.log(`Template Version: ${registry.templateVersion}`);
  for (const t of registry.targets) {
    console.log(`- [${t.env}] ${t.name} | Sheet: ${t.spreadsheetId} | Script: ${t.scriptId}`);
  }
  process.exit(0);
}

let targets = registry.targets;
if (targetArg) {
  targets = targets.filter((t) => t.name === targetArg);
} else if (envArg) {
  targets = targets.filter((t) => t.env === envArg);
} else if (!allFlag) {
  console.error('Gunakan --env=test, --env=prod, --all, --target=<name>, atau --status');
  process.exit(1);
}

// Urutkan agar env=test selalu dijalankan sebelum prod saat --all
targets = [...targets].sort((a, b) => (a.env === 'test' ? -1 : b.env === 'test' ? 1 : 0));

const validTargets = targets.filter(
  (t) => t.scriptId && !t.scriptId.startsWith('ISI_SCRIPT_ID')
);

if (validTargets.length === 0) {
  console.error('Tidak ada Script ID valid yang cocok. Isi scriptId di scripts-registry.json terlebih dahulu.');
  process.exit(1);
}

const originalClasp = fs.existsSync(claspJsonPath)
  ? fs.readFileSync(claspJsonPath, 'utf8')
  : null;

try {
  for (const target of validTargets) {
    console.log(`\n=== Deploying [${target.env}] ${target.name} (${target.scriptId}) ===`);
    const claspConfig = {
      scriptId: target.scriptId,
      rootDir: './src',
    };
    fs.writeFileSync(claspJsonPath, JSON.stringify(claspConfig, null, 2));
    execSync('npx clasp push --force', { stdio: 'inherit', cwd: rootDir });
    console.log(`Sukses deploy ke ${target.name}`);
  }
} finally {
  if (originalClasp !== null) {
    fs.writeFileSync(claspJsonPath, originalClasp);
  } else if (fs.existsSync(claspJsonPath)) {
    fs.unlinkSync(claspJsonPath);
  }
}
