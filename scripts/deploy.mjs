#!/usr/bin/env node
/**
 * Multi-target clasp deployment script.
 * Membaca daftar Script ID dari scripts-registry.json dan mendorong ./src ke
 * setiap bound script. Jika scriptId masih placeholder (ISI_SCRIPT_ID...),
 * script otomatis membuat bound Apps Script baru di spreadsheet terkait,
 * menyimpan scriptId ke scripts-registry.json, lalu melakukan clasp push.
 * Perubahan wajib di-deploy ke target env="test" dulu.
 */
import fs from 'node:fs';
import path from 'node:path';
import { execSync } from 'node:child_process';

const rootDir = process.cwd();
const registryPath = path.join(rootDir, 'scripts-registry.json');
const claspJsonPath = path.join(rootDir, '.clasp.json');
const manifestPath = path.join(rootDir, 'src', 'appsscript.json');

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

if (targets.length === 0) {
  console.error('Tidak ada target yang cocok di scripts-registry.json.');
  process.exit(1);
}

// Urutkan agar env=test selalu dijalankan sebelum prod saat --all
targets = [...targets].sort((a, b) => (a.env === 'test' ? -1 : b.env === 'test' ? 1 : 0));

const originalClasp = fs.existsSync(claspJsonPath)
  ? fs.readFileSync(claspJsonPath, 'utf8')
  : null;
const originalManifest = fs.existsSync(manifestPath)
  ? fs.readFileSync(manifestPath, 'utf8')
  : null;

let registryUpdated = false;

try {
  for (const target of targets) {
    const needsCreate = !target.scriptId || target.scriptId.startsWith('ISI_SCRIPT_ID');

    if (needsCreate) {
      if (!target.spreadsheetId || target.spreadsheetId.startsWith('AKAN_DIISI')) {
        console.error(`Target ${target.name} belum punya spreadsheetId yang valid.`);
        process.exit(1);
      }
      console.log(`\n=== Membuat bound script [${target.env}] ${target.name} pada Sheet ${target.spreadsheetId} ===`);
      if (fs.existsSync(claspJsonPath)) fs.unlinkSync(claspJsonPath);
      execSync(
        `npx clasp create --title "${target.name}" --parentId "${target.spreadsheetId}" --rootDir ./src`,
        { stdio: 'inherit', cwd: rootDir }
      );
      const createdClasp = JSON.parse(fs.readFileSync(claspJsonPath, 'utf8'));
      target.scriptId = createdClasp.scriptId;
      registryUpdated = true;
      if (originalManifest !== null) {
        fs.writeFileSync(manifestPath, originalManifest);
      }
      console.log(`Script ID baru tersimpan untuk ${target.name}: ${target.scriptId}`);
    }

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
  if (registryUpdated) {
    fs.writeFileSync(registryPath, JSON.stringify(registry, null, 2) + '\n');
    console.log('\nscripts-registry.json diperbarui dengan Script ID baru.');
  }
  if (originalClasp !== null) {
    fs.writeFileSync(claspJsonPath, originalClasp);
  } else if (fs.existsSync(claspJsonPath)) {
    fs.unlinkSync(claspJsonPath);
  }
}
