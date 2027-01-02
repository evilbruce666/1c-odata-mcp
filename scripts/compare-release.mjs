#!/usr/bin/env node
/**
 * Сравнение с выпущенной версией: одни и те же вызовы на поддельной 1С — кодом выпуска и нынешним.
 *
 *   npm run compare:release [-- --base <тег>] [--all]
 *
 * Ошибка — то, что ломает пользователя: вызов работал, а теперь отказ; поле ответа или документа пропало; значение
 * изменилось. Задуманное изменение вносится с причиной в test/fixtures/release-diff.json. --all печатает и добавленное.
 */
import { spawnSync } from "node:child_process";
import { cpSync, mkdirSync, mkdtempSync, readFileSync, rmSync, symlinkSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import process from "node:process";

const root = join(import.meta.dirname, "..");
const read = (file) => JSON.parse(readFileSync(join(root, file), "utf8"));
const out = (line = "") => process.stdout.write(`${line}\n`);
const i = process.argv.indexOf("--base");
const base = i > 0 ? process.argv[i + 1] : `v${read("test/fixtures/api-contract/release.json").version}`;
const work = mkdtempSync(join(tmpdir(), "1c-odata-compare-"));

function run(command, args, options = {}) {
  const r = spawnSync(command, args, { cwd: root, maxBuffer: 1 << 28, ...options });
  if (r.status !== 0) {
    process.stderr.write(`${command} ${args.slice(0, 3).join(" ")}: код ${r.status}\n${r.stdout ?? ""}${r.stderr ?? ""}\n`);
    rmSync(work, { recursive: true, force: true });
    process.exit(2);
  }
  return r.stdout;
}

/** Прежний код с нынешними тестами: вопросы одинаковые, отличается только src. */
function oldTree() {
  const dir = join(work, "old");
  mkdirSync(dir);
  run("tar", ["-x", "-C", dir], { input: run("git", ["archive", base]) });
  rmSync(join(dir, "test"), { recursive: true, force: true });
  cpSync(join(root, "test"), join(dir, "test"), { recursive: true });
  cpSync(join(root, "vitest.config.ts"), join(dir, "vitest.config.ts"));
  // Аргументы подбираются по нынешнему манифесту там, где схемы выпуска не хватает помощникам тестов.
  cpSync(join(root, "manifest.json"), join(dir, "manifest.json"));
  symlinkSync(join(root, "node_modules"), join(dir, "node_modules"), "junction");
  return dir;
}

function answers(cwd, name) {
  const file = join(work, `${name}.json`);
  run("npx", ["vitest", "run", "test/release-answers.test.ts"], {
    cwd,
    env: { ...process.env, RELEASE_ANSWERS_OUT: file },
  });
  return JSON.parse(readFileSync(file, "utf8"));
}

/** Случайное при каждом вызове — не отличие. */
const RANDOM = new Set(["operationId", "expiresAt", "elapsedMs", "durationMs", "snapshot", "version"]);
/** Ссылка будущего объекта назначается при каждом предпросмотре заново. */
const NEW_REF = new Set(["payload.Ref_Key", "recordPath"]);
const maskRef = (v) => String(v).replace(/[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}/gi, "<новая ссылка>");
/** Длинный текст — с места, где он разошёлся. */
const change = (a, b) => {
  if (typeof a !== "string" || typeof b !== "string" || a.length + b.length < 160) return `${short(a)} → ${short(b)}`;
  let n = 0;
  while (n < a.length && a[n] === b[n]) n += 1;
  const from = Math.max(0, n - 20);
  return `…${short(a.slice(from, from + 88))} → …${short(b.slice(from, from + 88))}`;
};
const short = (v) => {
  const s = JSON.stringify(v) ?? "—";
  return s.length > 90 ? `${s.slice(0, 90)}…` : s;
};
function diff(before, after, path = "") {
  if (RANDOM.has(path.split(".").pop())) return [];
  if (before && after && typeof before === "object" && typeof after === "object") {
    return [...new Set([...Object.keys(before), ...Object.keys(after)])].flatMap((key) => {
      const at = Array.isArray(before) ? `${path}[${key}]` : path ? `${path}.${key}` : key;
      if (!(key in before)) return [{ kind: "добавлено", at, detail: short(after[key]) }];
      if (!(key in after)) return [{ kind: "пропало", at, detail: short(before[key]) }];
      return diff(before[key], after[key], at);
    });
  }
  if (before === after || (NEW_REF.has(path) && maskRef(before) === maskRef(after))) return [];
  return [{ kind: "изменилось", at: path, detail: change(before, after) }];
}

/** Меньше — прогон ничего не доказывает: сломались аргументы или поддельная 1С. Сейчас отвечают около 550 вызовов. */
const MIN_ANSWERED = 400;

const before = answers(oldTree(), "old");
const after = answers(root, "new");
rmSync(work, { recursive: true, force: true });

const answered = Object.values(before).filter((a) => !a.error).length;
if (answered < MIN_ANSWERED) {
  process.stderr.write(`Сравнивать нечего: код ${base} ответил на ${answered} вызовов из ${Object.keys(before).length}.\n`);
  process.exit(2);
}

const expected = read("test/fixtures/release-diff.json");
const used = new Set();
const broken = [];
const added = [];
for (const [call, was] of Object.entries(before)) {
  const now = after[call];
  if (was.error) {
    if (now && !now.error) added.push(`${call}: был отказ, теперь работает`);
    continue;
  }
  const found = !now
    ? [{ kind: "пропало", at: "инструмент", detail: "" }]
    : now.error
      ? [{ kind: "отказ", at: "вызов", detail: now.text }]
      : diff(was.data, now.data);
  for (const d of found) {
    const line = `${call} | ${d.kind} | ${d.at} | ${d.detail}`;
    if (d.kind === "добавлено") {
      added.push(line);
      continue;
    }
    const known = expected.findIndex((e) => new RegExp(e.match, "u").test(line));
    if (known < 0) broken.push(line);
    else used.add(known);
  }
}

out(`Сравнение с ${base}: вызовов ${Object.keys(before).length}, из них с ответом ${answered}; остальные не сравнивались.`);
out(`Задуманных отличий: ${used.size} из ${expected.length} описанных; добавлено в ответах: ${added.length}.`);
if (process.argv.includes("--all")) for (const line of added) out(`  + ${line}`);
const stale = expected.filter((_, n) => !used.has(n));
for (const e of stale) out(`Строка release-diff.json больше не нужна: ${e.match}`);
if (broken.length) {
  out(`\nОтличий без объяснения: ${broken.length}. Исправьте или внесите с причиной в test/fixtures/release-diff.json:`);
  for (const line of broken) out(`  - ${line}`);
}
process.exit(broken.length || stale.length ? 1 : 0);
