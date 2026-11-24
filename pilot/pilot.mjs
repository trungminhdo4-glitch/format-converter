import { spawnSync } from 'node:child_process';
import { createHash, randomUUID } from 'node:crypto';
import { existsSync, mkdtempSync, readdirSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, isAbsolute, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { compare } from './compare.mjs';

const root = fileURLToPath(new URL('..', import.meta.url));
const workspace = resolve(root, '../..');
const manifest = JSON.parse(readFileSync(new URL('cases.json', import.meta.url), 'utf8'));
const digest = (bytes) => createHash('sha256').update(bytes).digest('hex');

function command(name, args, cwd) {
  const result = spawnSync(name, args, { cwd, windowsHide: true, timeout: 120_000 });
  if (result.error) throw result.error;
  if (result.status === null) throw new Error(`${name} terminated: ${result.signal}`);
  return result;
}

function git(repo, ...args) {
  const result = command('git', args, repo);
  if (result.status !== 0) throw new Error(`git ${args[0]} failed: ${result.stderr.toString().trim()}`);
  return result.stdout;
}

function testResult(result, expected) {
  const output = result.stderr.toString();
  const ran = Number(/^Ran (\d+) tests? in /m.exec(output)?.[1] ?? 0);
  const verdict = expected === 'pass'
    ? result.status === 0 && /^OK\s*$/m.test(output)
    : result.status === 1 && /^FAILED \(failures=[1-9]\d*\)\s*$/m.test(output);
  return { expected, exit: result.status, tests: ran, matched: verdict && ran === 1, ...(verdict && ran === 1 ? {} : { output }) };
}

export function replay(id, repo = root) {
  const task = Object.hasOwn(manifest.cases, id) && manifest.cases[id];
  if (!task) throw new Error(`unknown replay case: ${id}`);
  const parent = git(repo, 'rev-parse', `${task.reference}^`).toString().trim();
  if (parent !== task.base) throw new Error('reference commit does not match the pinned baseline');
  const tests = git(repo, 'show', `${task.reference}:test_format_convert.py`);
  const snapshot = mkdtempSync(join(tmpdir(), 'format-replay-'));
  const results = [];
  try {
    writeFileSync(join(snapshot, 'test_format_convert.py'), tests);
    for (const [label, commit] of [['base', task.base], ['reference', task.reference]]) {
      writeFileSync(join(snapshot, 'format_convert.py'), git(repo, 'show', `${commit}:format_convert.py`));
      for (const [test, expected] of [[task.regression, label === 'base' ? 'fail' : 'pass'], [task.guard, 'pass']]) {
        if (!test) continue;
        const run = command('python', ['-B', '-m', 'unittest', `test_format_convert.FormatConvertTests.${test}`], snapshot);
        results.push({ label, commit, test, ...testResult(run, expected) });
      }
    }
    return { case: id, family: task.family, grader_sha256: digest(tests), calibrated: results.every((r) => r.matched), results };
  } finally {
    // Only the snapshot just created by this process is removed.
    rmSync(snapshot, { recursive: true, force: true });
  }
}

// Store scalar telemetry only. A configured route is not proof of the model on the wire.
export function telemetry(stream) {
  const models = new Set();
  const efforts = new Set();
  const costs = [];
  let finished = false;
  for (const line of stream.split('\n')) {
    let event;
    try { event = JSON.parse(line); } catch { continue; }
    const part = event?.part;
    if (!part || !['step_start', 'step_finish'].includes(event.type)) continue;
    const { providerID, modelID, variant } = part;
    if ([providerID, modelID].every((value) => typeof value === 'string' && /^[\w./:-]{1,150}$/.test(value))) {
      models.add(`${providerID}/${modelID}`);
    }
    if (typeof variant === 'string' && /^[\w-]{1,32}$/.test(variant)) efforts.add(variant);
    if (event.type === 'step_finish') {
      costs.push(Number.isFinite(part.cost) && part.cost >= 0 ? part.cost : null);
      finished = part.reason === 'stop';
    }
  }
  return { observed_models: [...models], observed_variants: [...efforts],
    reported_cost_usd: finished && costs.length && costs.every((cost) => cost !== null) ? costs.reduce((sum, cost) => sum + cost, 0) : null };
}

function shadow(family) {
  const lab = join(workspace, 'opensource', 'agent-capability-lab');
  try {
    const result = command('python', ['-B', 'evals/route_shadow.py', 'recommend', '--family', family], lab);
    if (result.status !== 0) throw new Error('advisor failed');
    const report = JSON.parse(result.stdout.toString());
    if (report.family !== family || typeof report.recommendation !== 'string') throw new Error('invalid advisor output');
    return report;
  } catch {
    return { family, recommendation: 'NO_RECOMMENDATION', reasons: ['capability lab unavailable'] };
  }
}

const awModule = (file) => import(pathToFileURL(join(workspace, 'agent-workspace', file)).href);

async function runQueued(queuePath, taskId, family, model, policyFile, sampleArg = '1') {
  if (!/^[a-z0-9][a-z0-9-]{0,39}$/.test(taskId)) throw new Error('invalid task ID');
  if (!/^[a-z0-9][a-z0-9_-]{0,63}$/.test(family)) throw new Error('invalid task family');
  const sample = Number(sampleArg);
  if (!/^\d+$/.test(sampleArg) || !Number.isSafeInteger(sample) || sample < 1) throw new Error('sample must be a positive integer');
  const dir = realpathSync(queuePath);
  const [{ load }, { checkTask, gitTop }, { preflight, LOCK_FILE }, { runOne }, { supervise }, modelPolicy] = await Promise.all([
    awModule('queue.mjs'), awModule('aw.mjs'), awModule('gate.mjs'), awModule('worker.mjs'), awModule('supervisor.mjs'),
    import(pathToFileURL(join(workspace, 'school/model-policy/model-policy.mjs')).href),
  ]);
  if (gitTop(dir)) throw new Error('queue directory must be outside repositories');
  const item = load(dir).tasks[taskId];
  if (!item || item.state !== 'QUEUED') throw new Error(`task must already be queued: ${taskId}`);
  const bytes = readFileSync(item.task_file);
  const { task } = checkTask(item.task_file, { text: bytes.toString() });
  if (task.project_id !== 'format-converter') throw new Error('only Format Converter tasks are in scope');
  const taskSpec = Object.fromEntries(Object.entries(task)
    .filter(([field]) => !['repository_root', 'evidence_location'].includes(field)).sort(([a], [b]) => a.localeCompare(b)));
  const base = git(task.repository_root, 'rev-parse', 'HEAD').toString().trim();
  const policyBytes = readFileSync(policyFile);
  const policy = JSON.parse(policyBytes.toString());
  const harnessFiles = ['gate.mjs', 'worker.mjs', 'supervisor.mjs', 'verify.mjs'].map((file) => join(workspace, 'agent-workspace', file));
  const harnessSha = digest(JSON.stringify([...harnessFiles.map((file) => digest(readFileSync(file))),
    existsSync(LOCK_FILE) ? digest(readFileSync(LOCK_FILE)) : null]));
  const route = modelPolicy.route({ kind: 'code' });
  const catalog = modelPolicy.loadCatalog(join(workspace, 'school/model-policy/models.json'));
  const advice = shadow(family);
  const gate = preflight({ taskFile: item.task_file, bytes, digest: item.task_digest, policy, model });
  const started = performance.now();
  let run, evidence, executionError = false;
  if (gate.verdict === 'ALLOWED') {
    try {
      run = await runOne({ dir, policy, model, taskId, verifier: 'format-converter-pilot',
        supervisor: async (queue, id, worker, options) => {
          const result = await supervise(queue, id, worker, { ...options, policy });
          evidence = result.evidence;
          return result;
        } });
    } catch (error) {
      executionError = true;
      console.error(error.message);
    }
  }
  const claim = run?.observation?.outcome === 'READY';
  const verification = run?.verification ?? null;
  const rejected = verification?.status === 'VERIFY_FAILED' && ['acceptance', 'regression'].includes(verification.phase);
  const location = task.evidence_location;
  const evidenceDir = isAbsolute(location) && /\.[a-z0-9]+$/i.test(location) ? dirname(location) : location;
  const streamPath = evidence?.generation ? join(evidenceDir, `${taskId}.g${evidence.generation}.agent.jsonl`) : null;
  let stream = '';
  if (streamPath && existsSync(streamPath)) {
    try { stream = readFileSync(streamPath, 'utf8'); } catch (error) { console.error(error.message); }
  }
  const receipt = {
    schema: 'format-converter/pilot-run@1', task_id: taskId, task_family: family, task_sha256: digest(bytes),
    run_id: randomUUID(), sample, task_spec_sha256: digest(JSON.stringify(taskSpec)), policy_sha256: digest(policyBytes),
    harness_sha256: harnessSha,
    baseline: evidence?.events?.find((event) => event.claimed)?.base ?? base, commit: evidence?.head ?? null,
    planned_route: { ...modelPolicy.resolveTier(route.tier, catalog), table_id: route.tableId },
    requested_model: model, shadow: advice, gate,
    ...telemetry(stream),
    duration_ms: Math.round(performance.now() - started), state: run?.state ?? (executionError ? 'UNVERIFIABLE' : 'BLOCKED'),
    agent_exit: evidence?.agent_exit ?? null, failure_class: evidence?.failure_class ?? null,
    acceptance: evidence?.acceptance?.map((check) => ({ exit: check.exit, process_ok: check.job?.ok === true && check.reap?.ok === true })) ?? null,
    review: evidence?.independent_review?.verdict ?? null, verification,
    false_done: claim && (rejected || verification?.status === 'VERIFIED') ? rejected : null,
  };
  const file = join(dir, `${taskId}.${receipt.run_id}.pilot.json`);
  writeFileSync(file, JSON.stringify(receipt, null, 2) + '\n', { flag: 'wx' });
  return { file, ...receipt };
}

export function followup(receipt, details) {
  if (receipt?.schema !== 'format-converter/pilot-run@1' || !/^[a-f0-9]{40}$/.test(receipt.commit ?? '')) {
    throw new Error('follow-up requires a pilot receipt with a candidate commit');
  }
  const fields = ['missed_behavior', 'expected_behavior', 'discriminating_check'];
  if (!fields.every((field) => typeof details?.[field] === 'string' && details[field].trim() && details[field].length <= 500)) {
    throw new Error(`follow-up requires ${fields.join(', ')} (1–500 characters each)`);
  }
  if (!Number.isSafeInteger(details.rework_minutes) || details.rework_minutes < 0) throw new Error('invalid rework_minutes');
  return {
    schema: 'format-converter/pilot-followup@1', task_id: receipt.task_id, task_family: receipt.task_family,
    run_id: receipt.run_id ?? null, baseline: receipt.baseline, commit: receipt.commit, rework_minutes: details.rework_minutes,
    ...Object.fromEntries(fields.map((field) => [field, details[field].trim()])),
  };
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const [mode, ...args] = process.argv.slice(2);
  try {
    if (mode === 'replay' && args.length <= 1) {
      const reports = (args.length ? args : Object.keys(manifest.cases)).map((id) => replay(id));
      console.log(JSON.stringify(reports, null, 2));
      process.exitCode = reports.every((r) => r.calibrated) ? 0 : 10;
    } else if (mode === 'run' && [5, 6].includes(args.length)) {
      const report = await runQueued(...args);
      console.log(JSON.stringify(report, null, 2));
      process.exitCode = report.state === 'VERIFIED' ? 0 : report.state === 'BLOCKED' ? 11 : 10;
    } else if (mode === 'followup' && args.length === 2) {
      const [receipt, details] = args.map((file) => JSON.parse(readFileSync(file, 'utf8')));
      console.log(JSON.stringify(followup(receipt, details), null, 2));
    } else if (mode === 'compare' && args.length === 3) {
      const [dir, ...models] = args;
      const records = readdirSync(dir, { withFileTypes: true }).filter((entry) => entry.isFile() && /\.(pilot|followup)\.json$/.test(entry.name))
        .map((entry) => JSON.parse(readFileSync(join(dir, entry.name), 'utf8')));
      const report = compare(records, models);
      console.log(JSON.stringify(report, null, 2));
      process.exitCode = report.matched_pairs ? 0 : 11;
    } else throw new Error('usage: pilot.mjs replay [case] | run <queue> <task-id> <family> <model> <policy.json> [sample] | followup <receipt.json> <details.json> | compare <receipts-dir> <model-a> <model-b>');
  } catch (error) {
    console.error(error.message);
    process.exitCode = 2;
  }
}
