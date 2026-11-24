import test from 'node:test';
import assert from 'node:assert/strict';
import { followup, telemetry } from './pilot.mjs';
import { compare } from './compare.mjs';

test('telemetry distinguishes a reported zero from missing or incomplete costs', () => {
  const start = JSON.stringify({ type: 'step_start', part: { providerID: 'opencode', modelID: 'example', variant: 'high' } });
  const stop = JSON.stringify({ type: 'step_finish', part: { reason: 'stop', cost: 0 } });
  const truncated = JSON.stringify({ type: 'step_finish', part: { reason: 'tool-calls', cost: 0.02 } });
  const missingCost = JSON.stringify({ type: 'step_finish', part: { reason: 'tool-calls' } });
  assert.deepEqual(telemetry(`${start}\n${stop}`), {
    observed_models: ['opencode/example'], observed_variants: ['high'], reported_cost_usd: 0,
  });
  assert.deepEqual(telemetry(''), { observed_models: [], observed_variants: [], reported_cost_usd: null });
  assert.equal(telemetry(`${start}\n${truncated}`).reported_cost_usd, null);
  assert.equal(telemetry(`${start}\n${missingCost}\n${stop}`).reported_cost_usd, null);
});

test('follow-up ties a reproducible correction to the candidate that needed it', () => {
  const receipt = { schema: 'format-converter/pilot-run@1', task_id: 'resize', task_family: 'data-integrity', run_id: 'resize-1',
    baseline: 'a'.repeat(40), commit: 'b'.repeat(40) };
  const details = { rework_minutes: 0, missed_behavior: ' Overwrite lost the file. ',
    expected_behavior: ' Preserve the destination bytes. ', discriminating_check: ' Compare destination hashes. ', ignored: 'not stored' };
  assert.deepEqual(followup(receipt, details), { ...receipt, schema: 'format-converter/pilot-followup@1',
    rework_minutes: 0, missed_behavior: 'Overwrite lost the file.', expected_behavior: 'Preserve the destination bytes.',
    discriminating_check: 'Compare destination hashes.' });
  assert.throws(() => followup({ ...receipt, commit: null }, details), /candidate commit/);
  assert.throws(() => followup(receipt, { ...details, rework_minutes: -1 }), /rework_minutes/);
  assert.throws(() => followup(receipt, { ...details, discriminating_check: ' ' }), /discriminating_check/);
});

function run(model, changes = {}) {
  return { schema: 'format-converter/pilot-run@1', task_id: 'resize', task_family: 'data-integrity', run_id: model,
    baseline: 'a'.repeat(40), commit: 'b'.repeat(40), sample: 1, task_spec_sha256: 'spec', policy_sha256: 'policy', harness_sha256: 'harness',
    gate: { mode: 'live', verdict: 'ALLOWED' }, requested_model: model, observed_models: [model], agent_exit: 0,
    state: 'VERIFIED', verification: { status: 'VERIFIED' }, false_done: false, review: 'PASS', duration_ms: 8, reported_cost_usd: 0,
    ...changes };
}

test('compare matches live attempts and preserves missing telemetry', () => {
  const a = run('a');
  const b = run('b', { state: 'VERIFY_FAILED', verification: { status: 'VERIFY_FAILED', phase: 'acceptance' }, false_done: true,
    reported_cost_usd: null, observed_models: [] });
  const correction = { schema: 'format-converter/pilot-followup@1', run_id: 'a', task_id: a.task_id, baseline: a.baseline,
    commit: a.commit, rework_minutes: 0 };
  const report = compare([a, b, correction, run('a', { sample: 2 }), run('b', { sample: 2, harness_sha256: 'changed' }),
    run('b', { sample: 3, gate: { mode: 'offline', verdict: 'ALLOWED' } }),
    run('b', { sample: 4, state: 'FAILED', verification: null, review: null, failure_class: 'acceptance-failed', agent_exit: 1 }),
    run('b', { sample: 5, observed_models: ['other'] })], ['a', 'b']);
  assert.equal(report.matched_pairs, 1);
  assert.deepEqual(report.models.map((m) => [m.success, m.false_done, m.unmatched]), [[1, 0, 1], [0, 1, 1]]);
  assert.deepEqual(report.models[1].excluded, { 'not-live': 1, unresolved: 1, 'model-mismatch': 1 });
  assert.deepEqual(report.models[0].reported_cost_usd, { measured: 1, total: 0 });
  assert.deepEqual(report.models[1].reported_cost_usd, { measured: 0, total: null });
  assert.deepEqual(report.models[0].rework_minutes, { measured: 1, total: 0 });
  assert.throws(() => compare([a, { ...a, run_id: 'duplicate' }, b], ['a', 'b']), /duplicate scored sample/);
  assert.throws(() => compare([a, b, correction, correction], ['a', 'b']), /duplicate follow-up/);
});
