const RUN = 'format-converter/pilot-run@1';
const FOLLOWUP = 'format-converter/pilot-followup@1';
const scoredFailures = new Set(['timeout', 'timeout-checks-green', 'scope-violation', 'acceptance-failed',
  'no-change', 'checks-green-uncommitted', 'checks-green-dirty-tree']);

function outcome(run) {
  if (run.gate?.mode !== 'live' || run.gate.verdict !== 'ALLOWED') return 'not-live';
  if (!run.run_id || !run.task_spec_sha256 || !run.policy_sha256 || !run.harness_sha256 || !Number.isSafeInteger(run.sample) || run.sample < 1) {
    return 'missing-comparison-data';
  }
  if (run.observed_models?.length && !run.observed_models.includes(run.requested_model)) return 'model-mismatch';
  if (run.state === 'VERIFIED' && run.verification?.status === 'VERIFIED') return 'success';
  if (run.review === 'FAIL' || (scoredFailures.has(run.failure_class) && (run.agent_exit === 0 || run.failure_class.startsWith('timeout'))) ||
      (run.verification?.status === 'VERIFY_FAILED' && ['acceptance', 'regression'].includes(run.verification.phase))) return 'failure';
  return 'unresolved';
}

const key = (r) => JSON.stringify([r.task_family, r.task_id, r.baseline, r.task_spec_sha256, r.policy_sha256, r.harness_sha256, r.sample]);
const number = (value) => Number.isFinite(value) && value >= 0;

function summary(rows, corrections) {
  const metric = (values) => {
    const measured = values.filter(number);
    return { measured: measured.length, total: measured.length ? measured.reduce((a, b) => a + b, 0) : null };
  };
  return {
    success: rows.filter(({ result }) => result === 'success').length,
    false_done: rows.filter(({ run }) => run.false_done === true).length,
    false_done_evaluated: rows.filter(({ run }) => typeof run.false_done === 'boolean').length,
    review_rejections: rows.filter(({ run }) => run.review === 'FAIL').length,
    reviews_evaluated: rows.filter(({ run }) => ['PASS', 'FAIL'].includes(run.review)).length,
    reported_model: rows.filter(({ run }) => run.observed_models?.includes(run.requested_model)).length,
    duration_ms: metric(rows.map(({ run }) => run.duration_ms)),
    reported_cost_usd: metric(rows.map(({ run }) => run.reported_cost_usd)),
    rework_minutes: metric(rows.map(({ run }) => {
      const correction = corrections.get(run.run_id);
      return correction?.commit === run.commit && correction.task_id === run.task_id && correction.baseline === run.baseline
        ? correction.rework_minutes : null;
    })),
  };
}

export function compare(records, models) {
  if (models.length !== 2 || !models.every(Boolean) || models[0] === models[1]) throw new Error('choose two distinct model IDs');
  const corrections = new Map();
  for (const record of records.filter((r) => r?.schema === FOLLOWUP && r.run_id)) {
    if (corrections.has(record.run_id)) throw new Error(`duplicate follow-up for run ${record.run_id}`);
    corrections.set(record.run_id, record);
  }
  const cohorts = models.map((model) => {
    const runs = new Map();
    const excluded = {};
    for (const run of records.filter((r) => r?.schema === RUN && r.requested_model === model)) {
      const result = outcome(run);
      if (!['success', 'failure'].includes(result)) {
        excluded[result] = (excluded[result] ?? 0) + 1;
        continue;
      }
      const identity = key(run);
      if (runs.has(identity)) throw new Error(`duplicate scored sample for ${model}, ${run.task_id}, sample ${run.sample}`);
      runs.set(identity, { run, result });
    }
    return { model, runs, excluded };
  });
  const pairs = [...cohorts[0].runs.keys()].filter((id) => cohorts[1].runs.has(id)).sort();
  const tasks = new Set(pairs.map((id) => cohorts[0].runs.get(id).run.task_id));
  return {
    matched_pairs: pairs.length, matched_tasks: [...tasks].sort(),
    models: cohorts.map(({ model, runs, excluded }) => ({
      model, excluded, unmatched: runs.size - pairs.length, ...summary(pairs.map((id) => runs.get(id)), corrections),
    })),
  };
}
