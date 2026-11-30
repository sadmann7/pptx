// Each phase runs for every job before the next phase starts, so a batch of
// text boxes costs two layouts instead of two per box. Shapes are absolutely
// positioned, so one box's style writes never change another's measurements.
export interface AutofitJob {
  // Returns false when the box can't be measured now.
  prepare(): boolean;
  measureWrapped(): void;
  // Returns true when the box needs a second, unwrapped measurement.
  prepareUnwrapped(): boolean;
  measureUnwrapped(): void;
  apply(): void;
}

// A job that throws drops out of the later phases without stopping the others,
// as a failing box used to fail alone.
function runPhase(
  jobs: readonly AutofitJob[],
  phase: (job: AutofitJob) => boolean | void,
): AutofitJob[] {
  const kept: AutofitJob[] = [];
  for (const job of jobs) {
    try {
      if (phase(job) !== false) kept.push(job);
    } catch {
      // The box keeps the size it rendered with.
    }
  }
  return kept;
}

export function runAutofitJobs(jobs: readonly AutofitJob[]): void {
  const prepared = runPhase(jobs, (job) => job.prepare());
  const measured = runPhase(prepared, (job) => job.measureWrapped());
  const unwrapped = runPhase(measured, (job) => job.prepareUnwrapped());
  const failedUnwrapped = new Set(unwrapped);
  for (const job of runPhase(unwrapped, (job) => job.measureUnwrapped())) {
    failedUnwrapped.delete(job);
  }
  runPhase(
    measured.filter((job) => !failedUnwrapped.has(job)),
    (job) => job.apply(),
  );
}

let openBatch: Set<AutofitJob> | null = null;

// Runs the job two frames from now, alongside every job scheduled before the
// first of those frames, which is when a per-job double rAF would also land.
// A job scheduled twice in one batch runs once.
export function scheduleAutofitJob(job: AutofitJob): void {
  if (openBatch) {
    openBatch.add(job);
    return;
  }

  const batch = new Set([job]);
  openBatch = batch;
  if (typeof requestAnimationFrame !== "function") {
    setTimeout(() => {
      openBatch = null;
      runAutofitJobs([...batch]);
    }, 0);
    return;
  }

  requestAnimationFrame(() => {
    openBatch = null;
    requestAnimationFrame(() => runAutofitJobs([...batch]));
  });
}
