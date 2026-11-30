import { describe, expect, it } from "vitest";

import {
  type AutofitJob,
  runAutofitJobs,
  scheduleAutofitJob,
} from "../../renderer/autofit";

function recordingJob(
  name: string,
  log: string[],
  options: { canPrepare?: boolean; needsUnwrapped?: boolean } = {},
): AutofitJob {
  return {
    prepare: () => {
      log.push(`${name}.prepare`);
      return options.canPrepare ?? true;
    },
    measureWrapped: () => log.push(`${name}.measureWrapped`),
    prepareUnwrapped: () => {
      log.push(`${name}.prepareUnwrapped`);
      return options.needsUnwrapped ?? false;
    },
    measureUnwrapped: () => log.push(`${name}.measureUnwrapped`),
    apply: () => log.push(`${name}.apply`),
  };
}

function nextFrames(count: number): Promise<void> {
  return new Promise((resolve) => {
    const step = (left: number) =>
      left === 0
        ? resolve()
        : requestAnimationFrame(() => {
            step(left - 1);
          });
    step(count);
  });
}

describe("runAutofitJobs", () => {
  it("finishes each phase for every job before starting the next", () => {
    const log: string[] = [];
    runAutofitJobs([
      recordingJob("a", log, { needsUnwrapped: true }),
      recordingJob("b", log),
    ]);
    expect(log).toEqual([
      "a.prepare",
      "b.prepare",
      "a.measureWrapped",
      "b.measureWrapped",
      "a.prepareUnwrapped",
      "b.prepareUnwrapped",
      "a.measureUnwrapped",
      "a.apply",
      "b.apply",
    ]);
  });

  it("skips a job that can't be measured now", () => {
    const log: string[] = [];
    runAutofitJobs([
      recordingJob("detached", log, { canPrepare: false }),
      recordingJob("mounted", log),
    ]);
    expect(log.filter((entry) => entry.startsWith("detached"))).toEqual([
      "detached.prepare",
    ]);
    expect(log).toContain("mounted.apply");
  });
});

describe("scheduleAutofitJob", () => {
  it("runs jobs scheduled in the same frame together, once each", async () => {
    const log: string[] = [];
    const a = recordingJob("a", log);
    const b = recordingJob("b", log);
    scheduleAutofitJob(a);
    scheduleAutofitJob(b);
    scheduleAutofitJob(a);
    expect(log).toEqual([]);

    await nextFrames(3);
    expect(log).toEqual([
      "a.prepare",
      "b.prepare",
      "a.measureWrapped",
      "b.measureWrapped",
      "a.prepareUnwrapped",
      "b.prepareUnwrapped",
      "a.apply",
      "b.apply",
    ]);
  });

  it("starts a new batch for a job scheduled after the first frame", async () => {
    const log: string[] = [];
    scheduleAutofitJob(recordingJob("early", log));
    await nextFrames(1);
    scheduleAutofitJob(recordingJob("late", log));
    await nextFrames(1);
    expect(log.at(-1)).toBe("early.apply");
    expect(log.some((entry) => entry.startsWith("late"))).toBe(false);

    await nextFrames(2);
    expect(log.at(-1)).toBe("late.apply");
  });
});

describe("runAutofitJobs failures", () => {
  it("keeps measuring the other boxes when one throws", () => {
    const log: string[] = [];
    const failing = recordingJob("failing", log);
    failing.measureWrapped = () => {
      throw new Error("layout failed");
    };
    expect(() =>
      runAutofitJobs([failing, recordingJob("ok", log)]),
    ).not.toThrow();
    expect(log).toContain("ok.apply");
    expect(log).not.toContain("failing.apply");
  });
});
