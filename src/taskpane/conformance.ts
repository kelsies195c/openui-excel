export interface ConformanceStamp {
  passed: number;
  failed: number;
  rendererPassed: number;
  rendererFailed: number;
}

/** The pane footer. The numbers come from the conformance script, not from a literal in the pane. */
export function conformanceLabel(stamp: ConformanceStamp): string {
  const total = stamp.passed + stamp.failed;
  const renderer = stamp.rendererPassed + stamp.rendererFailed;
  return `OpenUI 1.0 conformance ${stamp.passed}/${total} · renderer ${stamp.rendererPassed}/${renderer}`;
}
