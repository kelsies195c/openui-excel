/** How long a recorded demo should take to arrive, before the last Excel frame. */
export const REPLAY_MS = 7000;

/** Gap between chunks so the sheet builds up at about the pace of a model. */
export function replayGap(chunks: number): number {
  if (chunks <= 1) return 0;
  return Math.round(REPLAY_MS / (chunks - 1));
}
