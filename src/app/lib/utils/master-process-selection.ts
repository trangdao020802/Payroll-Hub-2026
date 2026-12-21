import type { AERow } from "./master-ae-processing";

/** Where a Setting Master file stands: never processed, processed, or failed last time. */
export type MasterInputState = "new" | "processed" | "error";

export function masterInputState(row: Pick<AERow, "status">): MasterInputState {
  const status = String(row.status || "");
  if (status === "Success") return "processed";
  if (status.includes("Error")) return "error";
  return "new";
}

/** Files that can be processed: rows with a file attached. */
export function processableMasterInputs<T extends Pick<AERow, "fileObj">>(inputs: readonly T[]): T[] {
  return inputs.filter((row) => row.fileObj);
}

/**
 * Files to tick by default: everything not yet processed successfully.
 * Reprocessing a processed file reads it again and replaces the rows it
 * produced, including any edits, so it is never picked by default.
 */
export function defaultMasterProcessSelection(inputs: readonly AERow[]): Set<string> {
  return new Set(
    processableMasterInputs(inputs)
      .filter((row) => masterInputState(row) !== "processed")
      .map((row) => row.id),
  );
}

/** Ask which files to process only when some were processed before. */
export function needsMasterProcessChoice(inputs: readonly AERow[]): boolean {
  return processableMasterInputs(inputs).some((row) => masterInputState(row) === "processed");
}
