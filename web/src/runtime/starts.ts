/**
 * The requests of the run mode that run what the user started: a workbook these changed is told
 * of again (not one a `Change` handler writes to as cells are typed into), and the files that
 * changed since the program was given them are given again before them (RAS on web).
 */
export const STARTS = new Set(["run", "macro", "control", "click", "key", "ribbon", "doubleClick", "rightClick"]);
