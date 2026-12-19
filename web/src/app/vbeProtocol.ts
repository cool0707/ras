// What RAS on web's page (app/index.html, `vbeHost.ts`) and its code editor (app/editor.html,
// `vbe.ts`) tell each other, as `postMessage({ rasVbe: m })`. The editor is in a frame of the
// page, or in a tab the page opened (its `opener`): the same messages either way.

/** A text file of the embedded sources (`ras.toml`, `src/…`, `objects/…`, `forms/…`, `test/…`, `types/…`). */
export interface VbeFile {
    path: string;
    text: string;
}

/** The editor's tabs, handed from one editor to the next when the layout is switched. */
export interface VbeView {
    tabs: string[];
    active: string;
}

/** Where the editor is shown: beside the workbook in the page, or in a tab of its own. */
export type VbeLayout = "side" | "window";

/** The macros as the page has them. */
export interface VbeState {
    /** off: not enabled; running: the program runs; stopped: compiled, the program ended. */
    macros: "off" | "running" | "stopped";
    /** The sources were edited since the program running (or stopped) was compiled. */
    stale: boolean;
    /** The workbook has changes not saved. */
    dirty: boolean;
}

export type ToVbe =
    | {
          type: "load";
          /** The workbook open in the page (counted): edits of another one are ignored. */
          book: number;
          name: string;
          /** null: no workbook is open. */
          files: VbeFile[] | null;
          /** Why the sources cannot be edited (the VBA converted); null: they can. */
          readOnly: string | null;
          /** What to tell when there are no sources (null: that the workbook has none; one can be made unless `readOnly`). */
          empty: string | null;
          /** The code names of the sheets and their ActiveX controls (as `compile` takes them). */
          sheets: string[];
          sheetControls: unknown;
          state: VbeState;
          layout: VbeLayout;
          view: VbeView | null;
          /** What the macros printed so far (the page's 出力). */
          immediate: string;
      }
    | { type: "state"; state: VbeState }
    | { type: "print"; text: string; stream: "stdout" | "stderr" }
    | { type: "reveal"; path: string; line: number }
    /** The page is closed or reloaded: the editor is left without its workbook. */
    | { type: "bye" };

export type FromVbe =
    | { type: "ready" }
    | { type: "edit"; book: number; files: VbeFile[] }
    | { type: "run"; book: number; entry: string }
    | { type: "macros" }
    | { type: "apply"; book: number }
    | { type: "save"; as: boolean }
    | { type: "layout"; to: VbeLayout; view: VbeView }
    | { type: "close" }
    | { type: "workbook" };
