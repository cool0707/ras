// What RAS on web's page (app/index.html, `vbeHost.ts`) and its code editor (app/editor.html,
// `vbe.ts`) tell each other, as `postMessage({ rasVbe: m })`. The editor is in a frame of the
// page, or in a tab the page opened (its `opener`): the same messages either way.

/** A text file of the embedded sources (`ras.toml`, `src/…`, `objects/…`, `forms/…`, `test/…`, `types/…`). */
export interface VbeFile {
    path: string;
    text: string;
}

/** A component of the workbook's VBA project (`vbaModules`): its code pane, as the VBE shows it. */
export interface VbaModule {
    name: string;
    kind: "standard" | "class" | "form" | "document";
    code: string;
    /** A form's controls: [name, type]. */
    controls?: [string, string][];
}

/** What became of a component converted to RAS (`convertVba`'s `modules`). */
export interface VbaConverted {
    name: string;
    /** The RAS file it became (`src/Module1.ras`). */
    path: string;
    procedures: string[];
    /** Statements that cannot run: `line` is of the RAS file, `source` the VBA statement. */
    partial: { procedure: string; stubs: { line: number; reason: string; source: string; raises: boolean }[] }[];
    /** Procedures that could not be converted at all. */
    kept: string[];
    /** What could not be converted outside the procedures: `line` of the RAS file. */
    notes: { line: number; message: string }[];
    /** For each line of the RAS file, the line of the VBA it was converted from (1-based; 0: none). */
    lines?: number[];
}

/** The VBA converted to RAS (spec §14.10.12): what the editor tells of it. */
export interface VbaConversion {
    /** The workbook could not be converted at all. */
    error?: string;
    modules?: VbaConverted[];
    /** Components not converted, with the reason. */
    skipped?: string[];
    /** What does not compile (`path:line: code message`): nothing runs then. */
    errors?: string[];
}

/** The workbook's VBA project, which the editor shows and edits (a workbook without RAS sources). */
export interface VbaProject {
    /** The code name of the workbook (`ThisWorkbook`). */
    workbook: string;
    /** As edited (the edits not saved included). */
    modules: VbaModule[];
    /** Null: not converted yet. */
    conversion: VbaConversion | null;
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
    /**
     * Why the program does not run the sources edited yet (with `stale`): `reloading`, it is
     * started again with them; `busy`, it runs a macro or shows a form (they are taken once it
     * is done); `errors`, they do not compile.
     */
    waiting?: "reloading" | "busy" | "errors" | null;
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
          /** The VBA project, shown and edited for a workbook whose macros are VBA (null: it has none, or its macros are RAS). */
          vba: VbaProject | null;
      }
    /** The VBA edited was converted again: `files` are the RAS sources it became (read-only). */
    | { type: "converted"; book: number; files: VbeFile[]; conversion: VbaConversion }
    | { type: "state"; state: VbeState }
    | { type: "print"; text: string; stream: "stdout" | "stderr" }
    | { type: "reveal"; path: string; line: number }
    /** The page is closed or reloaded: the editor is left without its workbook. */
    | { type: "bye" };

export type FromVbe =
    | { type: "ready" }
    | { type: "edit"; book: number; files: VbeFile[] }
    /** The VBA edited: the code of each component (by name). */
    | { type: "vba"; book: number; modules: Record<string, string> }
    /** `debug`: the debug run, which pauses at the procedure's first line while the browser's developer tools are open. */
    | { type: "run"; book: number; entry: string; debug?: boolean }
    | { type: "macros" }
    | { type: "apply"; book: number }
    | { type: "save"; as: boolean }
    | { type: "layout"; to: VbeLayout; view: VbeView }
    | { type: "close" }
    | { type: "workbook" };
