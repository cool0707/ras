// The other Excels a program starts (`CreateObject("Excel.Application")`), each a worker that the
// page starts when the worker of the program asks (`startExcel`): that worker waits for it, and a
// worker that waits cannot start one of its own. They share the files of the program's worker
// (runtime/sharedfs.ts) and are ended with it.

import type { FromWorker } from "./worker";

/** The other Excels started for a worker (and those they started), ended together (`end`). */
export class OtherExcels {
    private readonly workers = new Set<Worker>();
    /** Those the program's worker started, by their ids. */
    private readonly top = new Map<number, Worker>();

    /**
     * `url`: the script of the workers (the page's worker script); `print`: what they print
     * (their errors).
     */
    constructor(
        private readonly url: string,
        private readonly print: (text: string, stream: "stdout" | "stderr") => void,
    ) {}

    /**
     * Takes a message of the program's worker (or of `own`'s: the ids of those a worker started)
     * that asks for another Excel (true), or leaves it (false).
     */
    handle(m: FromWorker, own: Map<number, Worker> = this.top): boolean {
        if (m.type === "startExcel") {
            const worker = new Worker(this.url, { type: "module" });
            const alive = new Int32Array(m.instance.alive);
            const theirs = new Map<number, Worker>();
            worker.onmessage = (e: MessageEvent<FromWorker>) => {
                if (e.data.type === "output") this.print(e.data.text, e.data.stream);
                else this.handle(e.data, theirs);
            };
            worker.onerror = (e) => {
                Atomics.store(alive, 0, 0);
                this.print(`${e.message}\n`, "stderr");
            };
            worker.postMessage(m.instance);
            this.workers.add(worker);
            own.set(m.id, worker);
            return true;
        }
        if (m.type === "endExcel") {
            const worker = own.get(m.id);
            own.delete(m.id);
            if (worker) {
                worker.terminate();
                this.workers.delete(worker);
            }
            return true;
        }
        return false;
    }

    /** Ends them all (the program's worker ended). */
    end() {
        for (const w of this.workers) w.terminate();
        this.workers.clear();
        this.top.clear();
    }
}

/** The other Excels of the program run by `worker`: ended when it is terminated. */
export function otherExcels(worker: Worker, url: string, print: (text: string, stream: "stdout" | "stderr") => void): OtherExcels {
    const excels = new OtherExcels(url, print);
    const terminate = worker.terminate.bind(worker);
    worker.terminate = () => {
        excels.end();
        terminate();
    };
    return excels;
}
