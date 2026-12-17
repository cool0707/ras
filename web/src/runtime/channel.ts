// Synchronous calls from one worker to another over shared memory: the worker that calls waits
// (`Atomics.wait`) until the other has answered, as the run time's calls wait (a program does not
// give way to the event loop). The other answers whenever it waits itself (`Hub.wait`, which the
// run time's `pause` calls) or is idle (`Hub.start` serves on a timer).
//
// A `Hub` is the answering end: it has one doorbell for all its `Line`s (one per worker that
// calls it), so that it can wait for any of them. A message is JSON with its bytes (`Uint8Array`)
// put after it, and goes in parts through the line's buffer when it is bigger.

/** The states of a line: what is in its buffer. */
const IDLE = 0;
/** A part of a request (more follow: the hub takes it and says `TAKEN`). */
const ASK_PART = 1;
const ASK = 2;
/** A part of an answer (more follow: the caller takes it and says `TAKEN`). */
const ANSWER_PART = 3;
const ANSWER = 4;
const TAKEN = 5;

/** Words before the bytes of a line: [0] its state, [1] the length of what is in it, [2] 1 when the calling end has gone. */
const HEAD = 16;

/** The size of a line's buffer. */
const LINE_BYTES = 4 << 20;

/** What a line is made of, as it is given to the worker at its calling end. */
export interface LineBuffers {
    line: SharedArrayBuffer;
    bell: SharedArrayBuffer;
}

/** A value with bytes in it, as it goes through a line: JSON (`{ $bytes: i }` for the `i`th bytes), then the bytes. */
function encode(value: unknown): Uint8Array {
    const blobs: Uint8Array[] = [];
    const json = JSON.stringify(value, (_k, v) => {
        if (v instanceof Uint8Array) return { $bytes: blobs.push(v) - 1 };
        if (v && typeof v === "object" && (v as { type?: string }).type === "Buffer" && Array.isArray((v as { data?: unknown }).data)) {
            // (A Buffer's toJSON.)
            return { $bytes: blobs.push(new Uint8Array((v as { data: number[] }).data)) - 1 };
        }
        if (typeof v === "bigint") return Number(v);
        if (v === undefined) return { $undefined: true };
        return v;
    });
    const text = new TextEncoder().encode(json);
    let size = 8 + text.length;
    for (const b of blobs) size += 4 + b.length;
    const out = new Uint8Array(size);
    const view = new DataView(out.buffer);
    view.setUint32(0, text.length, true);
    out.set(text, 4);
    let at = 4 + text.length;
    view.setUint32(at, blobs.length, true);
    at += 4;
    for (const b of blobs) {
        view.setUint32(at, b.length, true);
        out.set(b, at + 4);
        at += 4 + b.length;
    }
    return out;
}

function decode(bytes: Uint8Array): unknown {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const length = view.getUint32(0, true);
    const json = new TextDecoder().decode(bytes.subarray(4, 4 + length));
    let at = 4 + length;
    const count = view.getUint32(at, true);
    at += 4;
    const blobs: Uint8Array[] = [];
    for (let i = 0; i < count; i++) {
        const n = view.getUint32(at, true);
        blobs.push(bytes.slice(at + 4, at + 4 + n));
        at += 4 + n;
    }
    return JSON.parse(json, (_k, v) => {
        if (v && typeof v === "object") {
            if (typeof v.$bytes === "number") return blobs[v.$bytes];
            if (v.$undefined === true) return undefined;
        }
        return v;
    });
}

/** Waits while `state[0]` is `value` (the other end changes it). */
function waitWhile(state: Int32Array, value: number) {
    while (Atomics.load(state, 0) === value) Atomics.wait(state, 0, value, 1000);
}

/** Puts `message` into the line, part by part; the last part in the state `last` (the parts before in `part`). */
function send(state: Int32Array, data: Uint8Array, message: Uint8Array, part: number, last: number, ring: () => void) {
    for (let at = 0; ; ) {
        const n = Math.min(message.length - at, data.length);
        data.set(message.subarray(at, at + n));
        state[1] = n;
        at += n;
        const final = at >= message.length;
        Atomics.store(state, 0, final ? last : part);
        Atomics.notify(state, 0);
        ring();
        if (final) return;
        waitWhile(state, part);
    }
}

/** Takes a message out of the line (whose state is `part` or `last`), part by part. */
function receive(state: Int32Array, data: Uint8Array, part: number, last: number): Uint8Array {
    const parts: Uint8Array[] = [];
    for (;;) {
        const s = Atomics.load(state, 0);
        parts.push(data.slice(0, state[1]));
        if (s === last) break;
        Atomics.store(state, 0, TAKEN);
        Atomics.notify(state, 0);
        waitWhile(state, TAKEN);
        if (Atomics.load(state, 0) !== part && Atomics.load(state, 0) !== last) throw new Error("channel: broken message");
    }
    if (parts.length === 1) return parts[0];
    const all = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
    let at = 0;
    for (const p of parts) {
        all.set(p, at);
        at += p.length;
    }
    return all;
}

/** The calling end of a line: `call` waits for the hub's answer. */
export class Caller {
    private readonly state: Int32Array;
    private readonly data: Uint8Array;
    private readonly bell: Int32Array;

    constructor(buffers: LineBuffers) {
        this.state = new Int32Array(buffers.line, 0, HEAD / 4);
        this.data = new Uint8Array(buffers.line, HEAD);
        this.bell = new Int32Array(buffers.bell);
    }

    /** Asks the hub; its answer (what its handler returned, or threw: thrown here). */
    call(request: unknown): unknown {
        const ring = () => {
            Atomics.add(this.bell, 0, 1);
            Atomics.notify(this.bell, 0);
        };
        send(this.state, this.data, encode(request), ASK_PART, ASK, ring);
        // The hub takes the request, then answers.
        for (;;) {
            const s = Atomics.load(this.state, 0);
            if (s === ANSWER || s === ANSWER_PART) break;
            Atomics.wait(this.state, 0, s, 1000);
        }
        const answer = decode(receive(this.state, this.data, ANSWER_PART, ANSWER)) as { value?: unknown; error?: { message: string; props: Record<string, unknown> } };
        Atomics.store(this.state, 0, IDLE);
        if (answer.error) throw Object.assign(new Error(answer.error.message), answer.error.props);
        return answer.value;
    }

    /** This end has gone: the hub forgets the line. */
    close() {
        Atomics.store(this.state, 2, 1);
        Atomics.add(this.bell, 0, 1);
        Atomics.notify(this.bell, 0);
    }
}

/** A line of a hub. */
interface Line {
    state: Int32Array;
    data: Uint8Array;
    handler: (request: unknown) => unknown;
    /** Its request is being answered (the handler may wait, serving the hubs meanwhile: not this line again). */
    busy: boolean;
}

/** The hubs of this worker. */
const hubs = new Set<Hub>();

/** Answers what the lines of this worker's hubs have asked (while it waits for something else: the page). */
export function serveHubs() {
    for (const h of hubs) h.serve();
}

/** Waits until `state[0]` is no longer 0 (the page answered), answering meanwhile what the hubs are asked. */
export function waitAnswered(state: Int32Array) {
    while (Atomics.load(state, 0) === 0) {
        Atomics.wait(state, 0, 0, hubs.size ? 10 : 1000);
        serveHubs();
    }
}

/** The answering end of lines: `serve` answers what they ask; `wait` waits answering. */
export class Hub {
    private readonly bellBuffer = new SharedArrayBuffer(4);
    private readonly bell = new Int32Array(this.bellBuffer);
    private readonly lines = new Set<Line>();
    private timer: ReturnType<typeof setInterval> | null = null;

    /** A new line, whose requests `handler` answers: the buffers to give the worker that calls. */
    open(handler: (request: unknown) => unknown): LineBuffers {
        const line = new SharedArrayBuffer(HEAD + LINE_BYTES);
        hubs.add(this);
        this.lines.add({ state: new Int32Array(line, 0, HEAD / 4), data: new Uint8Array(line, HEAD), handler, busy: false });
        // (Answered while this worker is idle too.)
        if (this.timer === null) this.timer = setInterval(() => this.serve(), 4);
        return { line, bell: this.bellBuffer };
    }

    /** Answers what has been asked; the number of requests answered. */
    serve(): number {
        let count = 0;
        for (const line of [...this.lines]) {
            if (Atomics.load(line.state, 2) === 1) {
                this.lines.delete(line);
                continue;
            }
            const s = Atomics.load(line.state, 0);
            if (line.busy || (s !== ASK && s !== ASK_PART)) continue;
            line.busy = true;
            const request = decode(receive(line.state, line.data, ASK_PART, ASK));
            let answer: unknown;
            try {
                answer = { value: line.handler(request) };
            } catch (err) {
                const e = err as Error & Record<string, unknown>;
                const props: Record<string, unknown> = {};
                for (const k of ["code", "errno", "path", "syscall", "number", "description"]) if (e && e[k] !== undefined) props[k] = e[k];
                answer = { error: { message: String((e && e.message) || e), props } };
            }
            send(line.state, line.data, encode(answer), ANSWER_PART, ANSWER, () => {});
            line.busy = false;
            count++;
        }
        if (this.lines.size === 0 && this.timer !== null) {
            clearInterval(this.timer);
            this.timer = null;
            hubs.delete(this);
        }
        return count;
    }

    /** Waits `ms`, answering meanwhile what is asked. */
    wait(ms: number) {
        const end = Date.now() + ms;
        for (;;) {
            const rung = Atomics.load(this.bell, 0);
            this.serve();
            const left = end - Date.now();
            if (left <= 0) return;
            if (this.lines.size === 0) {
                Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, left);
                return;
            }
            Atomics.wait(this.bell, 0, rung, left);
        }
    }
}
