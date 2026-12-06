// The Designer's clipboard: the controls copied, shared by every Designer panel of the window
// (the extension's) or of the page (the playground's).

import type { ClipboardSnapshot } from "./protocol";

export interface ClipboardContent {
	snapshot: ClipboardSnapshot;
	/** Copied controls (flat), used to allocate fresh names and IDs on paste. */
	controls: { id: string; type: string }[];
	/** The project the controls were copied in (their picture paths are relative to it). */
	projectKey: string;
	hasPicturePaths: boolean;
}

export class DesignerClipboard {
	private content: ClipboardContent | undefined;
	private readonly repetitions = new Map<string, number>();
	private readonly listeners = new Set<() => void>();
	/** Calls `listener` when something is copied; `dispose()` of the result stops it. */
	onDidChange(listener: () => void): { dispose(): void } {
		this.listeners.add(listener);
		return { dispose: () => this.listeners.delete(listener) };
	}
	get available() {
		return this.content !== undefined;
	}
	read() {
		return this.content;
	}
	write(content: ClipboardContent) {
		this.content = content;
		this.repetitions.clear();
		for (const l of [...this.listeners]) l();
	}
	/** How far (points) the next paste of the copied controls into `key` moves them. */
	nextOffset(key: string) {
		return 8 * ((this.repetitions.get(key) ?? 0) + 1);
	}
	pasted(key: string) {
		this.repetitions.set(key, (this.repetitions.get(key) ?? 0) + 1);
	}
	dispose() {
		this.listeners.clear();
	}
}
