// The playground's pop-up menus (the explorer's and the editor's context menus, the drop-down of
// the .xlsm download): one shown at a time, closed by a click elsewhere, Escape or the window
// losing the focus, and moved through with ↑↓.

import { rasIcons } from "./icons";

export interface MenuItem {
    label: string;
    icon: string;
    key?: string;
    disabled?: boolean;
    run(): void;
}

let iconCount = 0;

/** A codicon, or one of the playground's own icons (icons.ts). */
export function codicon(name: string): HTMLElement {
    const i = document.createElement("i");
    i.setAttribute("aria-hidden", "true");
    const own = rasIcons[name];
    if (own) {
        i.className = "ras-icon";
        i.innerHTML = own(`ras-icon-${++iconCount}`);
    } else {
        i.className = `codicon codicon-${name}`;
    }
    return i;
}

let shown: { menu: HTMLElement; closed?: () => void } | null = null;
let listening = false;

/**
 * A menu of `items` ("-" a line between them) at (x, y) (kept inside the window), its first item focused. `escaped` is
 * called when Escape closes it (to put the focus back), `closed` whenever it is closed.
 */
export function showMenu(x: number, y: number, items: (MenuItem | "-")[], opts: { escaped?: () => void; closed?: () => void } = {}): HTMLElement {
    closeMenu();
    if (!listening) {
        listening = true;
        document.addEventListener("pointerdown", (e) => {
            if (shown && !shown.menu.contains(e.target as Node)) closeMenu();
        });
        window.addEventListener("blur", () => closeMenu());
    }
    const menu = document.createElement("div");
    menu.className = "menu";
    menu.setAttribute("role", "menu");
    for (const it of items) {
        if (it === "-") {
            const line = document.createElement("div");
            line.className = "menu-separator";
            line.setAttribute("role", "separator");
            menu.append(line);
            continue;
        }
        const b = document.createElement("button");
        b.className = "menu-item";
        b.setAttribute("role", "menuitem");
        b.disabled = !!it.disabled;
        const label = document.createElement("span");
        label.className = "menu-label";
        label.textContent = it.label;
        b.append(codicon(it.icon), label);
        if (it.key) {
            const key = document.createElement("span");
            key.className = "menu-key";
            key.textContent = it.key;
            b.append(key);
        }
        b.onclick = () => {
            closeMenu();
            it.run();
        };
        menu.append(b);
    }
    menu.addEventListener("keydown", (e) => {
        const all = [...menu.querySelectorAll<HTMLButtonElement>(".menu-item:not(:disabled)")];
        const at = all.indexOf(document.activeElement as HTMLButtonElement);
        if (e.key === "Escape") {
            closeMenu();
            opts.escaped?.();
        } else if (e.key === "ArrowDown") all[(at + 1) % all.length]?.focus();
        else if (e.key === "ArrowUp") all[(at - 1 + all.length) % all.length]?.focus();
        else return;
        e.preventDefault();
    });
    document.body.append(menu);
    const r = menu.getBoundingClientRect();
    menu.style.left = `${Math.max(4, Math.min(x, innerWidth - r.width - 4))}px`;
    menu.style.top = `${Math.max(4, Math.min(y, innerHeight - r.height - 4))}px`;
    shown = { menu, closed: opts.closed };
    menu.querySelector<HTMLButtonElement>(".menu-item:not(:disabled)")?.focus();
    return menu;
}

export function closeMenu(): void {
    const s = shown;
    shown = null;
    s?.menu.remove();
    s?.closed?.();
}
