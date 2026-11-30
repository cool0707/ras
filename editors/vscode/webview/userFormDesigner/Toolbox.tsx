/* Ported from xlflow (https://github.com/harumiWeb/xlflow), MIT License,
   Copyright (c) 2026 harumiWeb. See THIRD_PARTY_NOTICES.md. */
import { ControlIcon } from "./ControlIcon";
import { controlMetadata } from "../../src/userForm/toolbox";
import type { ToolboxType } from "../../src/userForm/toolbox";
import type { DesignerStrings } from "../../src/userForm/protocol";

/** The drag data type of a control dragged from the Toolbox onto the canvas. */
export const TOOLBOX_DRAG_TYPE = "application/x-ras-userform-control";

export function Toolbox({
  selected,
  disabled,
  parentEditable = false,
  pageEditable = false,
  tabEditable = false,
  strings,
  onSelect,
  onDragStart,
  onDragEnd,
}: {
  selected?: ToolboxType;
  disabled: boolean;
  parentEditable?: boolean;
  pageEditable?: boolean;
  tabEditable?: boolean;
  strings: DesignerStrings;
  onSelect: (type?: ToolboxType) => void;
  /** A control is dragged from the Toolbox (it is placed where it is dropped). */
  onDragStart?: (type: ToolboxType) => void;
  /** The drag ended; `dropped` is false when it was cancelled or dropped elsewhere. */
  onDragEnd?: (dropped: boolean) => void;
}) {
  return (
    <aside
      class="toolbox"
      aria-label={strings.toolbox}
      onKeyDown={(event) => {
        if (event.key === "Escape") {
          event.preventDefault();
          onSelect(undefined);
        }
      }}
    >
      <h2>{strings.toolbox}</h2>
      <button
        type="button"
        title={strings.pointer}
        aria-pressed={!selected}
        onClick={() => onSelect(undefined)}
      >
        <ControlIcon name="Pointer" />
        <span class="toolbox-label">{strings.pointer}</span>
      </button>
      {(["commonControls", "containers"] as const).map((group) => (
        <section class="toolbox-group" key={group}>
          <h3>{strings[group]}</h3>
          {controlMetadata
            .filter(
              (control) =>
                ["Frame", "MultiPage", "TabStrip"].includes(control.type) ===
                (group === "containers"),
            )
            .map((control) => {
              const unavailable =
                disabled ||
                (control.type === "MultiPage" && !pageEditable) ||
                (control.type === "TabStrip" && !tabEditable);
              return (
                <button
                  type="button"
                  key={control.type}
                  data-toolbox-type={control.type}
                  title={control.type}
                  aria-pressed={selected === control.type}
                  disabled={unavailable}
                  draggable={!unavailable}
                  onClick={() => onSelect(control.type)}
                  onDragStart={(event) => {
                    if (unavailable || !event.dataTransfer) {
                      event.preventDefault();
                      return;
                    }
                    event.dataTransfer.setData(TOOLBOX_DRAG_TYPE, control.type);
                    event.dataTransfer.setData("text/plain", control.type);
                    event.dataTransfer.effectAllowed = "copy";
                    onDragStart?.(control.type);
                  }}
                  onDragEnd={(event) =>
                    onDragEnd?.(event.dataTransfer?.dropEffect !== "none")
                  }
                >
                  <ControlIcon name={control.type} />
                  <span class="toolbox-label">{control.type}</span>
                </button>
              );
            })}
        </section>
      ))}
      {disabled && <p class="notice">{strings.structuralReadOnly}</p>}
      {selected && (
        <p class="notice" role="status">
          {parentEditable
            ? pageEditable
              ? strings.pagePlacement
              : strings.parentPlacement
            : strings.placement}
        </p>
      )}
    </aside>
  );
}
