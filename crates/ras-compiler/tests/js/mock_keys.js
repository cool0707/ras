// A host that plays a user pressing keys and the mouse on a form (spec §14.10.7): each key
// comes as KeyDown, KeyPress (for a key that types), the input of the text box and KeyUp, as
// the form's panel reports them.
"use strict";
const keystroke = (key, keyCode, text, seq, keyAscii) => [
    { t: "key", control: "txtCode", event: "KeyDown", keyCode, shift: 0 },
    ...(keyAscii === undefined ? [] : [{ t: "keypress", control: "txtCode", keyAscii }]),
    ...(text === undefined ? [] : [{ t: "input", control: "txtCode", text, seq, selStart: text.length }]),
    { t: "key", control: "txtCode", event: "KeyUp", keyCode, shift: 0 },
];
const script = [
    { t: "focus", control: "txtCode" },
    ...keystroke("1", 49, "1", 1, 49),
    ...keystroke("x", 88, "1x", 2, 120), // typed as X
    ...keystroke("-", 189, "1X-", 3, 45), // refused by KeyPress
    ...keystroke("Delete", 46, "X", 4), // refused by KeyDown
    ...keystroke("Escape", 27, undefined, 0, 27),
    { t: "key", event: "KeyDown", keyCode: 13, shift: 2 },
    { t: "mouse", control: "lblHit", event: "MouseDown", button: 2, shift: 1, x: 3.5, y: 4 },
    { t: "mouse", control: "lblHit", event: "MouseUp", button: 2, shift: 1, x: 3.5, y: 4 },
    { t: "click", control: "lblHit" },
    { t: "close" },
];
let id = 0;
let queue = [];
module.exports = {
    formHost: {
        send(msg) {
            if (msg.t === "show") {
                id = msg.id;
                queue = script.slice();
            } else if (msg.t === "update") {
                for (const c of msg.controls) if (c.name === "txtCode") console.log(`draw ${c.state.Text} seq=${c.inputSeq}`);
            } else if (msg.t === "error") {
                console.log(`error ${msg.message}`);
            }
        },
        receive() {
            const next = queue.shift();
            return next ? { ...next, id } : { t: "disconnected" };
        },
    },
};
