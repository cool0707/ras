// The files of the UserForm Designer: a form is forms/<Name>.form.json, its code-behind
// forms/<Name>.ras. Shared by the extension's Designer and the playground's.

/** The id of the Designer's custom editor (package.json `customEditors`). */
export const designerViewType = "ras.userFormDesigner";
export const FORM_SUFFIX = ".form.json";

/** The name the file name gives a FormSpec: `<Name>` of `<Name>.form.json` (a path with `/`). */
export function formNameOfPath(specPath: string): string | undefined {
	const base = specPath.slice(specPath.lastIndexOf("/") + 1);
	return base.toLowerCase().endsWith(FORM_SUFFIX) && base.length > FORM_SUFFIX.length ? base.slice(0, -FORM_SUFFIX.length) : undefined;
}

/** The file name of the code-behind of the FormSpec `specPath` (a path with `/`): `<Name>.ras`. */
export function codeBehindName(specPath: string): string {
	const base = specPath.slice(specPath.lastIndexOf("/") + 1);
	return `${formNameOfPath(specPath) ?? base.replace(/\.json$/i, "")}.ras`;
}
