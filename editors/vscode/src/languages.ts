/**
 * The language ids of RAS source: `ras`, and `ras-test` for the test files (`*.test.ras`), which
 * only exists so that the Explorer shows them with their own icon. Everything else treats both alike.
 */
export const RAS_LANGUAGES = ["ras", "ras-test"] as const;

/** Whether a document of this language id is RAS source (a module or a test file). */
export function isRasLanguage(languageId: string): boolean {
	return (RAS_LANGUAGES as readonly string[]).includes(languageId);
}
