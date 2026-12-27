// Bun sets `isStandaloneExecutable` in a program built with `bun build
// --compile`. Its types do not declare it, and Node has no `Bun` global.
/** Whether this program is one that `bun build --compile` made, with its runtime inside. */
export const isCompiled = (): boolean => typeof globalThis.Bun !== 'undefined' && Reflect.get(globalThis.Bun, 'isStandaloneExecutable') === true;
