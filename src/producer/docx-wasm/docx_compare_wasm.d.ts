/* tslint:disable */
/* eslint-disable */

export function accept_tracked_changes(docx: Uint8Array | number[]): Uint8Array;

export function compare_docx(original: Uint8Array | number[], modified: Uint8Array | number[], options_json?: string | null): Uint8Array;

export function has_tracked_changes(docx: Uint8Array | number[]): boolean;

export function init_panic_hook(): void;

export function render_docx_to_html(docx: Uint8Array | number[]): string;

export function roundtrip_docx(docx: Uint8Array | number[]): Uint8Array;

export type InitInput = RequestInfo | URL | Response | BufferSource | WebAssembly.Module;

export interface InitOutput {
    readonly memory: WebAssembly.Memory;
    readonly accept_tracked_changes: (a: number, b: number, c: number) => void;
    readonly compare_docx: (a: number, b: number, c: number, d: number, e: number, f: number, g: number) => void;
    readonly has_tracked_changes: (a: number, b: number, c: number) => void;
    readonly init_panic_hook: () => void;
    readonly render_docx_to_html: (a: number, b: number, c: number) => void;
    readonly roundtrip_docx: (a: number, b: number, c: number) => void;
    readonly __wbindgen_export: (a: number, b: number, c: number) => void;
    readonly __wbindgen_export2: (a: number, b: number) => number;
    readonly __wbindgen_export3: (a: number, b: number, c: number, d: number) => number;
    readonly __wbindgen_externrefs: WebAssembly.Table;
    readonly __wbindgen_add_to_stack_pointer: (a: number) => number;
    readonly __wbindgen_export4: (a: number) => void;
    readonly __wbindgen_start: () => void;
}

export type SyncInitInput = BufferSource | WebAssembly.Module;

/**
 * Instantiates the given `module`, which can either be bytes or
 * a precompiled `WebAssembly.Module`.
 *
 * @param {{ module: SyncInitInput }} module - Passing `SyncInitInput` directly is deprecated.
 *
 * @returns {InitOutput}
 */
export function initSync(module: { module: SyncInitInput } | SyncInitInput): InitOutput;

/**
 * If `module_or_path` is {RequestInfo} or {URL}, makes a request and
 * for everything else, calls `WebAssembly.instantiate` directly.
 *
 * @param {{ module_or_path: InitInput | Promise<InitInput> }} module_or_path - Passing `InitInput` directly is deprecated.
 *
 * @returns {Promise<InitOutput>}
 */
export default function __wbg_init (module_or_path: { module_or_path: InitInput | Promise<InitInput> } | InitInput | Promise<InitInput>): Promise<InitOutput>;
