/**
 * Monaco, configured for scripts: JavaScript with the script API's typings
 * (IntelliSense, hovers, type checks from JSDoc), the app's light or dark
 * theme. Part of the lazily loaded editor chunk; nothing here is in the main
 * bundle.
 *
 * Workers: MonacoEnvironment.getWorker hands Monaco Vite-bundled workers
 * (`?worker`). Monaco's own fallback for the editor worker is a
 * `new URL('…?esm', import.meta.url)` that Vite turns into an unbundled data
 * URL, which cannot load; the TypeScript worker is the same module Monaco
 * points at, so Vite emits it once.
 */
import EditorWorker from 'monaco-editor/editor/editor.worker?worker'
import TypeScriptWorker from 'monaco-editor/languages/features/typescript/ts.worker?worker'
import * as monaco from './monaco-lite'
import { SCRIPT_API_DTS, SCRIPT_API_DTS_PATH } from '../api-types'

let configured = false

export function setupMonaco(): typeof monaco {
  if (configured) return monaco
  configured = true
  ;(globalThis as { MonacoEnvironment?: unknown }).MonacoEnvironment = {
    getWorker: (_moduleId: string, label: string) => (label === 'typescript' || label === 'javascript' ? new TypeScriptWorker() : new EditorWorker()),
  }
  const js = monaco.typescript.javascriptDefaults
  js.setCompilerOptions({
    target: monaco.typescript.ScriptTarget.ES2020,
    allowNonTsExtensions: true,
    allowJs: true,
    checkJs: true,
    // Scripts run in a worker without the DOM; only the language and the script API are available.
    lib: ['es2022'],
    noImplicitAny: false,
    strict: false,
  })
  js.setDiagnosticsOptions({
    noSemanticValidation: false,
    noSyntaxValidation: false,
    // A script's body runs inside an async function: top-level await and return are allowed.
    diagnosticCodesToIgnore: [2393, 2451, 1108, 1375, 1378, 80001, 80004, 80005, 7044, 7043, 7045, 7046, 7047, 7048, 7049, 7050],
  })
  js.addExtraLib(SCRIPT_API_DTS, SCRIPT_API_DTS_PATH)
  monaco.editor.defineTheme('sa-dark', { base: 'vs-dark', inherit: true, rules: [], colors: { 'editor.background': '#1e1f22' } })
  return monaco
}

export function monacoTheme(scheme: 'light' | 'dark'): string {
  return scheme === 'dark' ? 'sa-dark' : 'vs'
}

export { monaco }
