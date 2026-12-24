import js from '@eslint/js'
import globals from 'globals'
import reactHooks from 'eslint-plugin-react-hooks'
import reactRefresh from 'eslint-plugin-react-refresh'
import { defineConfig, globalIgnores } from 'eslint/config'

export default defineConfig([
  globalIgnores(['dist', 'release']),
  {
    files: ['**/*.{js,jsx}'],
    extends: [
      js.configs.recommended,
      reactHooks.configs.flat.recommended,
      reactRefresh.configs.vite,
    ],
    languageOptions: {
      globals: globals.browser,
      parserOptions: { ecmaFeatures: { jsx: true } },
    },
    rules: {
      // These two are React-Compiler purity checks. The app deliberately keeps a "latest state" ref
      // and syncs find-in-page highlights from the DOM in effects, so they stay visible as warnings.
      'react-hooks/refs': 'warn',
      'react-hooks/set-state-in-effect': 'warn',
    },
  },
  {
    // Electron main process + preload run in Node (CommonJS), not the browser
    files: ['electron.js', 'preload.js'],
    languageOptions: { sourceType: 'commonjs', globals: globals.node },
  },
])
