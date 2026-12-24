# React + Vite

This template provides a minimal setup to get React working in Vite with HMR and some ESLint rules.

Currently, two official plugins are available:

- [@vitejs/plugin-react](https://github.com/vitejs/vite-plugin-react/blob/main/packages/plugin-react) uses [Oxc](https://oxc.rs)
- [@vitejs/plugin-react-swc](https://github.com/vitejs/vite-plugin-react/blob/main/packages/plugin-react-swc) uses [SWC](https://swc.rs/)

## React Compiler

The React Compiler is not enabled on this template because of its impact on dev & build performances. To add it, see [this documentation](https://react.dev/learn/react-compiler/installation).

## Expanding the ESLint configuration

If you are developing a production application, we recommend using TypeScript with type-aware lint rules enabled. Check out the [TS template](https://github.com/vitejs/vite/tree/main/packages/create-vite/template-react-ts) for information on how to integrate TypeScript and [`typescript-eslint`](https://typescript-eslint.io) in your project.

## Updating the app without losing notes

- Notes are stored in `src/storage.js`'s primary backend: Capacitor Preferences (phone), a file in the app's
  userData folder (Electron), or localStorage (browser). Older localStorage data is migrated automatically.
- Keep `appId` (`com.wordspace.app`) and, on Android/iOS, the **same signing key/team** for every release.
  A different id or key installs as a *new* app with empty storage.
- Bump `version` in `package.json` for each release (and Android `versionCode` / iOS build number).
  On the first launch of a new version the app saves the old data to a `:pre-update` backup.
- After `npm install`, run `npx cap sync` so the new `@capacitor/preferences` plugin is added to the native projects.

## Back gesture / Back button

- On the phone app, Android's swipe-back and Back button are handled by `@capacitor/app` (see "system Back" in `src/App.jsx`):
  Back closes the top-most layer (menu, dialog, open entry, Folders tab...) and only exits from the bare home screen.
- After pulling this change run `npm install` and `npx cap sync` so the plugin is added to the native project, then rebuild the app.
- In a browser/PWA the same layers are driven by browser history instead.
