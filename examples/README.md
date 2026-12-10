# Examples

Small, complete integrations of `highcharts-editable-excel`. Each file imports from `highcharts-editable-excel`, except the plain-JavaScript page, which imports the built bundle `../../dist/index.js`. Highcharts and its exporting module are loaded the usual way for each setup.

| File | Setup | Needs in the host app |
| --- | --- | --- |
| `javascript/index.html` | Script tags (Highcharts CDN) + ES module | `pnpm build` first, then serve the **repository root** over HTTP (for example `npx vite` or `python3 -m http.server`) and open `/examples/javascript/`. ES modules do not load from `file://`. |
| `typescript/main.ts` | Plain TypeScript | `highcharts`. Contains every TypeScript snippet from the main README. |
| `react/ChartWithExcelExport.tsx` | React + `highcharts-react-official` | `react`, `highcharts`, `highcharts-react-official` |
| `angular/chart-excel.component.ts` | Angular standalone component, `ViewChild` + `Highcharts.chart` | `@angular/core`, `highcharts` |
| `vue/ChartWithExcelExport.vue` | Vue 3 `<script setup>` + `highcharts-vue` | `vue`, `highcharts`, `highcharts-vue` |
| `stackblitz/highcharts/` ([live](https://andresballenf.github.io/highcharts-to-excel/examples/highcharts/), [edit in StackBlitz](https://stackblitz.com/github/andresballenf/highcharts-to-excel/tree/main/examples/stackblitz/highcharts?file=src%2Fmain.ts)) | Runnable Vite + TypeScript project: column/line combo chart, context-menu item and a download button | Nothing: it installs the published `highcharts-editable-excel` and `highcharts` from npm (`npm install && npm run dev`) |
| `stackblitz/chartjs/` ([live](https://andresballenf.github.io/highcharts-to-excel/examples/chartjs/), [edit in StackBlitz](https://stackblitz.com/github/andresballenf/highcharts-to-excel/tree/main/examples/stackblitz/chartjs?file=src%2Fmain.ts)) | Runnable Vite + TypeScript project: Chart.js 4 bar/line combo chart via `highcharts-editable-excel/chartjs` and a download button | Nothing: it installs the published `highcharts-editable-excel` and `chart.js` from npm (`npm install && npm run dev`) |

The framework wrappers (`highcharts-react-official`, `highcharts-angular`, `highcharts-vue`) are your choice. They are **not** dependencies of this library, which only needs the Highcharts `Chart` instance. To use an example, copy the file into an app that has those packages installed.

## Typechecking in this repository

```bash
pnpm examples:typecheck
```

`examples/tsconfig.json` maps `highcharts-editable-excel` to `../src/index.ts`, so the examples are checked against the current source. React, Angular and the wrapper packages are not installed here, so `examples/shims.d.ts` declares the few symbols the examples use. Delete it in a real app. The `.vue` file and the HTML page are not typechecked. The `stackblitz/` projects are standalone (they use the published package, not `src/`) and are not part of this check.

## StackBlitz does not start the dev server

StackBlitz installs the dependencies and runs `npm run dev` by itself; there is nothing to press. If the editor opens with the files but the terminal stays empty and no preview appears, the browser could not load StackBlitz's WebContainer runtime, which is served from `w-credentialless-staticblitz.com` (and other `*.staticblitz.com` / `*.webcontainer.io` hosts). A DNS filter on the network (check with `dig +short w-credentialless-staticblitz.com`: a private address such as `192.168.x.x` means the router is answering instead of StackBlitz), an ad blocker or blocked third-party storage are the usual causes, and any other StackBlitz project fails the same way there. Allow those hosts, turn on secure DNS (DNS over HTTPS) in the browser, try another network, or use the live versions linked in the table above.
