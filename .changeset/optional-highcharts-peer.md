---
"highcharts-editable-excel": patch
---

`highcharts` is now an optional peer dependency, like `chart.js`. A Chart.js-only project (`npm install highcharts-editable-excel chart.js`) no longer gets Highcharts installed by npm or pnpm. The library imports neither library at runtime, and the `/chartjs` entry and its type declarations work without Highcharts. If you export Highcharts charts, install `highcharts` (>= 11) yourself: package managers no longer add it or warn when it is missing.
