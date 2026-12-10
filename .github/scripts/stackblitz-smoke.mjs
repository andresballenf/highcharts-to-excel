// Opens an example project on StackBlitz in headless Chromium and waits until its dev server
// preview shows the rendered chart. Usage: node stackblitz-smoke.mjs <stackblitz-url> <screenshot.png>
// Exit 0 when the preview rendered the chart, 1 otherwise (the screenshot is written either way).
import { chromium } from '@playwright/test';

const [url, screenshot = 'stackblitz.png'] = process.argv.slice(2);
if (!url) {
  console.error('usage: node stackblitz-smoke.mjs <stackblitz-url> [screenshot.png]');
  process.exit(2);
}

const TIMEOUT_MS = 5 * 60_000;
const browser = await chromium.launch({ channel: 'chromium' });
const page = await browser.newPage({ viewport: { width: 1440, height: 900 } });
const errors = [];
page.on('pageerror', (error) => errors.push(String(error)));

/** The example page removes #fallback and enables #download once its chart exists. */
async function previewReady() {
  for (const frame of page.frames()) {
    if (!/webcontainer/.test(frame.url())) continue;
    try {
      const ready = await frame.evaluate(() => {
        const button = document.querySelector('#download');
        const chart = document.querySelector('#chart');
        const drawn = chart instanceof HTMLCanvasElement ? chart.width > 0 : Boolean(chart?.querySelector('svg'));
        return Boolean(button) && !button.disabled && !document.querySelector('#fallback') && drawn;
      });
      if (ready) return frame.url();
    } catch {
      // The frame navigated or is not ready yet; try again on the next poll.
    }
  }
  return null;
}

let readyUrl = null;
try {
  await page.goto(url, { waitUntil: 'domcontentloaded', timeout: 60_000 });
  const deadline = Date.now() + TIMEOUT_MS;
  while (Date.now() < deadline && !readyUrl) {
    readyUrl = await previewReady();
    if (!readyUrl) await page.waitForTimeout(5_000);
  }
} finally {
  await page.screenshot({ path: screenshot }).catch(() => {});
  console.log(
    'frames:',
    page
      .frames()
      .map((frame) => frame.url())
      .join('\n  '),
  );
  if (errors.length > 0) console.log('page errors:', errors.slice(0, 5).join('\n  '));
  await browser.close();
}

if (readyUrl) {
  console.log(`OK: the StackBlitz preview rendered the chart (${readyUrl})`);
} else {
  console.error(`FAILED: no preview with a rendered chart within ${TIMEOUT_MS / 1000}s for ${url}`);
  process.exit(1);
}
