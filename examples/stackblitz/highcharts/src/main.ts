import Highcharts from 'highcharts';
import 'highcharts/modules/exporting';
import { downloadHighchartsAsXlsx, installHighchartsExcelExport } from 'highcharts-editable-excel';

// Adds "Download editable Excel chart" to the context menu (☰) of every chart created afterwards.
installHighchartsExcelExport(Highcharts);

const chart = Highcharts.chart('chart', {
  title: { text: 'Monthly revenue and margin' },
  xAxis: { categories: ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun'] },
  yAxis: [{ title: { text: 'Revenue (k$)' } }, { title: { text: 'Margin (%)' }, opposite: true, max: 100 }],
  series: [
    { type: 'column', name: 'Revenue', data: [120, 135, 150, 142, 168, 181] },
    { type: 'line', name: 'Margin', yAxis: 1, data: [32, 35, 38, 36, 41, 44] },
  ],
});

const button = document.querySelector<HTMLButtonElement>('#download')!;
const status = document.querySelector<HTMLSpanElement>('#status')!;

// The page starts with a "chart has not loaded" note and a disabled button; the chart exists now.
document.querySelector('#fallback')?.remove();
button.disabled = false;

button.addEventListener('click', async () => {
  button.disabled = true;
  status.textContent = 'Exporting…';
  try {
    const result = await downloadHighchartsAsXlsx(chart, { filename: 'monthly-revenue' });
    status.textContent = `Downloaded ${result.filename}`;
  } catch (error) {
    status.textContent = `Export failed: ${error instanceof Error ? error.message : String(error)}`;
  } finally {
    button.disabled = false;
  }
});
