import { Chart } from 'chart.js/auto';
import { downloadChartJsAsXlsx } from 'highcharts-editable-excel/chartjs';

const canvas = document.querySelector<HTMLCanvasElement>('#chart')!;

const chart = new Chart(canvas, {
  type: 'bar',
  data: {
    labels: ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun'],
    datasets: [
      { type: 'bar', label: 'Revenue (k$)', data: [120, 135, 150, 142, 168, 181], yAxisID: 'y' },
      { type: 'line', label: 'Margin (%)', data: [32, 35, 38, 36, 41, 44], yAxisID: 'y1' },
    ],
  },
  options: {
    plugins: { title: { display: true, text: 'Monthly revenue and margin' } },
    scales: {
      y: { beginAtZero: true, title: { display: true, text: 'Revenue (k$)' } },
      y1: {
        position: 'right',
        max: 100,
        grid: { drawOnChartArea: false },
        title: { display: true, text: 'Margin (%)' },
      },
    },
  },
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
    const result = await downloadChartJsAsXlsx(chart, { filename: 'monthly-revenue' });
    status.textContent = `Downloaded ${result.filename}`;
  } catch (error) {
    status.textContent = `Export failed: ${error instanceof Error ? error.message : String(error)}`;
  } finally {
    button.disabled = false;
  }
});
