const urlInput = document.getElementById('url');
const emailInput = document.getElementById('email');
const passwordInput = document.getElementById('password');
const instructionsInput = document.getElementById('instructions');
const includeConsoleInput = document.getElementById('includeConsole');
const fullScanBtn = document.getElementById('fullScanBtn');
const customScanBtn = document.getElementById('customScanBtn');
const progressWrap = document.getElementById('progressWrap');
const progressBadge = document.getElementById('progressBadge');
const barFill = document.getElementById('barFill');
const logBox = document.getElementById('logBox');
const resultBox = document.getElementById('resultBox');
const resultTitle = document.getElementById('resultTitle');
const resultSummary = document.getElementById('resultSummary');
const downloadBtn = document.getElementById('downloadBtn');
const errorText = document.getElementById('errorText');

let polling = null;

function setButtonsDisabled(disabled) {
  fullScanBtn.disabled = disabled;
  customScanBtn.disabled = disabled;
}

async function startScan(mode) {
  errorText.textContent = '';
  resultBox.style.display = 'none';
  logBox.textContent = '';
  barFill.style.width = '0%';
  progressBadge.textContent = '';

  const url = urlInput.value.trim();
  if (!url) {
    errorText.textContent = 'Pehle website URL daalo.';
    return;
  }

  setButtonsDisabled(true);
  progressWrap.style.display = 'block';

  try {
    const res = await fetch('/api/scan', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        url,
        email: emailInput.value.trim(),
        password: passwordInput.value,
        instructions: instructionsInput.value.trim(),
        includeConsole: includeConsoleInput.checked,
        mode,
      }),
    });
    const data = await res.json();
    if (!res.ok) {
      errorText.textContent = data.error || 'Kuch galat ho gaya.';
      setButtonsDisabled(false);
      return;
    }
    pollStatus(data.jobId);
  } catch (e) {
    errorText.textContent = 'Server se connect nahi ho paya: ' + e.message;
    setButtonsDisabled(false);
  }
}

function pollStatus(jobId) {
  if (polling) clearInterval(polling);
  polling = setInterval(async () => {
    try {
      const res = await fetch(`/api/status/${jobId}`);
      const data = await res.json();

      logBox.textContent = data.log.join('\n');
      logBox.scrollTop = logBox.scrollHeight;

      if (data.progress && data.progress.total > 0) {
        const pct = Math.round((data.progress.current / data.progress.total) * 100);
        barFill.style.width = pct + '%';
        progressBadge.textContent = `${data.progress.current}/${data.progress.total} pages`;
      }

      if (data.status === 'done') {
        clearInterval(polling);
        setButtonsDisabled(false);
        resultBox.style.display = 'block';
        resultSummary.textContent = `${data.pageCount} page(s) test kiye gaye. Report ready hai.`;
        downloadBtn.href = data.reportFile;
        downloadBtn.setAttribute('download', 'website-testing-report.docx');
      } else if (data.status === 'error') {
        clearInterval(polling);
        setButtonsDisabled(false);
        errorText.textContent = 'Error: ' + (data.error || 'Unknown error');
      }
    } catch (e) {
      // ignore transient errors, keep polling
    }
  }, 1500);
}

fullScanBtn.addEventListener('click', () => startScan('auto'));
customScanBtn.addEventListener('click', () => startScan('custom'));
