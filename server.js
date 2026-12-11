const express = require('express');
const path = require('path');
const fs = require('fs');
const crypto = require('crypto');
const { chromium } = require('playwright');
const { imageSize: sizeOf } = require('image-size');
const {
  Document, Packer, Paragraph, HeadingLevel, ImageRun, TextRun,
  Table, TableRow, TableCell, WidthType, ShadingType, AlignmentType, BorderStyle
} = require('docx');

const app = express();
const PORT = process.env.PORT || 4321;

app.use(express.json({ limit: '2mb' }));
app.use(express.static(path.join(__dirname, 'public')));

const REPORTS_DIR = path.join(__dirname, 'reports');
if (!fs.existsSync(REPORTS_DIR)) fs.mkdirSync(REPORTS_DIR);
app.use('/reports', express.static(REPORTS_DIR));

const jobs = {}; // jobId -> { status, log: [], progress: {current,total}, pages: [], error, reportFile }

function log(job, msg) {
  const line = `[${new Date().toLocaleTimeString()}] ${msg}`;
  job.log.push(line);
  if (job.log.length > 500) job.log.shift();
}

function normalizeUrl(href, base) {
  try {
    const u = new URL(href, base);
    u.hash = '';
    return u.toString();
  } catch {
    return null;
  }
}

const SKIP_EXT = /\.(png|jpe?g|svg|gif|pdf|zip|mp4|webp|ico|css|js|woff2?|ttf)(\?|$)/i;

async function attemptLogin(page, email, password, job) {
  log(job, 'Attempting login...');
  const emailSelectors = [
    'input[type="email"]',
    'input[name*="email" i]',
    'input[id*="email" i]',
    'input[autocomplete="username"]',
    'input[name*="user" i]',
    'input[placeholder*="email" i]',
    'input[type="text"]'
  ];
  const passwordSelectors = ['input[type="password"]'];
  const submitSelectors = [
    'button[type="submit"]',
    'button:has-text("Log in")',
    'button:has-text("Login")',
    'button:has-text("Sign in")',
    'button:has-text("Sign In")',
    'input[type="submit"]'
  ];

  let emailField = null;
  for (const sel of emailSelectors) {
    const loc = page.locator(sel).first();
    if (await loc.count().catch(() => 0) > 0) { emailField = loc; break; }
  }
  let passField = null;
  for (const sel of passwordSelectors) {
    const loc = page.locator(sel).first();
    if (await loc.count().catch(() => 0) > 0) { passField = loc; break; }
  }

  if (!emailField || !passField) {
    log(job, 'Login fields not found automatically — skipping login, continuing as guest.');
    return false;
  }

  try {
    await emailField.fill(email, { timeout: 5000 });
    await passField.fill(password, { timeout: 5000 });
    let clicked = false;
    for (const sel of submitSelectors) {
      const loc = page.locator(sel).first();
      if (await loc.count().catch(() => 0) > 0) {
        await Promise.all([
          page.waitForLoadState('networkidle', { timeout: 8000 }).catch(() => {}),
          loc.click({ timeout: 5000 })
        ]);
        clicked = true;
        break;
      }
    }
    if (!clicked) await passField.press('Enter');
    await page.waitForTimeout(2000);
    log(job, 'Login submitted.');
    return true;
  } catch (e) {
    log(job, `Login attempt failed: ${e.message}`);
    return false;
  }
}

async function collectIssuesForPage(page, pageUrl, job, screenshotPath) {
  const consoleErrors = [];
  const networkIssues = [];
  const pageErrors = [];

  const consoleHandler = (msg) => {
    if (msg.type() === 'error') consoleErrors.push(msg.text().slice(0, 300));
  };
  const pageErrorHandler = (err) => pageErrors.push(err.message.slice(0, 300));
  const responseHandler = (res) => {
    const status = res.status();
    if (status >= 400) {
      networkIssues.push(`HTTP ${status} — ${res.url().slice(0, 150)}`);
    }
  };
  const reqFailedHandler = (req) => {
    const failure = req.failure();
    if (failure) networkIssues.push(`Failed request — ${req.url().slice(0, 150)} (${failure.errorText})`);
  };

  page.on('console', consoleHandler);
  page.on('pageerror', pageErrorHandler);
  page.on('response', responseHandler);
  page.on('requestfailed', reqFailedHandler);

  let title = '';
  let loadError = null;
  try {
    await page.goto(pageUrl, { waitUntil: 'domcontentloaded', timeout: 20000 });
    await page.waitForLoadState('networkidle', { timeout: 8000 }).catch(() => {});
    title = await page.title().catch(() => '');
  } catch (e) {
    loadError = e.message;
  }

  const uiIssues = [];
  try {
    const brokenImages = await page.evaluate(() => {
      return Array.from(document.images)
        .filter(img => img.naturalWidth === 0 && img.src)
        .map(img => img.src)
        .slice(0, 10);
    });
    brokenImages.forEach(src => uiIssues.push(`Broken image: ${src.slice(0, 150)}`));

    const hasOverflow = await page.evaluate(() => {
      return document.documentElement.scrollWidth > window.innerWidth + 15;
    });
    if (hasOverflow) uiIssues.push('Horizontal scroll / layout overflow detected (possible responsive issue).');

    if (!title || title.trim() === '') uiIssues.push('Page has no <title> set.');

    const bodyText = await page.evaluate(() => document.body ? document.body.innerText.slice(0, 2000) : '');
    if (/404|not found|page doesn.?t exist/i.test(bodyText) && !/404/i.test(pageUrl)) {
      uiIssues.push('Page content suggests a "Not Found" / broken page.');
    }
  } catch (e) {
    uiIssues.push(`UI check error: ${e.message}`);
  }

  try {
    await page.screenshot({ path: screenshotPath, fullPage: true, timeout: 15000 });
  } catch (e) {
    log(job, `Screenshot failed for ${pageUrl}: ${e.message}`);
  }

  page.off('console', consoleHandler);
  page.off('pageerror', pageErrorHandler);
  page.off('response', responseHandler);
  page.off('requestfailed', reqFailedHandler);

  if (loadError) uiIssues.unshift(`Failed to load page: ${loadError}`);

  return {
    url: pageUrl,
    title,
    screenshotPath,
    consoleErrors: [...new Set(consoleErrors)].slice(0, 15),
    pageErrors: [...new Set(pageErrors)].slice(0, 15),
    networkIssues: [...new Set(networkIssues)].slice(0, 20),
    uiIssues,
  };
}

function matchesInstructions(url, text, instructions) {
  if (!instructions || !instructions.trim()) return true;
  const words = instructions
    .toLowerCase()
    .split(/[\s,.;:/\\\-]+/)
    .filter(w => w.length > 2);
  const haystack = (url + ' ' + text).toLowerCase();
  return words.some(w => haystack.includes(w));
}

async function runScan(jobId, { targetUrl, email, password, instructions, mode, maxPages }) {
  const job = jobs[jobId];
  job.status = 'running';
  const screenshotsDir = path.join(REPORTS_DIR, jobId);
  fs.mkdirSync(screenshotsDir, { recursive: true });

  let browser;
  try {
    log(job, `Launching browser...`);
    browser = await chromium.launch({ headless: true });
    const context = await browser.newContext({ viewport: { width: 1366, height: 900 }, ignoreHTTPSErrors: true });
    const page = await context.newPage();

    log(job, `Opening ${targetUrl}`);
    await page.goto(targetUrl, { waitUntil: 'domcontentloaded', timeout: 30000 });

    if (email && password) {
      await attemptLogin(page, email, password, job);
    }

    log(job, 'Discovering pages to test...');
    const origin = new URL(targetUrl).origin;
    const linkData = await page.evaluate(() => {
      return Array.from(document.querySelectorAll('a[href]')).map(a => ({
        href: a.getAttribute('href'),
        text: (a.innerText || '').trim()
      }));
    });

    const candidateMap = new Map();
    candidateMap.set(normalizeUrl(page.url(), origin) || targetUrl, { url: page.url(), text: 'Landing / Home' });

    for (const { href, text } of linkData) {
      if (!href || href.startsWith('#') || href.startsWith('mailto:') || href.startsWith('tel:')) continue;
      const abs = normalizeUrl(href, origin);
      if (!abs) continue;
      if (!abs.startsWith(origin)) continue;
      if (SKIP_EXT.test(abs)) continue;
      if (!candidateMap.has(abs)) candidateMap.set(abs, { url: abs, text });
    }

    let candidates = Array.from(candidateMap.values());
    if (mode === 'custom' && instructions && instructions.trim()) {
      const filtered = candidates.filter(c => matchesInstructions(c.url, c.text, instructions));
      candidates = filtered.length ? filtered : candidates;
      log(job, `Custom instructions matched ${filtered.length} page(s).`);
    }

    candidates = candidates.slice(0, maxPages || 15);
    job.progress = { current: 0, total: candidates.length };
    log(job, `Will test ${candidates.length} page(s).`);

    const results = [];
    for (let i = 0; i < candidates.length; i++) {
      const c = candidates[i];
      job.progress.current = i + 1;
      log(job, `Testing page ${i + 1}/${candidates.length}: ${c.url}`);
      const shotPath = path.join(screenshotsDir, `shot_${i + 1}.png`);
      const result = await collectIssuesForPage(page, c.url, job, shotPath);
      results.push(result);
    }

    await browser.close();
    job.pages = results;

    log(job, 'Generating DOCX report...');
    const reportFile = await buildDocxReport(jobId, targetUrl, results);
    job.reportFile = reportFile;
    job.status = 'done';
    log(job, 'Done! Report ready for download.');
  } catch (e) {
    log(job, `ERROR: ${e.message}`);
    job.status = 'error';
    job.error = e.message;
    if (browser) await browser.close().catch(() => {});
  }
}

async function buildDocxReport(jobId, targetUrl, results) {
  const totalIssues = results.reduce((sum, r) =>
    sum + r.consoleErrors.length + r.pageErrors.length + r.networkIssues.length + r.uiIssues.length, 0);

  const summaryRows = [
    new TableRow({ children: [
      cell('Target URL', true), cell(targetUrl, false)
    ]}),
    new TableRow({ children: [
      cell('Pages tested', true), cell(String(results.length), false)
    ]}),
    new TableRow({ children: [
      cell('Total issues found', true), cell(String(totalIssues), false)
    ]}),
    new TableRow({ children: [
      cell('Generated on', true), cell(new Date().toLocaleString(), false)
    ]}),
  ];

  const children = [
    new Paragraph({ text: 'Website Testing Report', heading: HeadingLevel.TITLE }),
    new Paragraph({ text: '' }),
    new Table({ width: { size: 100, type: WidthType.PERCENTAGE }, rows: summaryRows }),
    new Paragraph({ text: '' }),
    new Paragraph({ text: 'Page-by-Page Findings', heading: HeadingLevel.HEADING_1 }),
  ];

  for (let i = 0; i < results.length; i++) {
    const r = results[i];
    children.push(new Paragraph({ text: '' }));
    children.push(new Paragraph({ text: `${i + 1}. ${r.title || '(no title)'}`, heading: HeadingLevel.HEADING_2 }));
    children.push(new Paragraph({ children: [new TextRun({ text: r.url, italics: true })] }));

    if (fs.existsSync(r.screenshotPath)) {
      try {
        const imgBuffer = fs.readFileSync(r.screenshotPath);
        const imgData = new Uint8Array(imgBuffer.buffer, imgBuffer.byteOffset, imgBuffer.byteLength);
        const dims = sizeOf(imgData);
        const maxW = 560;
        const ratio = dims.height / dims.width;
        const w = maxW;
        const h = Math.round(maxW * ratio) > 750 ? 750 : Math.round(maxW * ratio);
        children.push(new Paragraph({
          children: [new ImageRun({
            data: imgData,
            transformation: { width: w, height: h },
            type: 'png',
          })]
        }));
      } catch (e) {
        children.push(new Paragraph({ text: `(screenshot unavailable: ${e.message})` }));
      }
    }

    const allIssues = [
      ...r.uiIssues.map(x => ['UI', x]),
      ...r.networkIssues.map(x => ['Network', x]),
      ...r.consoleErrors.map(x => ['Console', x]),
      ...r.pageErrors.map(x => ['Page Error', x]),
    ];

    if (allIssues.length === 0) {
      children.push(new Paragraph({
        children: [new TextRun({ text: '✔ No issues detected on this page.', color: '2E7D32', bold: true })]
      }));
    } else {
      children.push(new Paragraph({
        children: [new TextRun({ text: `⚠ ${allIssues.length} issue(s) found:`, bold: true, color: 'C62828' })]
      }));
      for (const [cat, issue] of allIssues) {
        children.push(new Paragraph({
          bullet: { level: 0 },
          children: [new TextRun({ text: `[${cat}] `, bold: true }), new TextRun({ text: issue })]
        }));
      }
    }
  }

  const doc = new Document({ sections: [{ children }] });
  const buffer = await Packer.toBuffer(doc);
  const reportPath = path.join(REPORTS_DIR, jobId, 'report.docx');
  fs.writeFileSync(reportPath, buffer);
  return `/reports/${jobId}/report.docx`;
}

function cell(text, shaded) {
  return new TableCell({
    width: { size: 30, type: WidthType.PERCENTAGE },
    shading: shaded ? { type: ShadingType.CLEAR, fill: 'EEEEEE' } : undefined,
    children: [new Paragraph({ children: [new TextRun({ text, bold: shaded })] })],
  });
}

app.post('/api/scan', (req, res) => {
  const { url: targetUrl, email, password, instructions, mode } = req.body;
  if (!targetUrl) return res.status(400).json({ error: 'URL is required' });
  let normalized;
  try {
    normalized = new URL(targetUrl).toString();
  } catch {
    return res.status(400).json({ error: 'Invalid URL' });
  }

  const jobId = crypto.randomBytes(8).toString('hex');
  jobs[jobId] = { status: 'queued', log: [], progress: { current: 0, total: 0 }, pages: [] };
  runScan(jobId, {
    targetUrl: normalized,
    email, password, instructions,
    mode: mode === 'custom' ? 'custom' : 'auto',
    maxPages: 15,
  });
  res.json({ jobId });
});

app.get('/api/status/:id', (req, res) => {
  const job = jobs[req.params.id];
  if (!job) return res.status(404).json({ error: 'Job not found' });
  res.json({
    status: job.status,
    log: job.log,
    progress: job.progress,
    error: job.error,
    reportFile: job.reportFile,
    pageCount: job.pages.length,
  });
});

app.listen(PORT, () => {
  console.log(`Website testing tool running at http://localhost:${PORT}`);
});
