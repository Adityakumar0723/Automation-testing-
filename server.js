const express = require('express');
const path = require('path');
const fs = require('fs');
const crypto = require('crypto');
const os = require('os');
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

const AUTH_FAILURE_RE = /user not found|invalid (email|password|credentials)|incorrect (email|password)|wrong password|login failed|authentication failed|invalid login|account (not found|does not exist)|unauthori[sz]ed/i;
const DESTRUCTIVE_RE = /\b(delete|remove|logout|log ?out|sign ?out|deactivate|cancel subscription|unsubscribe|pay now|confirm payment|place order|archive|terminate)\b/i;
const NAV_SELECTOR = 'nav a[href], nav button, aside a[href], aside button, [role="navigation"] a[href], [role="navigation"] button, header a[href], header button, [class*="sidebar" i] a[href], [class*="sidebar" i] button, [class*="menu" i] a[href], [class*="menu" i] button, a[href]';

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
    return { attempted: false, success: false, message: 'Login form fields not found on the page.' };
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
    await page.waitForTimeout(2500);

    const stillHasPassword = await page.locator('input[type="password"]').first().count().catch(() => 0) > 0;
    const bodyText = await page.evaluate(() => document.body ? document.body.innerText : '').catch(() => '');
    const failureMatch = bodyText.match(AUTH_FAILURE_RE);

    if (failureMatch) {
      log(job, `Login failed: site reported "${failureMatch[0]}"`);
      return { attempted: true, success: false, message: `Site reported: "${failureMatch[0]}"` };
    }
    if (stillHasPassword) {
      log(job, 'Login likely failed — still on a page with a password field after submitting.');
      return { attempted: true, success: false, message: 'Still on login form after submitting — no error message detected, but login did not proceed.' };
    }
    log(job, 'Login appears successful.');
    return { attempted: true, success: true, message: 'Login succeeded.' };
  } catch (e) {
    log(job, `Login attempt failed: ${e.message}`);
    return { attempted: true, success: false, message: `Error while logging in: ${e.message}` };
  }
}

function attachListeners(page) {
  const consoleErrors = [];
  const networkIssues = [];
  const pageErrors = [];
  const consoleHandler = (msg) => { if (msg.type() === 'error') consoleErrors.push(msg.text().slice(0, 300)); };
  const pageErrorHandler = (err) => pageErrors.push(err.message.slice(0, 300));
  const responseHandler = (res) => {
    const s = res.status();
    if (s < 400) return;
    let method = 'GET';
    try { method = res.request().method(); } catch {}
    const statusText = res.statusText ? res.statusText() : '';
    networkIssues.push(`HTTP_STATUS|${s}|${statusText}|${method}|${res.url().slice(0, 180)}`);
  };
  const reqFailedHandler = (req) => {
    const f = req.failure();
    if (!f || f.errorText === 'net::ERR_ABORTED') return; // caused by navigating away mid-request, not a real site bug
    let method = 'GET';
    try { method = req.method(); } catch {}
    networkIssues.push(`REQUEST_FAILED|${f.errorText}|${method}|${req.url().slice(0, 180)}`);
  };
  page.on('console', consoleHandler);
  page.on('pageerror', pageErrorHandler);
  page.on('response', responseHandler);
  page.on('requestfailed', reqFailedHandler);
  return {
    consoleErrors, networkIssues, pageErrors,
    detach() {
      page.off('console', consoleHandler);
      page.off('pageerror', pageErrorHandler);
      page.off('response', responseHandler);
      page.off('requestfailed', reqFailedHandler);
    }
  };
}

async function captureUiState(page, job, screenshotPath, label) {
  const uiIssues = [];
  let title = '';
  try { title = await page.title().catch(() => ''); } catch {}
  try {
    const brokenImages = await page.evaluate(() => Array.from(document.images)
      .filter(img => {
        if (img.naturalWidth !== 0 || !img.src) return false;
        const rect = img.getBoundingClientRect();
        if (rect.width === 0 || rect.height === 0) return false; // hidden / not actually shown to the user
        const style = getComputedStyle(img);
        return style.visibility !== 'hidden' && style.display !== 'none';
      })
      .map(img => img.src).slice(0, 10));
    brokenImages.forEach(src => uiIssues.push(`Broken image: ${src.slice(0, 150)}`));

    const hasOverflow = await page.evaluate(() => document.documentElement.scrollWidth > window.innerWidth + 15);
    if (hasOverflow) uiIssues.push('Horizontal scroll / layout overflow detected (possible responsive issue).');

    if (!title || title.trim() === '') uiIssues.push('Page has no <title> set.');

    const blankCheck = await page.evaluate(() => {
      const text = (document.body.innerText || '').trim();
      const visibleEls = Array.from(document.body.querySelectorAll('*')).filter(el => {
        const r = el.getBoundingClientRect();
        return r.width > 20 && r.height > 20;
      });
      return { textLen: text.length, visibleCount: visibleEls.length };
    }).catch(() => ({ textLen: 999, visibleCount: 999 }));
    if (blankCheck.textLen < 15 && blankCheck.visibleCount < 5) {
      uiIssues.push('Blank/empty section: this page shows almost no visible text or content — it may have failed to load or render.');
    }

    const buttonFindings = await page.evaluate(() => {
      const results = [];
      const candidates = Array.from(document.querySelectorAll('button, a[role="button"], input[type="submit"], input[type="button"], [class*="btn"], [class*="button"]'));
      const seen = new Set();
      for (const el of candidates) {
        const rect = el.getBoundingClientRect();
        if (rect.width === 0 || rect.height === 0) continue;
        const style = getComputedStyle(el);
        if (style.visibility === 'hidden' || style.display === 'none' || parseFloat(style.opacity) === 0) continue;
        const ownText = Array.from(el.childNodes).filter(n => n.nodeType === 3).map(n => n.textContent).join(' ').trim();
        const label = (el.getAttribute('aria-label') || ownText || el.innerText || el.value || '').trim().replace(/\s+/g, ' ').slice(0, 40) || '(icon button, no text)';
        const key = label + '|' + Math.round(rect.top) + '|' + Math.round(rect.left);
        if (seen.has(key)) continue;
        seen.add(key);

        if (rect.height < 20 && rect.width < 20) {
          results.push(`Button/clickable "${label}" is very small (${Math.round(rect.width)}x${Math.round(rect.height)}px) — may be hard to tap, especially on mobile.`);
        }
      }
      return results.slice(0, 10);
    }).catch(() => []);
    buttonFindings.forEach(f => uiIssues.push(`Button issue: ${f}`));

    const overlapFindings = await page.evaluate(() => {
      const nodes = Array.from(document.querySelectorAll('button, a, h1, h2, h3, p, span, label, input, img'))
        .filter(el => {
          const t = (el.innerText || '').trim();
          const rect = el.getBoundingClientRect();
          return rect.width > 10 && rect.height > 10 && (t.length > 0 || el.tagName === 'IMG');
        });
      const rects = nodes.map(el => ({ el, rect: el.getBoundingClientRect() }));
      const out = [];
      for (let i = 0; i < rects.length && out.length < 5; i++) {
        for (let j = i + 1; j < rects.length && out.length < 5; j++) {
          const a = rects[i], b = rects[j];
          if (a.el.contains(b.el) || b.el.contains(a.el)) continue;
          const ox = Math.max(0, Math.min(a.rect.right, b.rect.right) - Math.max(a.rect.left, b.rect.left));
          const oy = Math.max(0, Math.min(a.rect.bottom, b.rect.bottom) - Math.max(a.rect.top, b.rect.top));
          const overlapArea = ox * oy;
          const smallerArea = Math.min(a.rect.width * a.rect.height, b.rect.width * b.rect.height);
          if (smallerArea > 0 && overlapArea / smallerArea > 0.4) {
            const labelA = (a.el.innerText || a.el.tagName).trim().slice(0, 30);
            const labelB = (b.el.innerText || b.el.tagName).trim().slice(0, 30);
            out.push(`"${labelA}" overlaps with "${labelB}" — elements are visually colliding on this section.`);
          }
        }
      }
      return out;
    }).catch(() => []);
    overlapFindings.forEach(f => uiIssues.push(f));

    const deadLinks = await page.evaluate(() => {
      const out = [];
      const anchors = Array.from(document.querySelectorAll('a'));
      for (const a of anchors) {
        const rect = a.getBoundingClientRect();
        if (rect.width === 0 || rect.height === 0) continue;
        const href = a.getAttribute('href');
        const text = (a.innerText || a.getAttribute('aria-label') || '').trim().replace(/\s+/g, ' ').slice(0, 40) || '(no label)';
        if (href === '#' || href === '' || href === 'javascript:void(0)') {
          if (!a.onclick && !a.getAttribute('data-action') && a.querySelectorAll('*').length === 0) {
            out.push(`Link "${text}" has no real destination (href="${href || ''}") and no click behavior — looks like a dead link.`);
          }
        }
      }
      return out.slice(0, 8);
    }).catch(() => []);
    deadLinks.forEach(f => uiIssues.push(`Dead link: ${f}`));

    const textFindings = await page.evaluate(() => {
      const out = [];
      const nodes = Array.from(document.querySelectorAll('p, span, div, h1, h2, h3, h4, label, button, a'));
      let clippedCount = 0, tinyFontCount = 0;
      for (const el of nodes) {
        const text = (el.innerText || '').trim();
        if (!text) continue;
        const rect = el.getBoundingClientRect();
        if (rect.width === 0 || rect.height === 0) continue;
        const style = getComputedStyle(el);
        if (style.overflow === 'hidden' && el.scrollWidth > el.clientWidth + 5 && style.textOverflow !== 'ellipsis' && clippedCount < 3) {
          out.push(`Text "${text.slice(0, 30)}..." is clipped/cut off (its content is wider than its visible box, with no ellipsis).`);
          clippedCount++;
        }
        const fontSize = parseFloat(style.fontSize);
        if (fontSize > 0 && fontSize < 10 && tinyFontCount < 3) {
          out.push(`Text "${text.slice(0, 30)}" uses a very small font size (${fontSize}px) — may be hard to read.`);
          tinyFontCount++;
        }
      }
      return out;
    }).catch(() => []);
    textFindings.forEach(f => uiIssues.push(f));

    const formFindings = await page.evaluate(() => {
      const out = [];
      const inputs = Array.from(document.querySelectorAll('input:not([type=hidden]):not([type=file]), textarea, select'));
      for (const inp of inputs) {
        const rect = inp.getBoundingClientRect();
        if (rect.width === 0 || rect.height === 0) continue;
        const style = getComputedStyle(inp);
        if (parseFloat(style.opacity) === 0) continue;
        const hasLabel = inp.labels && inp.labels.length > 0;
        const hasAria = inp.getAttribute('aria-label') || inp.getAttribute('placeholder');
        if (!hasLabel && !hasAria) {
          const name = inp.getAttribute('name') || inp.getAttribute('type') || inp.tagName;
          out.push(`Form field "${name}" has no associated label, placeholder, or aria-label — unclear what the user should enter.`);
        }
      }
      return out.slice(0, 5);
    }).catch(() => []);
    formFindings.forEach(f => uiIssues.push(f));

    // Give async content (loaders, spinners, lazy data) real time to resolve before judging it stuck.
    await page.waitForTimeout(2500);

    const spinnerFindings = await page.evaluate(() => {
      const out = [];
      const nodes = Array.from(document.querySelectorAll('*'));
      let count = 0;
      const samples = [];
      for (const el of nodes) {
        const rect = el.getBoundingClientRect();
        if (rect.width === 0 || rect.height === 0) continue;
        const style = getComputedStyle(el);
        if (style.visibility === 'hidden' || style.display === 'none') continue;
        const cls = (el.className && el.className.toString) ? el.className.toString() : '';
        const nameHint = /spin|loader|loading|progress/i.test(cls);
        const aspect = rect.width > 0 ? rect.height / rect.width : 0;
        const shapeHint = rect.width >= 8 && rect.width <= 90 && aspect > 0.55 && aspect < 1.8 && (el.innerText || '').trim() === '';
        const looksLikeLoader = (nameHint || el.tagName === 'circle' || shapeHint);
        const hasRotateOrDashAnim = /rotate|spin|dash|progress|load/i.test(style.animationName || '');
        const isSpinningForever = style.animationIterationCount === 'infinite' && style.animationName && style.animationName !== 'none'
          && (nameHint || el.tagName === 'circle' || hasRotateOrDashAnim || shapeHint);
        if (looksLikeLoader && isSpinningForever) {
          count++;
          if (samples.length < 2) {
            const parent = el.closest('[class]') || el.parentElement;
            const context = parent ? (parent.innerText || '').trim().slice(0, 40) : '';
            samples.push(context || '(unlabeled section)');
          }
        }
      }
      return { count, samples };
    }).catch(() => ({ count: 0, samples: [] }));
    if (spinnerFindings.count > 0) {
      uiIssues.push(`Loading spinner never finishes: ${spinnerFindings.count} loading indicator(s) are still spinning after waiting for the page to settle (e.g. near "${spinnerFindings.samples.join('", "')}") — this content appears to be stuck loading and may never show real data.`);
    }

    const duplicateFindings = await page.evaluate(() => {
      const out = [];
      const seenTexts = new Set();
      const containers = Array.from(document.querySelectorAll('ul, ol, [role="list"], [class*="list" i], [class*="group" i]')).slice(0, 60);
      for (const c of containers) {
        const children = Array.from(c.children).filter(ch => {
          const r = ch.getBoundingClientRect();
          return r.width > 0 && r.height > 0;
        });
        if (children.length < 3) continue;
        const texts = children.map(ch => (ch.innerText || '').trim().replace(/\s+/g, ' ')).filter(t => t.length > 2 && t.length < 60);
        if (texts.length < 3) continue;
        const counts = {};
        texts.forEach(t => { counts[t] = (counts[t] || 0) + 1; });
        for (const [t, n] of Object.entries(counts)) {
          if (n >= 3 && !seenTexts.has(t)) {
            seenTexts.add(t);
            out.push(`"${t}" appears ${n} times in the same list — looks like duplicated content rather than ${n} distinct items.`);
          }
        }
        if (out.length >= 5) break;
      }
      return out;
    }).catch(() => []);
    duplicateFindings.forEach(f => uiIssues.push(`Duplicate content: ${f}`));
  } catch (e) {
    uiIssues.push(`UI check error: ${e.message}`);
  }

  const perf = await page.evaluate(() => {
    try {
      const nav = performance.getEntriesByType('navigation')[0];
      const paints = performance.getEntriesByType('paint');
      const fcp = paints.find(p => p.name === 'first-contentful-paint');
      return {
        ttfb: nav ? Math.round(nav.responseStart) : null,
        domContentLoaded: nav ? Math.round(nav.domContentLoadedEventEnd) : null,
        loadTime: nav ? Math.round(nav.loadEventEnd) : null,
        fcp: fcp ? Math.round(fcp.startTime) : null,
      };
    } catch { return {}; }
  }).catch(() => ({}));

  try {
    await page.screenshot({ path: screenshotPath, fullPage: true, timeout: 15000 });
  } catch (e) {
    log(job, `Screenshot failed for ${label}: ${e.message}`);
  }

  return { title, uiIssues, perf };
}

function perfRating(ms, good, okay) {
  if (ms === null || ms === undefined) return 'Unknown';
  if (ms <= good) return 'Good';
  if (ms <= okay) return 'Needs Improvement';
  return 'Poor';
}

function perfScore(perf) {
  if (!perf) return null;
  const ratings = [
    perfRating(perf.fcp, 1800, 3000),
    perfRating(perf.loadTime, 2500, 4500),
    perfRating(perf.ttfb, 800, 1800),
  ].filter(r => r !== 'Unknown');
  if (ratings.length === 0) return null;
  const points = { Good: 100, 'Needs Improvement': 65, Poor: 35 };
  const avg = Math.round(ratings.reduce((s, r) => s + points[r], 0) / ratings.length);
  return avg;
}

async function discoverClickTargets(page) {
  const raw = await page.evaluate((sel) => {
    const nodes = Array.from(document.querySelectorAll(sel));
    const seen = new Set();
    const out = [];
    nodes.forEach((el, idx) => {
      const text = (el.innerText || el.getAttribute('aria-label') || el.getAttribute('title') || '').trim().replace(/\s+/g, ' ').slice(0, 60);
      if (!text) return;
      const rect = el.getBoundingClientRect();
      if (rect.width === 0 || rect.height === 0) return;
      const style = getComputedStyle(el);
      if (style.visibility === 'hidden' || style.display === 'none') return;
      const key = el.tagName + '|' + text;
      if (seen.has(key)) return;
      seen.add(key);
      out.push({ index: idx, text });
    });
    return out;
  }, NAV_SELECTOR).catch(() => []);
  return raw.filter(c => !DESTRUCTIVE_RE.test(c.text));
}

async function runFeatureProbe(page, label, job) {
  const findings = [];
  const lower = (label || '').toLowerCase();
  try {
    if (/ask|chat/.test(lower)) {
      const input = page.locator('textarea, input[type="text"]').last();
      if (await input.count() > 0 && await input.isVisible().catch(() => false)) {
        const beforeLen = await page.evaluate(() => document.body.innerText.length).catch(() => 0);
        await input.fill('Automated QA test message — please ignore').catch(() => {});
        const sendBtn = page.locator('button:has-text("Send"), button[aria-label*="send" i]').last();
        if (await sendBtn.count() > 0) {
          await sendBtn.click({ timeout: 5000 }).catch(() => {});
        } else {
          await input.press('Enter').catch(() => {});
        }
        log(job, 'Feature test: sent a test chat message, waiting for a reply...');
        // AI replies can genuinely take a while to generate — wait generously, and
        // check a couple of times instead of giving up after one fixed delay.
        let grew = false;
        for (let attempt = 0; attempt < 3 && !grew; attempt++) {
          await page.waitForTimeout(5000);
          const lenNow = await page.evaluate(() => document.body.innerText.length).catch(() => 0);
          if (lenNow > beforeLen + 5) grew = true;
        }
        if (!grew) {
          findings.push('Functional test: Sent a test message in the chat/Ask box, then waited up to ~15s, but the main chat window still shows the same amount of content as before (no new message bubble or reply visibly added) — the sent message/reply may not be displaying correctly in the chat window, even if it was received by the server.');
        }
      }
    } else if (/knowledge|podcast/.test(lower)) {
      let fileInput = page.locator('input[type="file"]').first();
      if (await fileInput.count() === 0) {
        const uploadBtn = page.locator('button:has-text("Upload"), button:has-text("Add"), [class*="upload" i]').first();
        if (await uploadBtn.count() > 0) {
          await uploadBtn.click({ timeout: 4000 }).catch(() => {});
          await page.waitForTimeout(800);
          fileInput = page.locator('input[type="file"]').first();
        }
      }
      if (await fileInput.count() > 0) {
        const testFilePath = path.join(os.tmpdir(), 'qa-test-upload.txt');
        fs.writeFileSync(testFilePath, 'QA automated test file - safe to ignore/delete.');
        log(job, 'Feature test: trying file upload control...');
        await fileInput.setInputFiles(testFilePath).catch(() => {});
        await page.waitForTimeout(2500);
        const bodyText = await page.evaluate(() => document.body.innerText).catch(() => '');
        if (/\b(error|failed|not supported|invalid file|unsupported)\b/i.test(bodyText)) {
          findings.push('Functional test: Selecting a test file for upload triggered an error message on the page.');
        }
      }
    } else if (/game|quiz/.test(lower)) {
      const createBtn = page.locator('button:has-text("Create"), button:has-text("New")').first();
      if (await createBtn.count() > 0) {
        log(job, 'Feature test: trying the Create button...');
        await createBtn.click({ timeout: 4000 }).catch(() => {});
        await page.waitForTimeout(1200);
        const modalVisible = await page.locator('[role="dialog"], [class*="modal" i]').first().isVisible().catch(() => false);
        if (!modalVisible) {
          findings.push('Functional test: Clicked the "Create"/"New" button but no creation form or dialog appeared to open.');
        }
      }
    }
  } catch (e) {
    findings.push(`Functional test error: ${e.message}`);
  }
  return findings;
}

async function collectIssuesForPage(page, pageUrl, job, screenshotPath) {
  const listeners = attachListeners(page);
  let loadError = null;
  try {
    await page.goto(pageUrl, { waitUntil: 'domcontentloaded', timeout: 20000 });
    await page.waitForLoadState('networkidle', { timeout: 8000 }).catch(() => {});
  } catch (e) {
    loadError = e.message;
  }

  const { title, uiIssues, perf } = await captureUiState(page, job, screenshotPath, pageUrl);

  try {
    const bodyText = await page.evaluate(() => document.body ? document.body.innerText.slice(0, 2000) : '');
    if (/404|not found|page doesn.?t exist/i.test(bodyText) && !/404/i.test(pageUrl)) {
      uiIssues.push('Page content suggests a "Not Found" / broken page.');
    }
  } catch {}

  const probeFindings = await runFeatureProbe(page, humanizeSlug(pageUrl), job);
  uiIssues.push(...probeFindings);

  listeners.detach();
  if (loadError) uiIssues.unshift(`Failed to load page: ${loadError}`);

  return {
    url: pageUrl,
    title,
    screenshotPath,
    consoleErrors: [...new Set(listeners.consoleErrors)].slice(0, 15),
    pageErrors: [...new Set(listeners.pageErrors)].slice(0, 15),
    networkIssues: [...new Set(listeners.networkIssues)].slice(0, 20),
    uiIssues,
    perf,
  };
}

async function collectIssuesForClick(page, baseUrl, candidate, job, screenshotPath) {
  const listeners = attachListeners(page);
  let loadError = null;
  try {
    await page.goto(baseUrl, { waitUntil: 'domcontentloaded', timeout: 20000 });
    await page.waitForLoadState('networkidle', { timeout: 8000 }).catch(() => {});
    const locator = page.locator(NAV_SELECTOR).nth(candidate.index);
    await Promise.all([
      page.waitForLoadState('networkidle', { timeout: 8000 }).catch(() => {}),
      locator.click({ timeout: 6000 })
    ]);
    await page.waitForTimeout(600);
  } catch (e) {
    loadError = `Clicking "${candidate.text}" failed: ${e.message}`;
  }

  const clickedUrl = page.url();
  const { title, uiIssues, perf } = await captureUiState(page, job, screenshotPath, `click:${candidate.text}`);

  const probeFindings = await runFeatureProbe(page, candidate.text, job);
  uiIssues.push(...probeFindings);

  listeners.detach();
  if (loadError) uiIssues.unshift(loadError);

  return {
    url: clickedUrl,
    title: title || `(clicked: ${candidate.text})`,
    screenshotPath,
    consoleErrors: [...new Set(listeners.consoleErrors)].slice(0, 15),
    pageErrors: [...new Set(listeners.pageErrors)].slice(0, 15),
    networkIssues: [...new Set(listeners.networkIssues)].slice(0, 20),
    uiIssues,
    perf,
  };
}

function humanizeSlug(urlStr) {
  try {
    const u = new URL(urlStr);
    const segments = u.pathname.split('/').filter(Boolean);
    const last = segments[segments.length - 1];
    if (!last) return 'Home';
    const spaced = last
      .replace(/[-_]+/g, ' ')
      .replace(/([a-z0-9])([A-Z])/g, '$1 $2')
      .trim();
    return spaced.split(' ').map(w => w.charAt(0).toUpperCase() + w.slice(1)).join(' ') || 'Home';
  } catch {
    return 'Page';
  }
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

async function runScan(jobId, { targetUrl, email, password, instructions, mode, maxPages, includeConsole }) {
  const job = jobs[jobId];
  job.status = 'running';
  const screenshotsDir = path.join(REPORTS_DIR, jobId);
  fs.mkdirSync(screenshotsDir, { recursive: true });

  let browser;
  let shotCounter = 0;
  const nextShotPath = () => path.join(screenshotsDir, `shot_${++shotCounter}.png`);

  try {
    log(job, `Launching browser...`);
    browser = await chromium.launch({ headless: true });
    const context = await browser.newContext({ viewport: { width: 1366, height: 900 }, ignoreHTTPSErrors: true });
    const page = await context.newPage();

    log(job, `Opening ${targetUrl}`);
    await page.goto(targetUrl, { waitUntil: 'domcontentloaded', timeout: 30000 });
    await page.waitForLoadState('networkidle', { timeout: 8000 }).catch(() => {});

    const results = [];
    let loginResult = null;
    let baseUrl = targetUrl;

    if (email && password) {
      loginResult = await attemptLogin(page, email, password, job);
      const shotPath = nextShotPath();
      const { title, uiIssues, perf } = await captureUiState(page, job, shotPath, 'login attempt');
      const loginIssues = [];
      if (!loginResult.success) loginIssues.push(`Login did not succeed: ${loginResult.message}`);
      results.push({
        url: page.url(),
        title: `🔐 Login Attempt — ${loginResult.success ? 'Succeeded' : 'FAILED'}`,
        screenshotPath: shotPath,
        consoleErrors: [], pageErrors: [], networkIssues: [],
        uiIssues: [...loginIssues, ...uiIssues],
        perf,
      });
      if (loginResult.success) baseUrl = page.url();
    }

    log(job, 'Discovering pages and clickable sections to test...');
    const origin = new URL(targetUrl).origin;

    const linkData = await page.evaluate(() => {
      return Array.from(document.querySelectorAll('a[href]')).map(a => ({
        href: a.getAttribute('href'),
        text: (a.innerText || '').trim()
      }));
    });
    const candidateMap = new Map();
    for (const { href, text } of linkData) {
      if (!href || href.startsWith('#') || href.startsWith('mailto:') || href.startsWith('tel:')) continue;
      const abs = normalizeUrl(href, origin);
      if (!abs) continue;
      if (!abs.startsWith(origin)) continue;
      if (SKIP_EXT.test(abs)) continue;
      if (abs === normalizeUrl(baseUrl, origin)) continue;
      if (!candidateMap.has(abs)) candidateMap.set(abs, { type: 'link', url: abs, text: text || abs });
    }
    let linkCandidates = Array.from(candidateMap.values());

    let clickCandidates = [];
    if (!email || !password || loginResult?.success) {
      const targets = await discoverClickTargets(page);
      clickCandidates = targets.slice(0, 12).map(t => ({ type: 'click', text: t.text, index: t.index }));
    }

    let candidates = [...linkCandidates, ...clickCandidates];
    if (mode === 'custom' && instructions && instructions.trim()) {
      const filtered = candidates.filter(c => matchesInstructions(c.url || '', c.text, instructions));
      candidates = filtered.length ? filtered : candidates;
      log(job, `Custom instructions matched ${filtered.length} section(s).`);
    }

    candidates = candidates.slice(0, maxPages || 15);
    const baseDone = results.length;
    job.progress = { current: baseDone, total: candidates.length + baseDone };
    log(job, `Will test ${candidates.length} more section(s), on top of the login check.`);

    for (let i = 0; i < candidates.length; i++) {
      const c = candidates[i];
      job.progress.current = baseDone + i + 1;
      const shotPath = nextShotPath();
      let result;
      if (c.type === 'click') {
        log(job, `Clicking "${c.text}" (${i + 1}/${candidates.length})`);
        result = await collectIssuesForClick(page, baseUrl, c, job, shotPath);
        result.sectionLabel = c.text;
        result.isClick = true;
      } else {
        log(job, `Testing page ${i + 1}/${candidates.length}: ${c.url}`);
        result = await collectIssuesForPage(page, c.url, job, shotPath);
        result.sectionLabel = humanizeSlug(c.url);
        result.isClick = false;
      }
      result.loginWasUsed = !!(email && password);
      results.push(result);
    }

    await browser.close();
    job.pages = results;

    log(job, 'Generating DOCX report...');
    const scopeLabel = mode === 'custom' && instructions && instructions.trim()
      ? `Custom — "${instructions.trim().slice(0, 150)}"`
      : 'Full Auto Scan (all discovered sections)';
    const reportFile = await buildDocxReport(jobId, targetUrl, results, !!includeConsole, scopeLabel);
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

function labelOf(r) {
  return r.sectionLabel || r.title || r.url || '(no title)';
}

const CATEGORY_OF = { UI: 'Frontend', Console: 'Frontend', 'Page Error': 'Frontend', Network: 'Backend' };
const BRAND = '1F4E79';
const ACCENT_RED = 'B00020';
const ACCENT_GREEN = '1B6E3C';

const DETAIL_LABEL = { UI: 'Visual Inspection', Network: 'Network Tab Detail', Console: 'Browser Console Detail', 'Page Error': 'Browser Console Detail' };

function parseNetworkIssue(raw) {
  if (raw.startsWith('HTTP_STATUS|')) {
    const [, status, statusText, method, url] = raw.split('|');
    return { kind: 'status', status, statusText, method, url };
  }
  if (raw.startsWith('REQUEST_FAILED|')) {
    const [, errorText, method, url] = raw.split('|');
    return { kind: 'failed', errorText, method, url };
  }
  return { kind: 'legacy', raw };
}

function formatNetworkIssue(raw) {
  const p = parseNetworkIssue(raw);
  if (p.kind === 'status') {
    return `HTTP ${p.status}${p.statusText ? ' ' + p.statusText : ''} — ${p.method} ${p.url}`;
  }
  if (p.kind === 'failed') {
    return `Request failed (${p.errorText}) — ${p.method} ${p.url}`;
  }
  return p.raw;
}

function uiActualExpected(issue) {
  if (issue.startsWith('Broken image:')) {
    return {
      actual: 'The image fails to load and a broken-image placeholder is shown instead of the intended picture.',
      expected: 'The image should load and display correctly every time this part of the page is shown.',
    };
  }
  if (issue.startsWith('Button issue:')) {
    return {
      actual: issue.replace('Button issue: ', ''),
      expected: 'Buttons should be large enough to tap, clearly look clickable (visible background, border, or cursor change), and be easy to use on both desktop and mobile.',
    };
  }
  if (issue.includes('overlaps with')) {
    return {
      actual: issue,
      expected: 'Elements on the page should have enough spacing so that no two pieces of content or controls visually overlap each other.',
    };
  }
  if (issue.startsWith('Horizontal scroll')) {
    return {
      actual: 'The page content is wider than the viewport, causing an unwanted horizontal scrollbar.',
      expected: 'The layout should fit within the viewport width with no horizontal scrolling, at common screen sizes.',
    };
  }
  if (issue.startsWith('Blank/empty section:')) {
    return {
      actual: issue.replace('Blank/empty section: ', ''),
      expected: 'This section should show its real content (text, cards, images, etc.) — not an empty/blank page.',
    };
  }
  if (issue.startsWith('Page has no <title>')) {
    return {
      actual: 'The page does not set a descriptive browser tab title.',
      expected: 'Each page/section should set a clear, descriptive title for accessibility, SEO, and multi-tab navigation.',
    };
  }
  if (issue.startsWith('Functional test:') || issue.startsWith('Functional test error:')) {
    return {
      actual: issue.replace(/^Functional test( error)?: /, ''),
      expected: 'This feature should respond/work correctly when a real user tries to use it (send a message, upload a file, or create new content).',
    };
  }
  if (issue.startsWith('Loading spinner never finishes:')) {
    return {
      actual: issue.replace('Loading spinner never finishes: ', ''),
      expected: 'The loading indicator should disappear once the real content (e.g. duration, value, data) has loaded, within a few seconds. It should never spin forever.',
    };
  }
  if (issue.startsWith('Duplicate content:')) {
    return {
      actual: issue.replace('Duplicate content: ', ''),
      expected: 'Each item in a list should be a distinct, correctly-loaded entry — not the same content repeated multiple times.',
    };
  }
  if (issue.startsWith('Dead link:')) {
    return {
      actual: issue.replace('Dead link: ', ''),
      expected: 'Every link should take the user somewhere real, or should be removed/disabled if it has no destination yet.',
    };
  }
  if (issue.includes('is clipped/cut off')) {
    return {
      actual: issue,
      expected: 'Text should either fit inside its container, wrap to a new line, or show "..." (ellipsis) so nothing important is hidden from the user.',
    };
  }
  if (issue.includes('very small font size')) {
    return {
      actual: issue,
      expected: 'Text should use a readable font size (generally 12px or larger) so users do not need to zoom in to read it.',
    };
  }
  if (issue.startsWith('Form field')) {
    return {
      actual: issue,
      expected: 'Every form field should have a clear label, placeholder, or aria-label so users know what information to enter.',
    };
  }
  return { actual: issue, expected: 'This should display and behave correctly.' };
}

const ACTUAL_EXPECTED = {
  Network: {
    actual: 'While this section was being tested, a background request that this page makes failed or returned an error response. This was captured automatically by monitoring the page\'s Network activity (the same data shown in the browser\'s DevTools Network tab) — the exact failing request is shown in the detail box below.',
    expected: 'The request should complete successfully (HTTP 200) so the content or feature that depends on it works normally.',
  },
  Console: {
    actual: 'While this section was being tested, the browser logged this error in its JavaScript console. This was captured automatically (the same data shown in DevTools\' Console tab) — the exact error text is shown in the detail box below.',
    expected: 'The page should run with no errors in the console during normal use.',
  },
  'Page Error': {
    actual: 'While this section was being tested, an uncaught JavaScript exception occurred that can stop part of the page from working. This was captured automatically from the browser\'s console/error stream — the exact error text is shown in the detail box below.',
    expected: 'The page should run without uncaught exceptions, so every feature keeps working.',
  },
};

function reproSteps(r, targetUrl) {
  const steps = [`Open ${targetUrl} in a browser.`];
  if (r.loginWasUsed) steps.push('Log in with a valid email and password.');
  if (r.isClick) {
    steps.push(`Click on "${r.sectionLabel}" in the menu/sidebar.`);
  } else if (r.sectionLabel && r.sectionLabel !== 'Home') {
    steps.push(`Navigate to the "${r.sectionLabel}" section (${r.url}).`);
  }
  steps.push('Open the browser\'s DevTools (F12) and check the Network and Console tabs.');
  steps.push('Observe the section loading, as described below.');
  return steps;
}

function boxedImage(imgData, w, h) {
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 12, color: 'B7C3D6' },
      bottom: { style: BorderStyle.SINGLE, size: 12, color: 'B7C3D6' },
      left: { style: BorderStyle.SINGLE, size: 12, color: 'B7C3D6' },
      right: { style: BorderStyle.SINGLE, size: 12, color: 'B7C3D6' },
    },
    rows: [new TableRow({ children: [
      new TableCell({
        shading: { type: ShadingType.CLEAR, fill: 'F4F7FB' },
        margins: { top: 150, bottom: 150, left: 150, right: 150 },
        children: [new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [new ImageRun({ data: imgData, transformation: { width: w, height: h }, type: 'png' })],
        })],
      }),
    ]})],
  });
}

function detailBox(label, content) {
  const bodyParagraphs = Array.isArray(content)
    ? content.map(({ k, v }) => new Paragraph({
        spacing: { after: 40 },
        children: [
          new TextRun({ text: `${k}: `, bold: true, font: 'Consolas', size: 18, color: '7A1F1F' }),
          new TextRun({ text: v, font: 'Consolas', size: 18, color: '333333' }),
        ],
      }))
    : [new Paragraph({ children: [new TextRun({ text: content, font: 'Consolas', size: 18, color: '333333' })] })];

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 6, color: 'D9A5A5' },
      bottom: { style: BorderStyle.SINGLE, size: 6, color: 'D9A5A5' },
      left: { style: BorderStyle.SINGLE, size: 6, color: 'D9A5A5' },
      right: { style: BorderStyle.SINGLE, size: 6, color: 'D9A5A5' },
    },
    rows: [new TableRow({ children: [
      new TableCell({
        shading: { type: ShadingType.CLEAR, fill: 'FCEEEE' },
        margins: { top: 100, bottom: 100, left: 150, right: 150 },
        children: [
          new Paragraph({ spacing: { after: 60 }, children: [new TextRun({ text: `🔎 ${label}`, bold: true, color: ACCENT_RED, size: 18 })] }),
          ...bodyParagraphs,
        ],
      }),
    ]})],
  });
}

function banner(text, bg, color) {
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 4, color: color },
      bottom: { style: BorderStyle.SINGLE, size: 4, color: color },
      left: { style: BorderStyle.SINGLE, size: 24, color: color },
      right: { style: BorderStyle.SINGLE, size: 4, color: bg },
    },
    rows: [new TableRow({ children: [
      new TableCell({
        shading: { type: ShadingType.CLEAR, fill: bg },
        margins: { top: 100, bottom: 100, left: 150, right: 150 },
        children: [new Paragraph({ children: [new TextRun({ text, bold: true, color, size: 24 })] })],
      }),
    ]})],
  });
}

function calloutBox(label, text, bg, border, textColor) {
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 6, color: border },
      bottom: { style: BorderStyle.SINGLE, size: 6, color: border },
      left: { style: BorderStyle.SINGLE, size: 6, color: border },
      right: { style: BorderStyle.SINGLE, size: 6, color: border },
    },
    rows: [new TableRow({ children: [
      new TableCell({
        shading: { type: ShadingType.CLEAR, fill: bg },
        margins: { top: 100, bottom: 100, left: 150, right: 150 },
        children: [new Paragraph({ children: [
          new TextRun({ text: `${label}: `, bold: true, color: textColor }),
          new TextRun({ text }),
        ]})],
      }),
    ]})],
  });
}

function issuesForPage(r, includeConsole) {
  const out = [
    ...r.uiIssues.map(x => ['UI', x]),
    ...r.networkIssues.map(x => ['Network', x]),
  ];
  if (includeConsole) {
    out.push(...r.consoleErrors.map(x => ['Console', x]));
    out.push(...r.pageErrors.map(x => ['Page Error', x]));
  }
  return out;
}

async function buildDocxReport(jobId, targetUrl, results, includeConsole, scopeLabel) {
  const totalIssues = results.reduce((sum, r) => sum + issuesForPage(r, includeConsole).length, 0);

  const summaryRows = [
    new TableRow({ children: [cell('Website Tested', true), cell(targetUrl, false)] }),
    new TableRow({ children: [cell('Testing Scope', true), cell(scopeLabel || 'Full Auto Scan', false)] }),
    new TableRow({ children: [cell('Sections Tested', true), cell(String(results.length), false)] }),
    new TableRow({ children: [cell('Total Issues Found', true), cell(String(totalIssues), false)] }),
    new TableRow({ children: [cell('Console Errors Included', true), cell(includeConsole ? 'Yes' : 'No (Network + UI only)', false)] }),
    new TableRow({ children: [cell('Tested By', true), cell('QA Aditya Kumar', false)] }),
    new TableRow({ children: [cell('Date Generated', true), cell(new Date().toLocaleString(), false)] }),
  ];

  const overviewRows = [
    new TableRow({ children: [cell('#', true), cell('Section', true), cell('Status', true)] }),
    ...results.map((r, i) => {
      const issueCount = issuesForPage(r, includeConsole).length;
      const statusText = issueCount === 0 ? '✅ Working' : `❌ ${issueCount} issue(s)`;
      return new TableRow({ children: [
        cell(String(i + 1), false),
        cell(labelOf(r).slice(0, 70), false),
        cell(statusText, false),
      ]});
    }),
  ];

  const children = [
    new Paragraph({
      children: [new TextRun({ text: 'QA Aditya Kumar', bold: true, size: 22, color: BRAND })],
    }),
    new Paragraph({ text: 'Website Testing Report', heading: HeadingLevel.TITLE }),
    new Paragraph({
      spacing: { before: 100, after: 200 },
      children: [
        new TextRun({ text: 'Website Tested: ', bold: true, size: 26 }),
        new TextRun({ text: targetUrl, size: 26, color: BRAND, underline: {} }),
      ],
    }),
    new Table({ width: { size: 100, type: WidthType.PERCENTAGE }, rows: summaryRows }),
    new Paragraph({ text: '' }),
    new Paragraph({ text: 'How to Read This Report', heading: HeadingLevel.HEADING_2 }),
    new Paragraph({ bullet: { level: 0 }, children: [new TextRun({ text: 'Each issue below is sourced from either the Network tab (a real API call that failed) or a direct visual/functional check (broken button, overlap, blank page, etc.) — never generic guesses.' })] }),
    new Paragraph({ bullet: { level: 0 }, children: [new TextRun({ text: 'Every issue shows: Steps to Reproduce → Actual vs Expected Behavior → Screenshot → the exact technical detail (API endpoint, method, status code, or error) that caused it.' })] }),
    new Paragraph({ bullet: { level: 0 }, children: [new TextRun({ text: 'Frontend = UI/visual problems on the page. Backend = a server/API request that failed. See "Bugs by Category" below for a quick split.' })] }),
    new Paragraph({ text: '' }),
    new Paragraph({ text: 'Summary — What Works, What Doesn\'t', heading: HeadingLevel.HEADING_1 }),
    new Table({ width: { size: 100, type: WidthType.PERCENTAGE }, rows: overviewRows }),
    new Paragraph({ text: '' }),
    new Paragraph({ text: 'Bugs by Category', heading: HeadingLevel.HEADING_1 }),
  ];

  for (const category of ['Frontend', 'Backend']) {
    children.push(new Paragraph({ text: category, heading: HeadingLevel.HEADING_2 }));
    let found = false;
    results.forEach((r, i) => {
      const matches = issuesForPage(r, includeConsole).filter(([cat]) => CATEGORY_OF[cat] === category);
      matches.forEach(([cat, issue]) => {
        found = true;
        children.push(new Paragraph({
          bullet: { level: 0 },
          children: [
            new TextRun({ text: `[${i + 1}. ${labelOf(r)}] `, bold: true }),
            new TextRun({ text: `(${cat}) `, italics: true }),
            new TextRun({ text: cat === 'Network' ? formatNetworkIssue(issue) : issue }),
          ]
        }));
      });
    });
    if (!found) {
      children.push(new Paragraph({ children: [new TextRun({ text: `No ${category.toLowerCase()} issues found.`, color: ACCENT_GREEN })] }));
    }
    children.push(new Paragraph({ text: '' }));
  }

  children.push(new Paragraph({ text: 'Section-by-Section Findings', heading: HeadingLevel.HEADING_1, pageBreakBefore: true }));

  let workingSections = [];
  let brokenSections = [];
  let categoryTally = {};

  for (let i = 0; i < results.length; i++) {
    const r = results[i];
    const allIssues = issuesForPage(r, includeConsole);

    children.push(new Paragraph({
      text: `${i + 1}. ${labelOf(r)}`,
      heading: HeadingLevel.HEADING_2,
      pageBreakBefore: i > 0,
      spacing: { before: 200 },
    }));
    children.push(new Paragraph({ children: [new TextRun({ text: r.url, italics: true, color: '555555' })] }));
    children.push(new Paragraph({ text: '' }));

    if (r.perf && (r.perf.loadTime != null || r.perf.fcp != null)) {
      const score = perfScore(r.perf);
      const scoreColor = score == null ? '555555' : score >= 90 ? ACCENT_GREEN : score >= 60 ? 'B8860B' : ACCENT_RED;
      children.push(new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [
          new TableRow({ children: [
            cell('⚡ Performance Score', true),
            cell(score != null ? `${score} / 100` : 'N/A', false),
            cell('First Contentful Paint', true),
            cell(r.perf.fcp != null ? `${r.perf.fcp} ms (${perfRating(r.perf.fcp, 1800, 3000)})` : 'N/A', false),
          ]}),
          new TableRow({ children: [
            cell('Page Load Time', true),
            cell(r.perf.loadTime != null ? `${r.perf.loadTime} ms (${perfRating(r.perf.loadTime, 2500, 4500)})` : 'N/A', false),
            cell('Server Response (TTFB)', true),
            cell(r.perf.ttfb != null ? `${r.perf.ttfb} ms (${perfRating(r.perf.ttfb, 800, 1800)})` : 'N/A', false),
          ]}),
        ],
      }));
      children.push(new Paragraph({ text: '' }));
    }

    let imgData = null, imgW = 0, imgH = 0;
    if (fs.existsSync(r.screenshotPath)) {
      try {
        const imgBuffer = fs.readFileSync(r.screenshotPath);
        imgData = new Uint8Array(imgBuffer.buffer, imgBuffer.byteOffset, imgBuffer.byteLength);
        const dims = sizeOf(imgData);
        imgW = 500;
        const ratio = dims.height / dims.width;
        imgH = Math.round(imgW * ratio) > 700 ? 700 : Math.round(imgW * ratio);
      } catch (e) {
        children.push(new Paragraph({ text: `(screenshot unavailable: ${e.message})` }));
        imgData = null;
      }
    }

    if (allIssues.length === 0) {
      workingSections.push(labelOf(r));
      if (imgData) children.push(boxedImage(imgData, imgW, imgH));
      children.push(new Paragraph({ text: '' }));
      children.push(new Paragraph({
        children: [new TextRun({ text: '✔ Working as Expected — no issues found on this section.', color: ACCENT_GREEN, bold: true })]
      }));
    } else {
      brokenSections.push(labelOf(r));
      const steps = reproSteps(r, targetUrl);

      allIssues.forEach(([cat, issue], idx) => {
        categoryTally[cat] = (categoryTally[cat] || 0) + 1;
        const aeBase = cat === 'UI' ? uiActualExpected(issue) : (ACTUAL_EXPECTED[cat] || { actual: issue, expected: 'This should work without error.' });
        let ae;
        if (cat === 'UI') {
          ae = aeBase;
        } else if (cat === 'Network') {
          const np = parseNetworkIssue(issue);
          const sentence = np.kind === 'status'
            ? `The ${np.method} request to this API failed with HTTP ${np.status}${np.statusText ? ' (' + np.statusText + ')' : ''}.`
            : np.kind === 'failed'
              ? `The ${np.method} request to this API never completed — the browser reported "${np.errorText}".`
              : formatNetworkIssue(issue);
          ae = { ...aeBase, actual: `${aeBase.actual} Specifically: ${sentence}` };
        } else {
          ae = { ...aeBase, actual: `${aeBase.actual} Specifically: ${issue}` };
        }

        children.push(new Paragraph({ spacing: { before: 250 }, text: '' }));
        children.push(banner(`🐞  Issue ${idx + 1} — ${CATEGORY_OF[cat] || 'Other'} / ${cat}`, 'DCE6F5', BRAND));
        children.push(new Paragraph({ text: '' }));

        children.push(new Paragraph({ children: [new TextRun({ text: '📋 Steps to Reproduce', bold: true, color: BRAND })] }));
        steps.forEach((s) => {
          children.push(new Paragraph({ numbering: { reference: 'repro-steps', level: 0 }, children: [new TextRun({ text: s })] }));
        });
        children.push(new Paragraph({ text: '' }));

        children.push(calloutBox('Actual Behavior', ae.actual, 'FCEEEE', 'E0B4B4', ACCENT_RED));
        children.push(new Paragraph({ text: '' }));
        children.push(calloutBox('Expected Behavior', ae.expected, 'EAF6EE', 'A9D3B6', ACCENT_GREEN));
        children.push(new Paragraph({ text: '' }));

        children.push(new Paragraph({ children: [new TextRun({ text: '📷 Screenshot', bold: true, color: BRAND })] }));
        children.push(new Paragraph({ text: '' }));
        if (imgData) children.push(boxedImage(imgData, imgW, imgH));
        children.push(new Paragraph({ text: '' }));

        if (cat === 'Network') {
          const np = parseNetworkIssue(issue);
          const fields = np.kind === 'status'
            ? [
                { k: 'API Endpoint', v: np.url },
                { k: 'Request Method', v: np.method },
                { k: 'Result', v: `HTTP ${np.status}${np.statusText ? ' ' + np.statusText : ''} (error response from server)` },
              ]
            : np.kind === 'failed'
              ? [
                  { k: 'API Endpoint', v: np.url },
                  { k: 'Request Method', v: np.method },
                  { k: 'Result', v: `Request never completed — ${np.errorText}` },
                ]
              : [{ k: 'Detail', v: formatNetworkIssue(issue) }];
          children.push(detailBox('Network Tab Detail', fields));
        } else {
          children.push(detailBox(DETAIL_LABEL[cat] || 'Technical Detail', issue));
        }
        children.push(new Paragraph({ text: '' }));
      });
    }
  }

  children.push(new Paragraph({ text: 'What Worked', heading: HeadingLevel.HEADING_1, pageBreakBefore: true }));
  if (workingSections.length === 0) {
    children.push(new Paragraph({ children: [new TextRun({ text: 'Every tested section had at least one issue — see above for details.', color: ACCENT_RED })] }));
  } else {
    workingSections.forEach(name => {
      children.push(new Paragraph({ bullet: { level: 0 }, children: [new TextRun({ text: `${name} — working as expected.`, color: ACCENT_GREEN })] }));
    });
  }

  const topCategory = Object.entries(categoryTally).sort((a, b) => b[1] - a[1])[0];
  children.push(new Paragraph({ text: 'Conclusion', heading: HeadingLevel.HEADING_1 }));
  children.push(new Paragraph({ text: '' }));
  children.push(new Paragraph({ children: [new TextRun({
    text: `Out of ${results.length} section(s) tested on ${targetUrl}, ${workingSections.length} worked as expected and ${brokenSections.length} had at least one issue, for a total of ${results.reduce((s, r) => s + issuesForPage(r, includeConsole).length, 0)} issue(s) found. ` +
      (topCategory ? `The most common type of issue was "${topCategory[0]}" (${topCategory[1]} occurrence(s)). ` : '') +
      `Backend/network issues indicate problems on the server or with third-party resources, while frontend/UI/console issues point to problems in the page's own code. It is recommended to fix the issues flagged above, starting with any that repeat across many sections, since those affect the most users.`
  })] }));

  const doc = new Document({
    numbering: {
      config: [{
        reference: 'repro-steps',
        levels: [{ level: 0, format: 'decimal', text: '%1.', alignment: AlignmentType.START }],
      }],
    },
    sections: [{ children }],
  });
  const buffer = await Packer.toBuffer(doc);
  const reportPath = path.join(REPORTS_DIR, jobId, 'report.docx');
  fs.writeFileSync(reportPath, buffer);
  return `/reports/${jobId}/report.docx`;
}

function cell(text, shaded) {
  return new TableCell({
    width: { size: 30, type: WidthType.PERCENTAGE },
    shading: shaded ? { type: ShadingType.CLEAR, fill: 'E8EEF5' } : undefined,
    children: [new Paragraph({ children: [new TextRun({ text, bold: shaded, color: shaded ? BRAND : undefined })] })],
  });
}

app.post('/api/scan', (req, res) => {
  const { url: targetUrl, email, password, instructions, mode, includeConsole } = req.body;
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
    includeConsole: !!includeConsole,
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
