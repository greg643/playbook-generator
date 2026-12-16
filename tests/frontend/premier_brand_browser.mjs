// Local visual smoke test; synthetic authentication only, no cloud requests.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { mkdir } from 'node:fs/promises';
const require = createRequire(import.meta.url);
const { chromium } = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const origin = process.env.PLAYBOOK_TEST_ORIGIN || 'http://127.0.0.1:8769';
assert.ok(['localhost', '127.0.0.1'].includes(new URL(origin).hostname));
const output = process.env.UI_REVIEW_DIR || 'output/premier-brand-review';
await mkdir(output, { recursive: true });
const browser = await chromium.launch({ headless: true,
  ...(process.env.CHROME_EXECUTABLE ? { executablePath: process.env.CHROME_EXECUTABLE } : {}) });
let checked = 0;
try {
  for (const width of [1440, 390]) {
    for (const name of ['index', 'help', 'pptx-guide', 'reset-password', 'apple-delete', 'hub']) {
      const page = await browser.newPage({ viewport: { width, height: 900 } });
      const errors = [];
      page.on('pageerror', error => errors.push(error.message));
      await page.route('**/*', route => {
        const url = new URL(route.request().url());
        if (url.origin !== origin) return route.abort();
        if (url.pathname === '/api/auth/config') return route.fulfill({ json: { apple: true } });
        if (url.pathname === '/api/auth/me') return route.fulfill(name === 'hub'
          ? { json: { userId: '11111111-1111-4111-8111-111111111111', displayName: 'QA Coach', authMethod: 'apple', appleLinked: true } }
          : { status: 401, json: { error: 'Sign in required' } });
        if (url.pathname.startsWith('/api/')) return route.fulfill({ status: 401, json: { error: 'Sign in required' } });
        return route.continue();
      });
      await page.goto(origin + '/' + (name === 'hub' ? 'index' : name) + '.html');
      await page.evaluate(() => document.fonts.ready);
      if (name === 'index') await page.locator('#appleSigninLink').waitFor();
      if (name === 'hub') await page.locator('a[href="/editor"]').waitFor();
      assert.equal(await page.locator('.gp-brand img').evaluate(img => img.complete && img.naturalWidth > 0), true);
      assert.equal(await page.evaluate(() => document.fonts.check('800 23px "Barlow Condensed"')), true);
      assert.equal(await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth), true, name + ' fits ' + width);
      assert.deepEqual(errors, [], name);
      await page.screenshot({ path: output + '/' + name + '-' + width + '.png', fullPage: true });
      await page.close();
      checked++;
    }
  }
  console.log(JSON.stringify({ status: 'PASS', checked, authentication: 'synthetic; no production login tested' }));
} finally { await browser.close(); }
