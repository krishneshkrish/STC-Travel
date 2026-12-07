import * as http from 'http';
import * as fs from 'fs';
import * as path from 'path';
import * as assert from 'assert';
import { createRequire } from 'module';

const require = createRequire(import.meta.url);
const { chromium } = require(process.env.PLAYWRIGHT_PKG || 'playwright');

const distDir = process.env.E2E_DIST_DIR || path.resolve('dist');

function startStaticServer(rootDir) {
  return new Promise((resolve) => {
    const server = http.createServer((req, res) => {
      const reqPath = (req.url || '/').split('?')[0];
      const filePath = path.join(rootDir, reqPath === '/' ? 'index.html' : reqPath);
      if (!fs.existsSync(filePath)) {
        res.writeHead(404);
        res.end('Not found');
        return;
      }
      const ext = path.extname(filePath);
      const mime = ext === '.js' ? 'application/javascript' : ext === '.html' ? 'text/html' : 'text/plain';
      res.writeHead(200, { 'Content-Type': mime });
      fs.createReadStream(filePath).pipe(res);
    });
    server.listen(0, '127.0.0.1', () => {
      const addr = server.address();
      resolve({ server, url: `http://127.0.0.1:${addr.port}` });
    });
  });
}

async function runTests() {
  const { server, url } = await startStaticServer(distDir);
  const browser = await chromium.launch({ headless: true, channel: 'chrome' }).catch(() =>
    chromium.launch({ headless: true, channel: 'msedge' })
  );

  const results = [];
  const record = (name, fn) => async () => {
    const page = await browser.newPage({ viewport: { width: 1440, height: 900 } });
    page.setDefaultTimeout(10000);
    const consoleErrors = [];
    page.on('pageerror', (err) => consoleErrors.push(err.message));
    try {
      await fn(page);
      const blockedFlows = await page.evaluate(() => window.__BLOCKED_FLOW_CALLS__ || []);
      assert.strictEqual(blockedFlows.length, 0, `Expected 0 Power Automate flow calls, got ${blockedFlows.length}`);
      results.push({ name, status: 'PASS', errors: consoleErrors.length });
      console.log(`PASS: ${name}`);
    } catch (err) {
      results.push({ name, status: 'FAIL', error: err.message });
      console.error(`FAIL: ${name} -> ${err.message}`);
    } finally {
      await page.close();
    }
  };

  const openRole = async (page, roleKey) => {
    await page.goto(`${url}/?role=${roleKey}`, { waitUntil: 'networkidle' });
    await page.evaluate((r) => localStorage.setItem('stc_test_role', r), roleKey);
  };

  const clickNav = async (page, label) => {
    await page.locator(`span:text-is("${label}")`).first().click({ force: true });
    await page.waitForTimeout(300);
  };

  const expandSidebar = async (page) => {
    const btn = page.locator('button[title="Expand Sidebar"]');
    if (await btn.count()) {
      await btn.click();
    }
  };

  const tests = [
    record('1. Unauthorized Role -> Access Denied', async (page) => {
      await openRole(page, 'Unauthorized');
      await page.getByRole('heading', { name: 'Access Denied' }).waitFor();
    }),

    record('2. EndUser Dashboard, Tickets, Travel, Expenses & FAQs Viewing Rules', async (page) => {
      await openRole(page, 'EndUser');
      await page.getByText('Welcome, Test End User').waitFor();
      assert.strictEqual(await page.getByText('Purchase Request').count(), 0, 'EndUser should not see Purchase Request quick action');

      await expandSidebar(page);
      await clickNav(page, 'Tickets / IT Support');
      await page.getByText('EndUser VPN Issue').waitFor();
      assert.strictEqual(await page.getByText('Other User Laptop Slow').count(), 0, 'EndUser must not see other users tickets');

      // Verify ticketIdDisplay search fix
      await page.locator('input[placeholder*="Search"]').fill('INC-101');
      await page.getByText('EndUser VPN Issue').waitFor();

      await clickNav(page, 'Travel Requests');
      await page.getByText('TR-26-27/0001').waitFor();
      assert.strictEqual(await page.getByText('TR-26-27/0002').count(), 0, 'EndUser must not see other users travel');

      await clickNav(page, 'Expense Claims');
      await page.getByText('CLM-2026-0001').waitFor();
      assert.strictEqual(await page.getByText('CLM-2026-0002').count(), 0, 'EndUser must not see other users expense claims');

      await clickNav(page, 'FAQs');
      await page.getByText('Public FAQ: How to reset password?').waitFor();
      assert.strictEqual(await page.getByText('Private FAQ').count(), 0, 'EndUser must not see Private FAQs');
      assert.strictEqual(await page.getByText('Inactive FAQ').count(), 0, 'EndUser must not see Inactive FAQs');
    }),

    record('3. PurchaseRequester Dashboard & Own PR Viewing Rules', async (page) => {
      await openRole(page, 'PurchaseRequester');
      await page.getByText('Welcome, Test Purchase Requester').waitFor();
      await page.getByText('Purchase Request').first().waitFor();

      await expandSidebar(page);
      await clickNav(page, 'Purchase Requests');
      await page.getByText('PR-2026-001').first().waitFor();
      assert.strictEqual(await page.locator('tbody tr').count(), 1, 'PurchaseRequester must only see their 1 PR');
      assert.strictEqual(await page.getByText('PR-2026-002').count(), 0, 'PurchaseRequester must not see other users PRs');
      assert.strictEqual(await page.getByText('PR-2026-004').count(), 0, 'PurchaseRequester must not see empty-author PRs');
    }),

    record('4. ServiceDeskAgent Dashboard Metrics, Availability & Assigned Tickets', async (page) => {
      await openRole(page, 'ServiceDeskAgent');
      await page.getByRole('heading', { name: 'Agent Dashboard' }).waitFor();
      await page.getByText('ASSIGNED TICKETS').waitFor();
      await page.getByText('PERFORMANCE SCORE').waitFor();
      await page.getByText('Available').first().waitFor();

      await expandSidebar(page);
      await clickNav(page, 'Tickets / IT Support');
      await page.getByText('EndUser VPN Issue').waitFor();
      await page.getByText('Other User Laptop Slow').waitFor();

      await clickNav(page, 'FAQs');
      await page.getByText('Private FAQ: Agent escalation SOP').waitFor();
    }),

    record('5. PurchaseAdmin (Admin Head) Dashboard Metrics, PRs & Reports', async (page) => {
      await openRole(page, 'PurchaseAdmin');
      await page.getByRole('heading', { name: 'Procurement & Purchase Control' }).waitFor();
      await page.getByText('Yearly Budget Control').waitFor();
      await page.getByText('Total Purchase Requests').waitFor();

      await expandSidebar(page);
      await clickNav(page, 'Purchase Requests');
      await page.getByText('Total Purchase Requests (4)').waitFor();
      await page.getByText('PR-2026-001').first().waitFor();
      assert.strictEqual(await page.locator('tbody tr').count(), 4, 'PurchaseAdmin must see all 4 PRs');

      await clickNav(page, 'Reports');
      await page.waitForTimeout(300);
    }),

    record('6. PurchasePerson Upload Quote & Close Purchase Modules', async (page) => {
      await openRole(page, 'PurchasePerson');
      await expandSidebar(page);
      await clickNav(page, 'Upload Quote');
      await page.getByText('PR-2026-002').first().waitFor();

      await clickNav(page, 'Close Purchase');
      await page.getByText('PR-2026-003').first().waitFor();
    }),

    record('7. TravelPerson Travel, Expense Approval UI & Own-Only Tickets', async (page) => {
      await openRole(page, 'TravelPerson');
      await expandSidebar(page);
      await clickNav(page, 'Travel Requests');
      await page.getByText('TR-26-27/0001').waitFor();
      await page.getByText('TR-26-27/0002').waitFor();

      await clickNav(page, 'Expense Claims');
      await page.getByText('CLM-2026-0001').waitFor();
      await page.getByText('CLM-2026-0002').waitFor();
      await page.getByRole('button', { name: /Approve Expense/i }).first().waitFor();

      await clickNav(page, 'Tickets / IT Support');
      await page.getByText('TravelDesk Printer Error').waitFor();
      assert.strictEqual(await page.getByText('EndUser VPN Issue').count(), 0, 'TravelPerson must only see own IT tickets');
    }),

    record('8. FinanceTeam Expense Settlement UI & Own-Only Tickets', async (page) => {
      await openRole(page, 'FinanceTeam');
      await expandSidebar(page);
      await clickNav(page, 'Expense Claims');
      await page.getByText('CLM-2026-0001').waitFor();
      await page.getByText('CLM-2026-0002').waitFor();
      await page.getByRole('button', { name: /Approve & Settle \(Finance\)/i }).first().waitFor();

      await clickNav(page, 'Tickets / IT Support');
      await page.getByText('Finance Tally Access').waitFor();
      assert.strictEqual(await page.getByText('EndUser VPN Issue').count(), 0, 'FinanceTeam must only see own IT tickets');
    }),

    record('9. SuperAdmin Dashboard, Full PR View, Reports, Settings & FAQs', async (page) => {
      await openRole(page, 'SuperAdmin');
      await page.getByRole('heading', { name: 'Super Admin Dashboard' }).waitFor();
      await page.getByText('Total Tickets').waitFor();
      await page.getByText('Active Queue').waitFor();

      await expandSidebar(page);
      await clickNav(page, 'Purchase Requests');
      await page.getByText('Total Purchase Requests (4)').waitFor();
      await page.getByText('PR-2026-001').first().waitFor();
      assert.strictEqual(await page.locator('tbody tr').count(), 4, 'SuperAdmin must see all 4 PRs');

      await clickNav(page, 'Reports');
      await page.waitForTimeout(200);

      await clickNav(page, 'Settings');
      await page.getByText('Role Configuration').first().waitFor();
      await page.getByText('SLA Settings').first().waitFor();

      await clickNav(page, 'FAQs');
      await page.getByText('Private FAQ: Agent escalation SOP').waitFor();
    })
  ];

  for (const t of tests) {
    await t();
  }

  await browser.close();
  server.close();

  const failed = results.filter(r => r.status === 'FAIL');
  console.log(`\nSummary: ${results.length - failed.length}/${results.length} passed`);
  if (failed.length > 0) {
    process.exitCode = 1;
  }
}

runTests().catch((err) => {
  console.error(err);
  process.exit(1);
});
