// test-chrome-profile.js
const { chromium } = require('playwright');

(async () => {
  const chromePath = 'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe';
  const userDataDir = 'C:\\Users\\LEGION\\AppData\\Local\\Google\\Chrome\\User Data\\Profile 1';

  const context = await chromium.launchPersistentContext(userDataDir, {
    headless: false,
    executablePath: chromePath,
  });

  const page = await context.newPage();
  await page.goto('https://facebook.com');

  await page.waitForTimeout(5000);
  await context.close();
})();
