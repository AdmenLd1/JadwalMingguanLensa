const { test, expect } = require('@playwright/test');

test('desktop: main navigation and modules remain reachable', async ({ page }) => {
  const pageErrors = [];
  page.on('pageerror', error => pageErrors.push(error.message));
  await page.setViewportSize({ width: 1365, height: 900 });
  await page.goto('/');
  await expect(page.locator('#lensaSidebar')).toBeVisible();
  await expect(page.locator('#serviceLauncher')).toBeVisible();

  await page.getByRole('button', { name: /Pengajuan SUKET/ }).click();
  await expect(page.locator('#presensiModule')).toBeVisible();
  await expect(page.locator('#homeHero')).toBeHidden();
  await page.locator('#presensiModule button[onclick="closePresensiModule()"]').click();
  await expect(page.locator('#homeHero')).toBeVisible();

  await page.locator('[data-lensa-nav="cuti"]').click();
  await expect(page.locator('#rekapCutiApp')).toBeVisible();
  await page.locator('#rekapCutiApp button[onclick="closeRekapCutiApp()"]').click();
  await expect(page.locator('#rekapCutiApp')).toBeHidden();

  await page.locator('[data-lensa-nav="turunjaga"]').click();
  await expect(page.locator('#rekapTJApp')).toBeVisible();
  await page.locator('#rekapTJApp button[onclick="closeRekapTJApp()"]').click();
  await expect(page.locator('#rekapTJApp')).toBeHidden();

  await page.locator('.lensa-top-btn.primary').click();
  await expect(page.locator('#adminOverlay')).toBeVisible();
  await page.locator('#adminOverlay .close').click();
  expect(pageErrors).toEqual([]);
});

test('mobile: drawer opens, closes, and service tiles work', async ({ page }) => {
  const pageErrors = [];
  page.on('pageerror', error => pageErrors.push(error.message));
  await page.setViewportSize({ width: 390, height: 844 });
  await page.goto('/');
  const trigger = page.locator('.lensa-mobile-trigger');
  await expect(trigger).toBeVisible();
  await trigger.click();
  await expect(page.locator('body')).toHaveClass(/lensa-drawer-open/);
  await page.locator('.lensa-drawer-backdrop').click({ position: { x: 350, y: 400 } });
  await expect(page.locator('body')).not.toHaveClass(/lensa-drawer-open/);

  await page.getByRole('button', { name: /Informasi Cuti/ }).click();
  await expect(page.locator('#rekapCutiApp')).toBeVisible();
  await page.locator('#rekapCutiApp button[onclick="closeRekapCutiApp()"]').click();
  await expect(page.locator('#serviceLauncher')).toBeVisible();
  expect(pageErrors).toEqual([]);
});
