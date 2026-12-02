const { test, expect } = require('@playwright/test');

test('desktop: navigation, collapsible sidebar, UAT banner and modules work', async ({ page }) => {
  const pageErrors = [];
  page.on('pageerror', error => pageErrors.push(error.message));
  await page.setViewportSize({ width: 1365, height: 900 });
  await page.goto('/');
  await expect(page.locator('#lensaSidebar')).toBeVisible();
  await expect(page.locator('#uatBanner')).toContainText('User Acceptance Testing');
  await expect(page.locator('#serviceLauncher')).toHaveCount(0);
  await expect(page.locator('#quickAccessSection')).toHaveCount(0);
  await expect(page.locator('#homeGrid .home-panel')).toHaveCount(1);

  const collapse = page.locator('.lensa-collapse-trigger');
  await collapse.click();
  await expect(page.locator('body')).toHaveClass(/lensa-sidebar-collapsed/);
  await expect(page.locator('.page')).toHaveCSS('margin-left', '76px');
  await collapse.click();
  await expect(page.locator('body')).not.toHaveClass(/lensa-sidebar-collapsed/);

  await page.locator('[data-lensa-nav="agenda"]').click();
  await expect(page.locator('#agendaModule')).toBeVisible();
  await expect(page.locator('#menus')).toBeVisible();
  await expect(page.locator('#agendaModuleList')).toBeVisible();

  await page.locator('[data-lensa-nav="suket"]').click();
  await expect(page.locator('#presensiModule')).toBeVisible();
  await expect(page.locator('#homeHero')).toBeHidden();
  await expect(page.locator('#suketJenisSelector')).toBeVisible();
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

  await page.locator('[data-lensa-admin="true"]').click();
  await expect(page.locator('#adminOverlay')).toBeVisible();
  await expect(page.locator('#adminOverlay .admin-toolbar button')).toContainText(['Tambah Button', 'Pengumuman', 'Kelola Agenda', 'Akses Cepat', 'Administrasi SUKET']);
  await page.locator('#adminOverlay .close').click();
  expect(pageErrors).toEqual([]);
});

test('mobile: drawer opens, closes and navigation remains accessible', async ({ page }) => {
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

  await trigger.click();
  await page.locator('[data-lensa-nav="agenda"]').click();
  await expect(page.locator('#agendaModule')).toBeVisible();
  await expect(page.locator('#menus')).toBeVisible();
  await expect(page.locator('body')).not.toHaveClass(/lensa-drawer-open/);
  expect(pageErrors).toEqual([]);
});
