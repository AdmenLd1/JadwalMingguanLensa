import { readFileSync } from 'node:fs';

const html = readFileSync(new URL('../index.html', import.meta.url), 'utf8');
const checks = [];
function check(name, condition) {
  checks.push({ name, passed: Boolean(condition) });
  if (!condition) console.error('FAIL:', name);
  else console.log('PASS:', name);
}

const inlineScripts = [...html.matchAll(/<script(?![^>]*\bsrc=)[^>]*>([\s\S]*?)<\/script>/gi)]
  .map(match => match[1])
  .filter(source => source.trim());
let scriptsParse = inlineScripts.length > 0;
for (const source of inlineScripts) {
  try { new Function(source); }
  catch (error) { scriptsParse = false; console.error(error); }
}
check('Inline JavaScript parses', scriptsParse);
check('Responsive sidebar and desktop collapse exist', html.includes('id="lensaSidebar"') && html.includes('function toggleLensaSidebar()') && html.includes('lensa-sidebar-collapsed'));
check('Mobile drawer backdrop exists', html.includes('class="lensa-drawer-backdrop"'));
check('UAT status banner is present', html.includes('id="uatBanner"') && html.includes('User Acceptance Testing'));
check('Legacy home launchers removed', !html.includes('id="serviceLauncher"') && !html.includes('id="quickAccessSection"'));
check('Home agenda board and separate agenda module exist', html.includes('id="agendaList"') && html.includes('id="agendaModule"') && html.includes('id="agendaModuleList"'));
check('Primary navigation routes are present', ['home','agenda','suket','cuti','turunjaga'].every(key => html.includes("lensaNavigate('" + key + "')")));
check('Single admin entry is centralized in the sidebar', (html.match(/class="lensa-nav-btn" data-lensa-nav="admin"/g) || []).length === 1 && !html.includes('class="lensa-top-btn primary"'));
check('Admin hub contains agenda, quick access, announcement and SUKET controls', ['openAgendaManager()','openQuickAccessManager()','editAnnouncement()','openPresensiAdmin()'].every(name => html.includes(name)));
check('Module-level duplicate admin and home buttons are removed', !html.includes('Menu Admin</button>') && !html.includes('⌂ Beranda</button>'));
check('Presensi is integrated without a separate navigation route', !html.includes('data-lensa-nav="presensi"') && html.includes('id="presensiModule"'));
check('Existing SUKET and attendance handlers remain', ['submitCombinedTjForm','submitStandaloneSuketV2Client','openPresensiModule'].every(name => html.includes('function ' + name + '(')));
check('Existing leave and night-duty modules remain', ['openRekapCutiApp','openRekapTJApp','closeRekapCutiApp','closeRekapTJApp'].every(name => html.includes('function ' + name + '(')));
check('Lucide icon system is included', html.includes('lucide.min.js') && html.includes('data-lucide='));

const failed = checks.filter(item => !item.passed);
console.log('\n' + (checks.length - failed.length) + '/' + checks.length + ' checks passed.');
if (failed.length) process.exit(1);
