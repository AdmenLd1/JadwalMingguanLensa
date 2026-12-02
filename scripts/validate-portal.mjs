import { readFileSync } from 'node:fs';

const html = readFileSync(new URL('../index.html', import.meta.url), 'utf8');
const checks = [];
function check(name, condition) {
  checks.push({ name, passed: Boolean(condition) });
  if (!condition) console.error('FAIL:', name);
  else console.log('PASS:', name);
}

const inlineScripts = [...html.matchAll(/<script(?![^>]*\\bsrc=)[^>]*>([\\s\\S]*?)<\\/script>/gi)]
  .map(match => match[1])
  .filter(source => source.trim());

let scriptsParse = inlineScripts.length > 0;
for (const source of inlineScripts) {
  try { new Function(source); }
  catch (error) { scriptsParse = false; console.error(error); }
}
check('Inline JavaScript parses', scriptsParse);
check('Responsive sidebar exists', html.includes('id="lensaSidebar"') && html.includes('function toggleLensaDrawer()'));
check('Mobile drawer backdrop exists', html.includes('class="lensa-drawer-backdrop"'));
check('Service launcher exists', html.includes('id="serviceLauncher"'));
check('All primary navigation routes exist', ['home','agenda','suket','presensi','cuti','turunjaga'].every(key => html.includes("lensaNavigate('" + key + "')")));
check('Existing SUKET and attendance handlers remain', ['submitCombinedTjForm','submitStandaloneSuketV2Client','openPresensiModule'].every(name => html.includes('function ' + name + '(')));
check('Existing leave and night-duty modules remain', ['openRekapCutiApp','openRekapTJApp','closeRekapCutiApp','closeRekapTJApp'].every(name => html.includes('function ' + name + '(')));
check('Announcement shortcut restores home before scrolling', html.includes('function focusAnnouncement(){\\n  if(typeof lensaCloseOtherModules'));

const failed = checks.filter(item => !item.passed);
console.log('\\n' + (checks.length - failed.length) + '/' + checks.length + ' checks passed.');
if (failed.length) process.exit(1);
