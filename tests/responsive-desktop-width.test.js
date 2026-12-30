const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');

const root = path.resolve(__dirname, '..');
const indexHtml = fs.readFileSync(path.join(root, 'index.html'), 'utf8');
const css = fs.readFileSync(path.resolve(__dirname, '..', 'style.html'), 'utf8')
  + indexHtml.match(/<style>([\s\S]*?)<\/style>/)[1];

function blockAfter(source, marker) {
  const markerIndex = source.indexOf(marker);
  assert.notEqual(markerIndex, -1, `missing ${marker}`);
  const openIndex = source.indexOf('{', markerIndex + marker.length);
  assert.notEqual(openIndex, -1, `missing block for ${marker}`);
  let depth = 0;
  for (let index = openIndex; index < source.length; index += 1) {
    if (source[index] === '{') depth += 1;
    if (source[index] === '}') depth -= 1;
    if (depth === 0) return source.slice(openIndex + 1, index);
  }
  assert.fail(`unterminated block for ${marker}`);
}

function parseDockClamp(source) {
  const match = source.match(
    /--rail:\s*clamp\(\s*(\d+)px,\s*([\d.]+)vw,\s*(\d+)px\s*\)/
  );
  assert.ok(match, 'desktop dock width must use a pixel/vw/pixel clamp');
  return {
    minimum: Number(match[1]),
    fluid: Number(match[2]),
    maximum: Number(match[3])
  };
}

const clamp = (low, preferred, high) => Math.min(high, Math.max(low, preferred));

test('desktop dock follows the glass rail and keeps the map full bleed', () => {
  const dock = parseDockClamp(css);
  assert.deepEqual(dock, { minimum:338, fluid:27, maximum:396 });
  assert.match(blockAfter(css, ':is(#side-panel,#shared-side-panel)'), /width:\s*var\(--rail\)/);
  assert.match(blockAfter(css, ':is(#panel-toggle,#shared-panel-toggle)'), /left:\s*calc\(var\(--rail\) \+ 28px\)/);
  assert.match(blockAfter(css, ':root body :is(#map,#shared-map)'), /right:\s*0/);
});

test('search stays inside the rail and leaves the dock toggle and display actions reachable', () => {
  const dock = parseDockClamp(css);
  const search = blockAfter(css, ':is(#map-search-bar,#shared-map-search-bar)');
  assert.match(search, /width:\s*calc\(var\(--rail\) - 28px\)/);
  assert.match(search, /left:\s*34px/);
  for (const width of [761, 900, 1023, 1024, 1100, 1200, 1280, 1440]) {
    const rail = clamp(dock.minimum, width * dock.fluid / 100, dock.maximum);
    const toggleLeft = rail + 28;
    assert.ok(34 + rail - 28 <= toggleLeft - 12);
    assert.ok(toggleLeft + 44 <= width - 78 - 192);
    if (width >= 1024) assert.ok(width - rail >= 684);
  }
});

test('the same rail keeps a continuous width across compact and desktop layouts', () => {
  const dock = parseDockClamp(css);
  const desktopAt = width => clamp(dock.minimum, width * dock.fluid / 100, dock.maximum);
  assert.ok(Math.abs(desktopAt(1023) - desktopAt(1024)) <= 2);
  assert.ok(Math.abs(desktopAt(1366) - 369) <= 1);
  assert.ok(Math.abs(desktopAt(1440) - 389) <= 1);
  assert.equal(desktopAt(1920), 396);
});

test('responsive width work leaves mobile and JavaScript thresholds intact', () => {
  assert.match(indexHtml, /const narrowViewMedia = window\.matchMedia\('\(max-width: 640px\)'\);/);
  assert.match(
    indexHtml,
    /let isPanelVisible = narrowViewMedia\.matches \|\| window\.matchMedia\('\(min-width: 900px\)'\)\.matches;/
  );
  const mobileSource = css.slice(css.indexOf('/* Phase 9.5-F UI-7'));
  const mobile = blockAfter(mobileSource, '@media (max-width: 640px)');
  assert.match(blockAfter(mobile, 'body.narrow-view #side-panel'), /width:\s*100%/);
  assert.match(
    blockAfter(mobile, 'body.narrow-view #map-search-bar'),
    /width:\s*calc\(100vw - 32px\)/
  );
});
