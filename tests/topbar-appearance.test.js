const { markup } = require('./index-language').indexLanguage('ja');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');

const indexHtml = markup(fs.readFileSync(path.resolve(__dirname, '..', 'index.html'), 'utf8'));
const css = fs.readFileSync(path.resolve(__dirname, '..', 'style.html'), 'utf8')
  + indexHtml.match(/<style>([\s\S]*?)<\/style>/)[1];

function blockAfter(source, selector) {
  const start = source.indexOf(selector);
  assert.notEqual(start, -1, `Expected ${selector}`);
  const open = source.indexOf('{', start);
  let depth = 0;
  for (let index = open; index < source.length; index += 1) {
    if (source[index] === '{') depth += 1;
    if (source[index] === '}') depth -= 1;
    if (depth === 0) return source.slice(open + 1, index);
  }
  assert.fail(`Could not parse ${selector}`);
}

function elementWithId(id) {
  const match = indexHtml.match(new RegExp(`<([a-z]+)\\b[^>]*\\bid="${id}"[^>]*>[\\s\\S]*?<\\/\\1>`));
  assert.ok(match, `Expected element #${id}`);
  return match[0];
}

test('the floating header leaves a gap before search and shares its width with the list', () => {
  const header = blockAfter(css, ':is(#topbar,#shared-topbar)');
  assert.match(header, /inset:\s*24px auto auto 20px/);
  assert.match(header, /height:\s*52px/);
  assert.match(header, /width:\s*var\(--rail\)/);
  assert.match(blockAfter(css, ':is(#map-search-bar,#shared-map-search-bar)'), /top:\s*80px/);
  assert.match(blockAfter(css, ':is(#panel-toggle,#shared-panel-toggle)'), /top:\s*24px/);
  assert.match(blockAfter(css, '@media (max-width:760px)'), /#map-search-bar,#shared-map-search-bar\) \{\s*top:calc\(14px \+ var\(--safe-area-top\)\)/);
});

test('persistent topbar actions are borderless and transparent until hover', () => {
  const button = blockAfter(css, '#topbar .text-btn');
  const hover = blockAfter(css, '#topbar .text-btn:hover');

  assert.match(button, /min-height:\s*44px/);
  assert.match(button, /border:\s*0/);
  assert.match(button, /background:\s*transparent/);
  assert.match(hover, /background:\s*var\(--color-surface-muted\)/);
});

test('topbar and its menu use inline line icons without emoji or icon dependencies', () => {
  const topbar = indexHtml.slice(
    indexHtml.indexOf('<div id="topbar">'),
    indexHtml.indexOf('<div class="share-banner">')
  );
  [
    'topbar-brand-icon',
    'topbar-share-icon',
    'topbar-data-icon',
    'topbar-more-icon',
    'topbar-preview-icon',
    'panel-toggle-icon',
    'topbar-settings-icon',
    'topbar-help-icon',
    'theme-icon-moon',
    'theme-icon-sun',
    'topbar-drive-icon'
  ].forEach((className) => {
    assert.match(topbar, new RegExp(`<svg[^>]*class="[^"]*${className}[^"]*"`), `missing ${className}`);
  });
  assert.doesNotMatch(topbar, /📍|⚙|🌙|☀|↗/u);
  assert.doesNotMatch(topbar, /<img\b|<use\b|iconify|font-awesome/i);
});

test('icon-only topbar controls retain accessible names and standard actions retain 44px targets', () => {
  const panelToggle = elementWithId('panel-toggle');
  const moreToggle = elementWithId('more-menu-toggle');

  assert.match(panelToggle, /aria-label="一覧を閉じる"/);
  assert.match(panelToggle, /title="一覧を閉じる"/);
  assert.match(moreToggle, /aria-label="その他の操作"/);
  assert.match(moreToggle, /title="その他の操作"/);
  assert.match(blockAfter(css, '#topbar .icon-btn'), /min-width:\s*44px/);
  assert.match(blockAfter(css, '#topbar .icon-btn'), /min-height:\s*44px/);
  assert.match(blockAfter(css, 'body.narrow-view .mobile-icon-action'), /width:\s*44px/);
  assert.match(blockAfter(css, 'body.narrow-view .mobile-icon-action'), /min-width:\s*44px/);
});

test('theme, preview and panel rendering preserve inline SVG nodes and existing wiring', () => {
  assert.doesNotMatch(indexHtml, /getElementById\('theme-toggle-icon'\)\.textContent/);
  assert.match(indexHtml, /toggle\.querySelector\('\.topbar-action-label'\)\.textContent\s*=/);
  assert.doesNotMatch(indexHtml, /button\.textContent\s*=\s*isPanelVisible/);

  assert.match(indexHtml, /querySelectorAll\('\.glass-theme'\)\.forEach\(button => button\.addEventListener\('click'/);
  assert.match(indexHtml, /getElementById\('more-menu-toggle'\)\.addEventListener\('click'/);
  assert.match(indexHtml, /getElementById\('edit-toggle'\)\.addEventListener\('click'/);
  assert.match(indexHtml, /getElementById\('panel-toggle'\)\.addEventListener\('click'/);
});
