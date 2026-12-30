const fs = require('node:fs');
const path = require('node:path');
const esbuild = require('esbuild');

function markerClusterLicense() {
  return fs.readFileSync(require.resolve('leaflet.markercluster/MIT-LICENCE.txt'), 'utf8');
}

function buildMapRegion() {
  const pkg = JSON.parse(fs.readFileSync(require.resolve('leaflet.markercluster/package.json'), 'utf8'));
  if (pkg.version !== '1.5.3' || pkg.license !== 'MIT') {
    throw new Error('Review leaflet.markercluster notice: unexpected version or license.');
  }
  // Keep the package text inside the comment, including in a GAS HTML template.
  const license = markerClusterLicense().trimEnd().replaceAll('*/', '*\\/').replaceAll('<', '\\x3c');
  const notice = `/*! leaflet.markercluster ${pkg.version} (MIT)
Source: https://registry.npmjs.org/leaflet.markercluster/-/leaflet.markercluster-${pkg.version}.tgz

${license}
*/`;
  const built = esbuild.buildSync({
    entryPoints: [path.resolve(__dirname, '../src/map-experience.js')],
    bundle: true,
    format: 'iife',
    globalName: 'DtpMapExperience',
    minify: true,
    target: 'es2020',
    write: false
  }).outputFiles[0].text;
  const plugin = fs.readFileSync(require.resolve('leaflet.markercluster/dist/leaflet.markercluster.js'), 'utf8');
  const script = (plugin + '\n' + built).replace(/<\/script/gi, '<\\/script');
  return [
    '<!-- MAP_EXPERIENCE_START -->',
    '<script>', notice, script, '</script>', '<!-- MAP_EXPERIENCE_END -->'
  ].join('\n').replaceAll('\r\n', '\n');
}

function mapLicenses() {
  return {
    'vendor/leaflet.markercluster-LICENSE.txt': markerClusterLicense()
  };
}

module.exports = { buildMapRegion, mapLicenses };

if (require.main === module) require('./build-app').main();
