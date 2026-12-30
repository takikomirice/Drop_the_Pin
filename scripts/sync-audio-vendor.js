const esbuild = require('esbuild');
const fs = require('node:fs');
const path = require('node:path');

const vendorStartSentinel = 'AUDIO_VENDOR_BUNDLE_START';
const vendorEndSentinel = 'AUDIO_VENDOR_BUNDLE_END';
const audioVersion = '1.50.8';
const audioVendorEntrySource = [
  "import { canEncodeAudio, BufferTarget, Output, Mp3OutputFormat, AudioBufferSource } from 'mediabunny';",
  "import { registerMp3Encoder } from '@mediabunny/mp3-encoder';",
  'globalThis.Mediabunny = { canEncodeAudio, BufferTarget, Output, Mp3OutputFormat, AudioBufferSource };',
  'globalThis.MediabunnyMp3Encoder = { registerMp3Encoder };'
].join('\n');

function findPackageDirectory(packageName) {
  let directory = path.dirname(require.resolve(packageName));

  while (directory !== path.dirname(directory)) {
    const packageJsonPath = path.join(directory, 'package.json');
    if (fs.existsSync(packageJsonPath)) {
      const pkg = JSON.parse(fs.readFileSync(packageJsonPath, 'utf8'));
      if (pkg.name === packageName) {
        if (pkg.version !== audioVersion || pkg.license !== 'MPL-2.0') {
          throw new Error(`Review audio notices for ${packageName}: unexpected version or license.`);
        }
        return directory;
      }
    }
    directory = path.dirname(directory);
  }

  throw new Error(`Could not find installed package directory for ${packageName}.`);
}

function buildVendorRegion() {
  findPackageDirectory('mediabunny');
  findPackageDirectory('@mediabunny/mp3-encoder');
  // esbuild retains the common upstream copyright and MPL notice at the end.
  const notice = `/*!
MPL-2.0 (https://www.mozilla.org/en-US/MPL/2.0/) — source (src/) and LICENSE:
mediabunny ${audioVersion} https://registry.npmjs.org/mediabunny/-/mediabunny-${audioVersion}.tgz
@mediabunny/mp3-encoder ${audioVersion} https://registry.npmjs.org/@mediabunny/mp3-encoder/-/mp3-encoder-${audioVersion}.tgz
This encoder uses the LAME MP3 Encoder 3.100 (WASM) by the LAME Project.
https://lame.sourceforge.io/ — LGPL: https://lame.sourceforge.io/license.txt
Source: https://sourceforge.net/projects/lame/files/lame/3.100/
For rebuilding, see the encoder's README.md and src/lame-bridge.c.
*/`;
  const result = esbuild.buildSync({
    bundle: true,
    banner: { js: notice },
    legalComments: 'eof',
    stdin: { contents: audioVendorEntrySource, resolveDir: __dirname },
    format: 'iife',
    minify: true,
    platform: 'browser',
    target: 'es2022',
    write: false
  });
  const bundle = result.outputFiles[0].text.replace(/<\/script/gi, '<\\/script').trimEnd();
  return `${vendorStartSentinel}\n<script>\n${bundle}\n</script>\n${vendorEndSentinel}`;
}

function countOccurrences(source, needle) {
  return source.split(needle).length - 1;
}

function locateVendorRegion(indexSource) {
  if (countOccurrences(indexSource, vendorStartSentinel) !== 1
      || countOccurrences(indexSource, vendorEndSentinel) !== 1) {
    throw new Error('index.html must contain exactly one audio vendor marker pair.');
  }
  const startIndex = indexSource.indexOf(vendorStartSentinel);
  const endIndex = indexSource.indexOf(vendorEndSentinel);
  if (endIndex <= startIndex) {
    throw new Error('index.html audio vendor markers are out of order.');
  }
  if (indexSource.slice(0, startIndex).trim()) {
    throw new Error('index.html audio vendor region must be at the raw prefix.');
  }

  const currentRegion = indexSource.slice(
    startIndex + vendorStartSentinel.length,
    endIndex
  );
  const scriptMatch = /^(?:\r\n|\n)<script>(?:\r\n|\n)([\s\S]*?)(?:\r\n|\n)<\/script>(?:\r\n|\n)$/.exec(currentRegion);
  if (!scriptMatch) {
    throw new Error('index.html audio vendor region must use a plain script wrapper.');
  }
  if (!scriptMatch[1].trim()) {
    throw new Error('index.html audio vendor source must be nonempty.');
  }

  const afterEndIndex = endIndex + vendorEndSentinel.length;
  if (!/^(?:\r\n|\n)<!DOCTYPE html>/.test(indexSource.slice(afterEndIndex))) {
    throw new Error('index.html audio vendor region must be adjacent to <!DOCTYPE html>.');
  }
  return { startIndex, afterEndIndex };
}

function audioLicenses() {
  return {
    'vendor/mediabunny-LICENSE.txt': fs.readFileSync(path.join(findPackageDirectory('mediabunny'), 'LICENSE'), 'utf8'),
    'vendor/mediabunny-mp3-encoder-LICENSE.txt': fs.readFileSync(path.join(findPackageDirectory('@mediabunny/mp3-encoder'), 'LICENSE'), 'utf8')
  };
}

module.exports = { buildVendorRegion, locateVendorRegion, audioLicenses };

if (require.main === module) require('./build-app').main();
