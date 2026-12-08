'use strict';

const fs = require('fs');
const path = require('path');
const build = require('@microsoft/sp-build-web');
const webpack = require('webpack');

build.addSuppression(`Warning - [sass] The local CSS class 'ms-Grid' is not camelCase and will not be type-safe.`);

// ---------------------------------------------------------------------------
// Package version: every production build ("gulp bundle --ship") gets a new solution version
// (last number + 1, e.g. 1.0.0.4 → 1.0.0.5), written to config/package-solution.json before
// webpack runs, so the bundle and the .sppkg made by "gulp package-solution --ship" carry the same
// version. The NSPA Theme customizer uses it as its "apply once" key.
// ---------------------------------------------------------------------------
const SOLUTION_FILE = path.join(__dirname, 'config', 'package-solution.json');
const args = process.argv.slice(2);
const isShip = args.indexOf('--ship') >= 0 || args.indexOf('--production') >= 0;

function bumpSolutionVersion() {
  const json = JSON.parse(fs.readFileSync(SOLUTION_FILE, 'utf8'));
  const parts = String(json.solution.version || '1.0.0.0').split('.').map((n) => parseInt(n, 10) || 0);
  while (parts.length < 4) { parts.push(0); }
  parts[3] += 1;
  const previous = json.solution.version;
  json.solution.version = parts.join('.');
  fs.writeFileSync(SOLUTION_FILE, JSON.stringify(json, null, 2) + '\n', 'utf8');
  build.log(`Solution version ${previous} → ${json.solution.version} (config/package-solution.json)`);
}

if (isShip && args.indexOf('bundle') >= 0) {
  bumpSolutionVersion();
}

const solution = JSON.parse(fs.readFileSync(SOLUTION_FILE, 'utf8')).solution;

build.configureWebpack.mergeConfig({
  additionalConfiguration: (config) => {
    // Chart.js 2.7 (PnP ChartControl) depends on moment.js: keep moment's ~100 locale files out of the bundle.
    // The charts never format dates, so no locale is needed.
    config.plugins.push(new webpack.IgnorePlugin(/^\.\/locale$/, /moment$/));
    // Solution version for the NSPA Theme customizer: the theme is applied once per web and per version.
    config.plugins.push(new webpack.DefinePlugin({ __NSPA_SOLUTION_VERSION__: JSON.stringify(solution.version) }));
    return config;
  }
});

build.initialize(require('gulp'));
