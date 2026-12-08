'use strict';

const build = require('@microsoft/sp-build-web');
const webpack = require('webpack');

build.addSuppression(`Warning - [sass] The local CSS class 'ms-Grid' is not camelCase and will not be type-safe.`);

// Chart.js 2.7 (PnP ChartControl) depends on moment.js: keep moment's ~100 locale files out of the bundle.
// The charts never format dates, so no locale is needed.
build.configureWebpack.mergeConfig({
  additionalConfiguration: (config) => {
    config.plugins.push(new webpack.IgnorePlugin(/^\.\/locale$/, /moment$/));
    return config;
  }
});

build.initialize(require('gulp'));
