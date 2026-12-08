'use strict';
/**
 * Webpack loader: exports a file's text as a string. Used inline ("!!…/text-loader!file") so the project's
 * own loaders are skipped, e.g. for nspa-modern.css, which the NSPA Theme customizer injects as is.
 */
module.exports = function (source) {
  this.cacheable && this.cacheable();
  return 'module.exports = ' + JSON.stringify(String(source).replace(/^﻿/, '')) + ';';
};
