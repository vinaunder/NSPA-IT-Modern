'use strict';
/**
 * Webpack loader: exports a file's text as a string. Used inline ("!!…/text-loader!file") so the
 * project's own loaders (themed CSS, etc.) are skipped, e.g. for the classic master page files that
 * the NSPA Theme customizer uploads to SharePoint.
 */
module.exports = function (source) {
  this.cacheable && this.cacheable();
  return 'module.exports = ' + JSON.stringify(String(source).replace(/^﻿/, '')) + ';';
};
