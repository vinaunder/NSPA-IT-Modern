'use strict';
/** Webpack loader: exports a binary file (e.g. the brand logo) as a base64 string, for upload to SharePoint. */
module.exports = function (content) {
  this.cacheable && this.cacheable();
  return 'module.exports = ' + JSON.stringify(content.toString('base64')) + ';';
};
module.exports.raw = true;
