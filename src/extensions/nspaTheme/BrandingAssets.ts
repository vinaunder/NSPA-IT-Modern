/**
 * Brand file the NSPA Theme customizer uploads next to the composed look (_catalogs/theme/15) and sets as
 * the site logo. The source stays in src/assets/brand; the inline loader (tools/webpack) embeds it as base64.
 */

/* tslint:disable:no-require-imports */
const LOGO_BASE64: string = require('!!../../../tools/webpack/base64-loader!../../assets/brand/nspa-logo.png');
/* tslint:enable:no-require-imports */

export const LOGO_FILE: string = 'nspa-logo.png';

/** The logo as a PNG Blob (base64 → bytes; IE11 has atob and Uint8Array). */
export function logoBlob(): Blob {
  const binary: string = atob(LOGO_BASE64);
  const bytes: Uint8Array = new Uint8Array(binary.length);
  for (let i: number = 0; i < binary.length; i++) { bytes[i] = binary.charCodeAt(i); }
  return new Blob([bytes], { type: 'image/png' });
}
