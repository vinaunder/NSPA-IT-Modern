/**
 * Copies text with a temporary textarea + execCommand('copy'): the Clipboard API is not
 * available on every browser SharePoint 2019 supports (IE11). Returns false when it fails.
 */
export function copyText(text: string): boolean {
  const textarea: HTMLTextAreaElement = document.createElement('textarea');
  textarea.value = text;
  textarea.setAttribute('readonly', '');
  textarea.style.position = 'absolute';
  textarea.style.left = '-9999px';
  document.body.appendChild(textarea);
  textarea.select();
  let copied: boolean = false;
  try { copied = document.execCommand('copy'); } catch (e) { /* clipboard unavailable */ }
  document.body.removeChild(textarea);
  return copied;
}
