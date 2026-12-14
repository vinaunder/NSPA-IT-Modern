/** Image types accepted for uploads (what browsers and SharePoint show as images). */
export const IMAGE_TYPES: string[] = ['image/jpeg', 'image/png', 'image/gif'];

/** Largest file accepted before resizing. */
export const MAX_IMAGE_BYTES: number = 10 * 1024 * 1024;

export interface IPreparedImage {
  blob: Blob;
  /** "jpg", "png" or "gif". */
  extension: string;
}

function extensionOf(type: string): string {
  return type === 'image/png' ? 'png' : type === 'image/gif' ? 'gif' : 'jpg';
}

/** data:image/jpeg;base64,… → Blob (canvas.toBlob is missing on IE11). */
function dataUrlToBlob(dataUrl: string): Blob {
  const parts: string[] = dataUrl.split(',');
  const type: string = parts[0].replace(/^data:([^;]+).*$/, '$1');
  const bytes: string = window.atob(parts[1]);
  const buffer: Uint8Array = new Uint8Array(bytes.length);
  for (let i: number = 0; i < bytes.length; i++) { buffer[i] = bytes.charCodeAt(i); }
  return new Blob([buffer], { type });
}

/**
 * Scales a photo down so its longest side is at most `maxSide` px (JPEG, 90 %), keeping it small for
 * the page. Smaller images and GIFs are kept as they are. Rejects files that are not images.
 */
export function prepareImage(file: File, maxSide: number): Promise<IPreparedImage> {
  if (IMAGE_TYPES.indexOf(file.type) < 0) { return Promise.reject(new Error('type')); }
  if (file.size > MAX_IMAGE_BYTES) { return Promise.reject(new Error('size')); }
  const original: IPreparedImage = { blob: file, extension: extensionOf(file.type) };
  if (file.type === 'image/gif') { return Promise.resolve(original); }

  return new Promise<IPreparedImage>((resolve: (image: IPreparedImage) => void, reject: (e: Error) => void) => {
    const reader: FileReader = new FileReader();
    reader.onerror = () => reject(new Error('read'));
    reader.onload = () => {
      const img: HTMLImageElement = new Image();
      img.onerror = () => reject(new Error('type'));
      img.onload = () => {
        const scale: number = Math.min(1, maxSide / Math.max(img.width, img.height));
        if (scale >= 1) { resolve(original); return; }
        const canvas: HTMLCanvasElement = document.createElement('canvas');
        canvas.width = Math.round(img.width * scale);
        canvas.height = Math.round(img.height * scale);
        const ctx: CanvasRenderingContext2D = canvas.getContext('2d');
        // White under transparent PNG areas, which JPEG cannot keep
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
        resolve({ blob: dataUrlToBlob(canvas.toDataURL('image/jpeg', 0.9)), extension: 'jpg' });
      };
      img.src = reader.result as string;
    };
    reader.readAsDataURL(file);
  });
}
