// Universal download & environment helpers supporting PC browsers, Mobile Chrome/Safari, and WebIntoApp APK (Android WebView)

export function isMobileDevice(): boolean {
  if (typeof navigator === 'undefined') return false;
  return /Android|iPhone|iPad|iPod|Mobile/i.test(navigator.userAgent);
}

export function isAndroidWebView(): boolean {
  if (typeof navigator === 'undefined') return false;
  const ua = navigator.userAgent;
  return /Android/i.test(ua) && (/; wv\)/i.test(ua) || /Version\/\d+\.\d+/i.test(ua) || /WebIntoApp/i.test(ua));
}

export function isInIframe(): boolean {
  if (typeof window === 'undefined') return false;
  try {
    return window.self !== window.top;
  } catch {
    return true;
  }
}

export function uint8ArrayToBase64(bytes: Uint8Array): string {
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const chunk = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode(...chunk);
  }
  return btoa(binary);
}

export function triggerHttpDownload(url: string, filename: string): void {
  const link = document.createElement('a');
  link.href = url;
  link.download = filename;
  link.style.display = 'none';
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
}

function triggerBlobFallback(bytes: Uint8Array, filename: string, mimeType: string): void {
  const blob = new Blob([bytes.slice().buffer], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = filename;
  link.style.display = 'none';
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  window.setTimeout(() => URL.revokeObjectURL(url), 5000);
}

/**
 * Uploads binary payload briefly to Express (/api/export/stage) and triggers a real HTTP download.
 * This ensures downloads work inside WebIntoApp Android APK (WebView DownloadManager rejects blob: and data: URLs)
 * as well as PC and mobile browsers, with automatic Blob fallback if offline.
 */
export async function downloadBytesUniversal(
  bytes: Uint8Array,
  filename: string,
  mimeType: string
): Promise<'http' | 'blob'> {
  try {
    const base64 = uint8ArrayToBase64(bytes);
    const res = await fetch('/api/export/stage', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ filename, mimeType, base64 }),
    });
    if (res.ok) {
      const data = (await res.json()) as { url?: string };
      if (data.url) {
        triggerHttpDownload(data.url, filename);
        return 'http';
      }
    }
  } catch {
    // Offline or stage failed; fall back to Blob URL
  }

  triggerBlobFallback(bytes, filename, mimeType);
  return 'blob';
}

export function downloadCanvasUniversal(
  canvas: HTMLCanvasElement,
  baseFilename: string,
  format: 'png' | 'jpg'
): void {
  const mime = format === 'jpg' ? 'image/jpeg' : 'image/png';
  const filename = `${baseFilename}.${format}`;

  if (canvas.toBlob) {
    canvas.toBlob(
      async (blob) => {
        if (!blob) return;
        const buf = await blob.arrayBuffer();
        await downloadBytesUniversal(new Uint8Array(buf), filename, mime);
      },
      mime,
      0.98
    );
    return;
  }

  const dataUrl = canvas.toDataURL(mime, 0.98);
  const link = document.createElement('a');
  link.download = filename;
  link.href = dataUrl;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
}
