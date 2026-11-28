/** Inline pictures live in the document as data URLs; these convert to and from bytes. */

export function bytesToDataUrl(data: Uint8Array, contentType: string): string {
  let binary = '';
  const chunk = 0x8000;
  for (let i = 0; i < data.length; i += chunk) {
    binary += String.fromCharCode(...data.subarray(i, i + chunk));
  }
  return `data:${contentType};base64,${btoa(binary)}`;
}

export function dataUrlToBytes(url: string): { data: Uint8Array; contentType: string } {
  const m = /^data:([^;,]*)(;base64)?,(.*)$/s.exec(url);
  if (!m) return { data: new Uint8Array(), contentType: 'application/octet-stream' };
  const contentType = m[1] || 'application/octet-stream';
  if (!m[2]) return { data: new TextEncoder().encode(decodeURIComponent(m[3]!)), contentType };
  const binary = atob(m[3]!);
  const data = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) data[i] = binary.charCodeAt(i);
  return { data, contentType };
}
