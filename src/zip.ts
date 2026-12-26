/** Reads single files out of a ZIP archive. */
export interface Archive {
  has(name: string): boolean;
  read(name: string): Promise<Uint8Array>;
}

interface Item {
  method: number;
  size: number;
  offset: number;
}

const broken = () => new Error('docxtext: the file is damaged.');

/** Unpacks data, and stops as soon as it gets larger than the limit. */
async function inflate(data: Uint8Array<ArrayBuffer>, limit: () => number): Promise<Uint8Array> {
  const chunks: Uint8Array[] = [];
  let size = 0;
  const reader = new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate-raw')).getReader();
  for (;;) {
    const { done, value } = await reader.read().catch((error: unknown) => {
      throw new Error('docxtext: the file is damaged.', { cause: error });
    });
    if (done) break;
    size += value.length;
    if (size > limit()) {
      await reader.cancel();
      throw tooLarge();
    }
    chunks.push(value);
  }
  const result = new Uint8Array(size);
  let position = 0;
  for (const chunk of chunks) {
    result.set(chunk, position);
    position += chunk.length;
  }
  return result;
}

const tooLarge = () => new Error('docxtext: the unpacked file is larger than maxSize.');

/** Opens an archive. `maxSize` limits the sum of all unpacked bytes. */
export function openZip(bytes: Uint8Array<ArrayBuffer>, maxSize: number): Archive {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  // The list of files is announced at the end, before a comment of up to 65535 bytes.
  let end = bytes.length - 22;
  const lowest = Math.max(0, end - 0xffff);
  while (end >= lowest && view.getUint32(end, true) !== 0x06054b50) end--;
  if (end < lowest) throw broken();

  const items = new Map<string, Item>();
  const decoder = new TextDecoder();
  try {
    const count = view.getUint16(end + 10, true);
    let position = view.getUint32(end + 16, true);
    for (let i = 0; i < count; i++) {
      if (view.getUint32(position, true) !== 0x02014b50) throw broken();
      const nameLength = view.getUint16(position + 28, true);
      const name = decoder.decode(bytes.subarray(position + 46, position + 46 + nameLength));
      items.set(name.replaceAll('\\', '/').toLowerCase(), {
        method: view.getUint16(position + 10, true),
        size: view.getUint32(position + 20, true),
        offset: view.getUint32(position + 42, true),
      });
      position += 46 + nameLength + view.getUint16(position + 30, true) + view.getUint16(position + 32, true);
    }
  } catch {
    throw broken();
  }

  let left = maxSize;
  return {
    has: (name) => items.has(name.toLowerCase()),
    async read(name) {
      const item = items.get(name.toLowerCase());
      if (!item || item.offset + 30 > bytes.length) throw broken();
      const start = item.offset + 30 + view.getUint16(item.offset + 26, true) + view.getUint16(item.offset + 28, true);
      if (start + item.size > bytes.length) throw broken();
      const data = bytes.subarray(start, start + item.size);
      if (item.method !== 0 && item.method !== 8) throw broken();
      const result = item.method === 0 ? data : await inflate(data, () => left);
      left -= result.length;
      if (left < 0) throw tooLarge();
      return result;
    },
  };
}
