// Read a bounded, single-volume, non-ZIP64 OPC package in memory.
// Original payloads are preserved, repacked without compression for portability.
const FolioTwin = (() => {
  const decoder = new TextDecoder("utf-8", { fatal: true }),
    encoder = new TextEncoder();
  const MAX = 40 * 1024 * 1024;
  const crcTable = Uint32Array.from({ length: 256 }, (_, n) => {
    for (let i = 0; i < 8; i++) n = (n >>> 1) ^ (n & 1 ? 0xedb88320 : 0);
    return n >>> 0;
  });
  function crc(data) {
    let n = 0xffffffff;
    for (const b of data) n = (n >>> 8) ^ crcTable[(n ^ b) & 255];
    return (n ^ 0xffffffff) >>> 0;
  }
  function safeName(name) {
    if (!name || name.startsWith("/") || /[:\\\0]/.test(name) || name.split("/").includes(".."))
      throw Error("Invalid package path / 文件目录不规范");
    if (/vbaproject|activex|\/embeddings\/|_xmlsignatures|\.bin$/i.test(name))
      throw Error("Unsupported embedded objects, signatures or macros / 不支持嵌入对象、签名或宏");
  }
  async function extract(payload, size) {
    const stream = new Blob([payload])
      .stream()
      .pipeThrough(new DecompressionStream("deflate-raw"))
      .getReader();
    const result = new Uint8Array(size);
    let offset = 0;
    while (true) {
      const { value, done } = await stream.read();
      if (done) break;
      if (offset + value.length > size) {
        await stream.cancel();
        throw Error("Invalid compressed length");
      }
      result.set(value, offset);
      offset += value.length;
    }
    if (offset !== size) throw Error("Truncated package / 文件不完整");
    return result;
  }
  async function unpack(data) {
    const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
    const u16 = (index) => view.getUint16(index, true),
      u32 = (index) => view.getUint32(index, true);
    const bad = () => {
      throw Error("Use an intact, unencrypted .docx / 请使用完整、未加密的 .docx");
    };
    if (data.byteLength < 22 || data.byteLength > 18 * 1024 * 1024) bad();
    let end = data.length - 22;
    while (end >= 0 && end >= data.length - 65557 && u32(end) !== 0x06054b50) end--;
    if (end < 0 || u32(end) !== 0x06054b50 || u16(end + 4) || u16(end + 6)) bad();
    let pos = u32(end + 16),
      count = u16(end + 10),
      sum = 0;
    if (count > 800 || u16(end + 8) !== count || pos + u32(end + 12) !== end) bad();
    const files = new Map();
    for (let j = 0; j < count; j++) {
      if (pos + 46 > end || u32(pos) !== 0x02014b50 || u16(pos + 8) & 1) bad();
      const method = u16(pos + 10),
        crc32 = u32(pos + 16),
        packed = u32(pos + 20),
        size = u32(pos + 24);
      const len = u16(pos + 28),
        local = u32(pos + 42);
      if (local + 30 > end || u32(local) !== 0x04034b50 || u16(local + 8) !== method) bad();
      const name = decoder.decode(data.subarray(pos + 46, pos + 46 + len));
      safeName(name);
      if (files.has(name) || ![0, 8].includes(method)) bad();
      const start = local + 30 + u16(local + 26) + u16(local + 28);
      sum += size;
      if (sum > MAX || start + packed > end || (name === "word/document.xml" && size > 5 * 1024 * 1024))
        throw Error("Document too large / 文档内容过大");
      const raw = data.subarray(start, start + packed);
      const content = method === 0 ? raw : await extract(raw, size);
      if (size !== content.length || crc(content) !== crc32) bad();
      files.set(name, content);
      pos += 46 + len + u16(pos + 30) + u16(pos + 32);
    }
    if (!files.has("word/document.xml") || !files.has("[Content_Types].xml") || pos !== end) bad();
    for (const [name, content] of files) {
      if (
        (name.endsWith(".xml") || name.endsWith(".rels")) &&
        /<!DOCTYPE|<!ENTITY|macroEnabled|oleObject|<w:altChunk/i.test(decoder.decode(content))
      )
        throw Error("Unsupported active content / 含不支持的活动内容");
    }
    return files;
  }
  function pack(files) {
    const parts = [],
      directory = [];
    let offset = 0,
      centralSize = 0;
    for (const [path, raw] of files) {
      safeName(path);
      const name = encoder.encode(path),
        data = typeof raw === "string" ? encoder.encode(raw) : raw;
      const check = crc(data);
      for (const central of [false, true]) {
        const entry = new Uint8Array(central ? 46 : 30),
          v = new DataView(entry.buffer);
        const w = (k, n) => v.setUint16(k, n, true),
          d = (k, n) => v.setUint32(k, n, true);
        const shift = central ? 2 : 0;
        d(0, central ? 0x02014b50 : 0x04034b50);
        if (central) w(4, 20);
        w(4 + shift, 20);
        w(6 + shift, 0x800);
        w(12 + shift, 0x5821);
        d(14 + shift, check);
        d(18 + shift, data.length);
        d(22 + shift, data.length);
        w(26 + shift, name.length);
        if (central) {
          d(42, offset);
          directory.push(entry, name);
          centralSize += 46 + name.length;
        } else parts.push(entry, name, data);
      }
      offset += 30 + name.length + data.length;
    }
    const end = new Uint8Array(22),
      v = new DataView(end.buffer);
    v.setUint32(0, 0x06054b50, true);
    v.setUint16(8, files.size, true);
    v.setUint16(10, files.size, true);
    v.setUint32(12, centralSize, true);
    v.setUint32(16, offset, true);
    return new Blob([...parts, ...directory, end], {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
  }
  function tokens(value) {
    const s = value.normalize("NFKC").replace(/(\d),(?=\d{3}(?!\d))/g, "$1");
    const tags = s.match(/\{\{?[\w.-]+\}?\}|%(?:\d+\$)?[sdf]/g) || [];
    const rest = s.replace(/\{\{?[\w.-]+\}?\}|%(?:\d+\$)?[sdf]/g, " ");
    const specs =
      rest.match(
        /[+\-−]?\d+(?:\.\d+)?(?:\s*(?:mm|cm|kg|kPa|MPa|km|ms|min|°C|m2|m3|m|%|毫米|厘米|千克|分钟|米)(?![a-zA-Z]))?/g,
      ) || [];
    const numeric = specs
      .map((x) =>
        x
          .replace(/\s+/g, "")
          .replace("−", "-")
          .replace("毫米", "mm")
          .replace("厘米", "cm")
          .replace("千克", "kg")
          .replace("分钟", "min")
          .replace("米", "m"),
      )
      .sort();
    return { numeric, tags: tags.sort() };
  }
  function differences(a, b) {
    const x = tokens(a),
      y = tokens(b);
    return ["numeric", "tags"]
      .filter((k) => JSON.stringify(x[k]) !== JSON.stringify(y[k]))
      .map((k) => ({ kind: k, a: x[k], b: y[k] }));
  }
  return { pack, unpack, crc, safeName, tokens, differences };
})();
if (typeof module !== "undefined") module.exports = FolioTwin;
