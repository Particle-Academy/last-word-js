/**
 * This package stores each distinct picture once. The shared hashes, and the engine output the
 * suite compares with, hold one media part per drawing. `perDrawing()` writes a package's
 * media out that way, so everything else can still be compared to the byte: the k-th picture
 * drawn is `image{k}`, with its own copy of the bytes. A package that shows no picture twice
 * comes back as it was.
 */
export function perDrawing<T extends Uint8Array | string>(parts: Record<string, T>): Record<string, T> {
  const text = (part: T): string => (typeof part === "string" ? part : Buffer.from(part).toString("latin1"));
  const as = (part: T, value: string): T => (typeof part === "string" ? value : new Uint8Array(Buffer.from(value, "latin1"))) as T;

  const drawn: { id: number; rels: string; rid: string }[] = [];
  for (const [name, part] of Object.entries(parts)) {
    if (!/^word\/[^/]+\.xml$/.test(name)) continue;
    const rels = name.replace("word/", "word/_rels/") + ".rels";
    for (const m of text(part).matchAll(/<pic:cNvPr id="(\d+)"(?:(?!<pic:cNvPr ).)*?<a:blip r:embed="(rId\d+)"/gs)) drawn.push({ id: Number(m[1]), rels, rid: m[2]! });
  }
  const out = { ...parts };
  const media: Record<string, T> = {};
  drawn.sort((a, b) => a.id - b.id).forEach(({ rels, rid }, k) => {
    const own = new RegExp(`(<Relationship Id="${rid}" [^>]*Target="media/)(image\\d+)(\\.\\w+)"`);
    const [, , stored, ext] = own.exec(text(out[rels]!))!;
    out[rels] = as(out[rels]!, text(out[rels]!).replace(own, `$1image${k + 1}$3"`));
    media[`word/media/image${k + 1}${ext}`] = parts[`word/media/${stored}${ext}`]!;
  });

  const all: Record<string, T> = {};
  for (const [name, part] of Object.entries(out)) {
    if (/^word\/media\/image\d+\./.test(name)) Object.assign(all, media);
    else all[name] = part;
  }
  return all;
}
