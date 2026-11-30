import fs from "node:fs/promises";
import path from "node:path";
import { randomUUID } from "node:crypto";
import { unzipSync } from "fflate";
export type RecordMeta = {
  id: string;
  name: string;
  revision: string;
  updatedAt: string;
  remoteSha?: string;
  dirty: boolean;
  kind: "document" | "template" | "module";
  project?: unknown;
};
const safe = (id: string) => {
  if (!/^[a-zA-Z0-9_-]{1,100}$/.test(id))
    throw new Error("Недопустимый идентификатор");
  return id;
};
export function docxBytes(base64: string): Buffer {
  if (
    typeof base64 !== "string" ||
    base64.length > 80 * 1024 * 1024 ||
    !/^[A-Za-z0-9+/]*={0,2}$/.test(base64)
  )
    throw new Error("Некорректный DOCX");
  const bytes = Buffer.from(base64, "base64");
  if (bytes.length < 4 || bytes.readUInt32LE(0) !== 0x04034b50)
    throw new Error("Ожидается ZIP/DOCX");
  let total = 0,
    count = 0;
  const zip = unzipSync(bytes, {
    filter: (entry) => {
      total += entry.originalSize;
      count++;
      if (total > 128 * 1024 * 1024 || count > 10000)
        throw new Error("DOCX превышает лимит распаковки");
      return ["[Content_Types].xml", "word/document.xml"].includes(entry.name);
    },
  });
  if (
    !zip["[Content_Types].xml"] ||
    !zip["word/document.xml"] ||
    !Buffer.from(zip["word/document.xml"])
      .toString("utf8")
      .includes("http://schemas.openxmlformats.org/wordprocessingml/2006/main")
  )
    throw new Error("Повреждённый DOCX или другой формат ZIP");
  return bytes;
}
export class WordLibrary {
  private queue: Promise<unknown> = Promise.resolve();
  constructor(readonly root: string) {}
  serial<T>(fn: () => Promise<T>): Promise<T> {
    const result = this.queue.then(fn);
    this.queue = result.catch(() => undefined);
    return result;
  }
  async list(): Promise<RecordMeta[]> {
    await fs.mkdir(this.root, { recursive: true });
    const rows: RecordMeta[] = [];
    for (const entry of await fs.readdir(this.root, { withFileTypes: true })) {
      if (!entry.isDirectory() || !/^[a-zA-Z0-9_-]{1,100}$/.test(entry.name))
        continue;
      rows.push(await this.meta(entry.name)); // report corruption; never silently treat it as an empty library
    }
    return rows;
  }
  async meta(id: string): Promise<RecordMeta> {
    const dir = path.join(this.root, safe(id));
    const revision = safe(
      (await fs.readFile(path.join(dir, "HEAD"), "utf8")).trim(),
    );
    return JSON.parse(
      await fs.readFile(path.join(dir, revision, "meta.json"), "utf8"),
    );
  }
  async load(id: string) {
    const meta = await this.meta(id);
    return {
      ...meta,
      base64: (
        await fs.readFile(
          path.join(this.root, safe(id), safe(meta.revision), "document.docx"),
        )
      ).toString("base64"),
    };
  }
  async save(input: {
    id: string;
    name: string;
    base64: string;
    expectedRevision?: string;
    kind?: RecordMeta["kind"];
    project?: unknown;
    remoteSha?: string;
    clean?: boolean;
  }) {
    return this.serial(async () => {
      if (
        typeof input.name !== "string" ||
        !input.name.trim() ||
        input.name.length > 500 ||
        (input.kind && !["document", "template", "module"].includes(input.kind))
      )
        throw new Error("Некорректные метаданные");
      const dir = path.join(this.root, safe(input.id));
      let current: RecordMeta | undefined;
      try {
        current = await this.meta(input.id);
      } catch (e) {
        if ((e as NodeJS.ErrnoException).code !== "ENOENT") throw e;
      }
      if (current?.revision !== input.expectedRevision)
        throw new Error(
          "Конфликт локальной редакции. Обновите библиотеку; изменения не перезаписаны.",
        );
      const bytes = docxBytes(input.base64),
        revision = randomUUID();
      const meta: RecordMeta = {
        id: input.id,
        name: input.name,
        revision,
        updatedAt: new Date().toISOString(),
        kind: input.kind ?? current?.kind ?? "document",
        project: input.project ?? current?.project,
        remoteSha: input.remoteSha ?? current?.remoteSha,
        dirty: !input.clean,
      };
      const revDir = path.join(dir, revision);
      await fs.mkdir(revDir, { recursive: true, mode: 0o700 });
      await fs.writeFile(path.join(revDir, "document.docx"), bytes, {
        mode: 0o600,
        flag: "wx",
      });
      await fs.writeFile(path.join(revDir, "meta.json"), JSON.stringify(meta), {
        mode: 0o600,
        flag: "wx",
      });
      const temp = path.join(dir, `HEAD-${revision}`);
      await fs.writeFile(temp, revision, { mode: 0o600 });
      await fs.rename(temp, path.join(dir, "HEAD"));
      return meta;
    });
  }
  async revisions(id: string) {
    const dir = path.join(this.root, safe(id));
    return (await fs.readdir(dir, { withFileTypes: true }))
      .filter((e) => e.isDirectory())
      .map((e) => e.name);
  }
  async restore(id: string, revision: string, expectedRevision: string) {
    const bytes = await fs.readFile(
      path.join(this.root, safe(id), safe(revision), "document.docx"),
    );
    const meta = JSON.parse(
      await fs.readFile(
        path.join(this.root, safe(id), safe(revision), "meta.json"),
        "utf8",
      ),
    ) as RecordMeta;
    return this.save({
      ...meta,
      base64: bytes.toString("base64"),
      expectedRevision,
      clean: false,
      remoteSha: (await this.meta(id)).remoteSha,
    });
  }
}
