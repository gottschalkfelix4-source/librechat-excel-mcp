import { createHash, randomUUID } from "node:crypto";
import { constants } from "node:fs";
import { access, lstat, mkdir, open, readdir, rename, unlink } from "node:fs/promises";
import { join, resolve } from "node:path";
import ExcelJS from "exceljs";
import { addSheet, checkSize, describe, page } from "./excel.js";
import { type Input, UserError } from "./schema.js";

const digest = (data: string | Buffer) => createHash("sha256").update(data).digest("hex");
const pattern =
  /^([a-f0-9]{8}-[a-f0-9]{4}-4[a-f0-9]{3}-[89ab][a-f0-9]{3}-[a-f0-9]{12})--([^/\\\x00-\x1F]+)\.xlsx$/;
type FileRef = { workbookId: string; name: string; path: string };
const limit = 16 * 1024 * 1024;

// Serialize ExcelJS operations for this single-instance volume. Bound the queue
// to keep the memory cost of parsing and rewriting large archives predictable.
let tail = Promise.resolve();
let pending = 0;
export async function exclusive<T>(job: () => Promise<T>, signal?: AbortSignal): Promise<T> {
  if (pending >= 12) throw new UserError("Server ausgelastet. Bitte erneut versuchen.");
  pending++;
  const task = tail.then(() => {
    signal?.throwIfAborted();
    return job();
  });
  tail = task.then(
    () => {},
    () => {},
  );
  try {
    return await task;
  } finally {
    pending--;
  }
}

export async function prepare(dir: string) {
  await mkdir(dir, { recursive: true, mode: 0o700 });
  if (!(await lstat(dir)).isDirectory()) throw new Error("DATA_DIR ist kein reguläres Verzeichnis.");
  await access(dir, constants.W_OK | constants.R_OK);
}

// One read cache. Every lookup first verifies the revision against the actual file.
let cache: { path: string; revision: string; book: ExcelJS.Workbook } | undefined;

export class Store {
  readonly dir: string;
  constructor(root: string, user?: string) {
    this.dir = user ? join(resolve(root), digest(user)) : resolve(root);
  }

  private async files() {
    await prepare(this.dir);
    const files: FileRef[] = [];
    for (const entry of await readdir(this.dir, { withFileTypes: true })) {
      const match = pattern.exec(entry.name);
      if (entry.isFile() && match)
        files.push({ workbookId: match[1], name: match[2], path: join(this.dir, entry.name) });
    }
    return files;
  }

  async list({ offset, limit }: Input<"list_workbooks">) {
    const files = (await this.files()).sort(
      (a, b) => a.name.localeCompare(b.name) || a.workbookId.localeCompare(b.workbookId),
    );
    return {
      total: files.length,
      workbooks: files.slice(offset, offset + limit).map(({ workbookId, name }) => ({ workbookId, name })),
    };
  }

  async bytes(id: string, expected?: string) {
    const file = (await this.files()).find((f) => f.workbookId === id);
    if (!file) throw new UserError("Arbeitsmappe nicht gefunden.");
    const fd = await open(file.path, constants.O_RDONLY | (constants.O_NOFOLLOW || 0));
    try {
      const stat = await fd.stat();
      if (!stat.isFile() || stat.size > limit) throw new UserError("Ungültige oder zu große Arbeitsmappe.");
      const bytes = await fd.readFile();
      const revision = digest(bytes);
      if (expected && revision !== expected)
        throw new UserError(
          "Versionskonflikt. Die Datei wurde inzwischen geändert. Eigene Eingaben sichern und neu laden.",
        );
      return { file, bytes, revision };
    } finally {
      await fd.close();
    }
  }

  private async load(id: string, expected?: string) {
    const { file, bytes, revision } = await this.bytes(id, expected);
    if (cache?.path !== file.path || cache.revision !== revision) {
      cache = undefined;
      const book = new ExcelJS.Workbook();
      await book.xlsx.load(Uint8Array.from(bytes).buffer);
      cache = { path: file.path, revision, book };
    }
    return { file, revision, book: cache.book };
  }

  async read(input: Input<"read_sheet">) {
    const { file, revision, book } = await this.load(input.workbookId);
    return page(book, describe(book, file.workbookId, file.name, revision), input);
  }

  private async persist(file: FileRef, book: ExcelJS.Workbook, signal?: AbortSignal) {
    checkSize(book);
    book.calcProperties.fullCalcOnLoad = true;
    book.modified = new Date();
    const data = Buffer.from(await book.xlsx.writeBuffer());
    if (data.length > limit) throw new UserError("Die Arbeitsmappe überschreitet 16 MiB.");
    const tmp = join(this.dir, "." + randomUUID() + ".tmp");
    const fd = await open(tmp, "wx", 0o600);
    try {
      try {
        await fd.writeFile(data);
        await fd.sync();
      } finally {
        await fd.close();
      }
      signal?.throwIfAborted();
      await rename(tmp, file.path);
    } catch (error) {
      await unlink(tmp).catch(() => {});
      throw error;
    }
    return describe(book, file.workbookId, file.name, digest(data));
  }

  async create(input: Input<"create_workbook">, signal?: AbortSignal) {
    await prepare(this.dir);
    const workbookId = randomUUID();
    const name = input.name.replace(/\.xlsx$/i, "").trim();
    if (!name || Buffer.byteLength(name) > 200)
      throw new UserError("Bitte einen kürzeren, gültigen Dateinamen wählen.");
    const book = new ExcelJS.Workbook();
    book.title = name;
    book.creator = "Excel MCP";
    for (const spec of input.sheets ?? [{ name: "Tabelle1" }]) addSheet(book, spec);
    return this.persist(
      { workbookId, name, path: join(this.dir, workbookId + "--" + name + ".xlsx") },
      book,
      signal,
    );
  }

  async edit(
    input: { workbookId: string; revision?: string },
    change: (book: ExcelJS.Workbook) => void,
    signal?: AbortSignal,
  ) {
    const { file, book } = await this.load(input.workbookId, input.revision);
    // Drop before mutation so a failed update can never leak through a subsequent read.
    cache = undefined;
    change(book);
    return this.persist(file, book, signal);
  }
}
