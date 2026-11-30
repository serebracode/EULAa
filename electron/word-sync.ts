import { WordLibrary } from "./word-library";
export type SyncConfig = {
  enabled: boolean;
  owner: string;
  repo: string;
  branch: string;
};
export class GitHubSync {
  private running = false;
  constructor(
    private library: WordLibrary,
    private token: () => Promise<string>,
    private request: typeof fetch = fetch,
  ) {}
  async resolve(
    config: SyncConfig,
    id: string,
    expectedRevision: string,
    choice: "local" | "remote",
  ) {
    if (!config.enabled || !["local", "remote"].includes(choice))
      throw new Error("Сначала включите синхронизацию и выберите редакцию");
    if (
      !/^[\w.-]+$/.test(config.owner) ||
      !/^[\w.-]+$/.test(config.repo) ||
      ["main", "master"].includes(config.branch)
    )
      throw new Error("Некорректная ветка данных");
    const token = await this.token();
    if (!token) throw new Error("Нет GitHub-токена");
    const headers = {
      Authorization: `Bearer ${token}`,
      Accept: "application/vnd.github+json",
    };
    const get = async (url: string) => {
      const response = await this.request(url, {
        headers,
        redirect: "error",
        signal: AbortSignal.timeout(30000),
      });
      if (!response.ok) throw new Error(`GitHub: ${response.status}`);
      return response.json();
    };
    const base = `https://api.github.com/repos/${config.owner}/${config.repo}`;
    if (!((await get(base)) as { private: boolean }).private)
      throw new Error("Только приватный репозиторий");
    const local = await this.library.load(id);
    if (local.revision !== expectedRevision)
      throw new Error("Локальная редакция уже изменилась");
    const remote = (await get(
      `${base}/contents/library/${encodeURIComponent(id)}.docx?ref=${encodeURIComponent(config.branch)}`,
    )) as { sha: string };
    const blob = (await get(
      `${base}/git/blobs/${encodeURIComponent(remote.sha)}`,
    )) as { content: string; encoding: string };
    if (blob.encoding !== "base64")
      throw new Error("Некорректный формат GitHub");
    const base64 = blob.content.replace(/\s/g, "");
    // Save a separate copy of the other side before changing the common ancestor.
    const { randomUUID } = await import("node:crypto");
    await this.library.save({
      id: randomUUID(),
      name: `${local.name} — ${choice === "local" ? "GitHub" : "локальная"} конфликтная копия`,
      base64: choice === "local" ? base64 : local.base64,
    });
    return this.library.save({
      ...local,
      base64: choice === "local" ? local.base64 : base64,
      expectedRevision,
      remoteSha: remote.sha,
      clean: choice === "remote",
    });
  }
  async run(config: SyncConfig) {
    if (!config.enabled) return [{ status: "disabled" }];
    if (this.running) return [{ status: "busy" }];
    if (
      !/^[\w.-]+$/.test(config.owner) ||
      !/^[\w.-]+$/.test(config.repo) ||
      !config.branch ||
      config.branch === "main" ||
      config.branch === "master"
    )
      throw new Error("Выберите отдельную ветку данных, не main/master");
    this.running = true;
    try {
      const token = await this.token();
      if (!token) throw new Error("Добавьте GitHub-токен в Keychain");
      const headers = {
        Authorization: `Bearer ${token}`,
        Accept: "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
      };
      const base = `https://api.github.com/repos/${config.owner}/${config.repo}`;
      const call = (url: string, init?: RequestInit) =>
        this.request(url, {
          ...init,
          headers: { ...headers, ...init?.headers },
          redirect: "error",
          signal: AbortSignal.timeout(30000),
        });
      const repo = await call(base);
      if (!repo.ok || !((await repo.json()) as { private: boolean }).private)
        throw new Error(
          "Синхронизация разрешена только в доступный приватный репозиторий",
        );
      const results: { id: string; status: string }[] = [];
      for (const meta of await this.library.list()) {
        if (!meta.dirty) continue;
        const local = await this.library.load(meta.id);
        const url = `${base}/contents/library/${encodeURIComponent(meta.id)}.docx`;
        const remote = await call(
          `${url}?ref=${encodeURIComponent(config.branch)}`,
        );
        if (remote.status !== 404 && !remote.ok)
          throw new Error(`GitHub: ${remote.status}`);
        const sha = remote.ok
          ? ((await remote.json()) as { sha: string }).sha
          : undefined;
        if (sha !== meta.remoteSha) {
          results.push({ id: meta.id, status: "conflict" });
          continue;
        }
        const response = await call(url, {
          method: "PUT",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            message: `Save ${meta.id}`,
            content: local.base64,
            branch: config.branch,
            ...(sha ? { sha } : {}),
          }),
        });
        if (response.status === 409 || response.status === 422) {
          results.push({ id: meta.id, status: "conflict" });
          continue;
        }
        if (!response.ok) throw new Error(`GitHub: ${response.status}`);
        const newSha = ((await response.json()) as { content: { sha: string } })
          .content.sha;
        try {
          await this.library.save({
            ...local,
            expectedRevision: meta.revision,
            remoteSha: newSha,
            clean: true,
          });
        } catch {
          results.push({ id: meta.id, status: "local-changed-during-sync" });
          continue;
        }
        results.push({ id: meta.id, status: "synced" });
      }
      // Pull remote additions and clean updates. Dirty local records always win locally.
      const listing = await call(
        `${base}/contents/library?ref=${encodeURIComponent(config.branch)}`,
      );
      if (listing.status !== 404 && !listing.ok)
        throw new Error(`GitHub: ${listing.status}`);
      if (listing.ok) {
        const files = (await listing.json()) as {
          name: string;
          sha: string;
          type: string;
        }[];
        if (!Array.isArray(files))
          throw new Error("Некорректный каталог GitHub");
        for (const file of files) {
          if (
            file.type !== "file" ||
            !/^[a-zA-Z0-9_-]{1,100}\.docx$/.test(file.name)
          )
            continue;
          const id = file.name.slice(0, -5);
          let local;
          try {
            local = await this.library.load(id);
          } catch (e) {
            if ((e as NodeJS.ErrnoException).code !== "ENOENT") throw e;
          }
          if (local?.remoteSha === file.sha || local?.dirty) continue;
          const blob = await call(
            `${base}/git/blobs/${encodeURIComponent(file.sha)}`,
          );
          if (!blob.ok) throw new Error(`GitHub: ${blob.status}`);
          const data = (await blob.json()) as {
            content: string;
            encoding: string;
          };
          if (data.encoding !== "base64")
            throw new Error("Некорректный формат GitHub");
          await this.library.save({
            id,
            name: local?.name ?? id,
            base64: data.content.replace(/\s/g, ""),
            expectedRevision: local?.revision,
            remoteSha: file.sha,
            clean: true,
          });
          results.push({ id, status: "downloaded" });
        }
      }
      return results;
    } finally {
      this.running = false;
    }
  }
}
