import { useEffect, useState } from "react";
import {
  Button,
  Checkbox,
  Field,
  FluentProvider,
  Input,
  Select,
  Textarea,
  webLightTheme,
} from "@fluentui/react-components";
import {
  DEFAULT_FRAME_BLOCKS,
  DEFAULT_MODULE_BLOCKS,
} from "../data.test-blocks";
import {
  type Module,
  type Project,
  assertProject,
  validate,
  moneyWords,
} from "./model";
import { buildDocx } from "./docx";
import { captureDocx, insertDocx, ready } from "./office";
type Entry = {
  id: string;
  name: string;
  revision: string;
  dirty: boolean;
  project?: Project;
  kind: string;
};
async function api<T>(route: string, body?: unknown): Promise<T> {
  const response = await fetch(`/api/${route}`, {
    method: body === undefined ? "GET" : "POST",
    headers: { "X-STF-Client": "word", "Content-Type": "application/json" },
    ...(body === undefined ? {} : { body: JSON.stringify(body) }),
  });
  const result = await response.json();
  if (!response.ok) throw new Error(result.error || `HTTP ${response.status}`);
  return result;
}
function blank(): Project {
  return {
    id: crypto.randomUUID(),
    number: "",
    date: new Date().toISOString().slice(0, 10),
    currency: "BYN",
    amount: "0",
    licensor: { name: "", requisites: "" },
    licensee: { name: "", requisites: "" },
    variables: {},
    frame: structuredClone(DEFAULT_FRAME_BLOCKS),
    modules: structuredClone(DEFAULT_MODULE_BLOCKS),
    selected: [],
    invoice: {
      id: "invoice",
      title: "Счёт",
      description: "",
      body: "",
      variables: [],
    },
    act: { id: "act", title: "Акт", description: "", body: "", variables: [] },
  };
}
export default function WordApp() {
  const [project, setProject] = useState<Project>(blank);
  const [source, setSource] = useState("");
  const [rows, setRows] = useState<Entry[]>([]);
  const [revision, setRevision] = useState<string>();
  const [name, setName] = useState("Новый договор");
  const [kind, setKind] = useState("document");
  const [status, setStatus] = useState("");
  const [busy, setBusy] = useState(false);
  const [inWord, setInWord] = useState(false);
  const [token, setToken] = useState("");
  const [sync, setSync] = useState({
    enabled: false,
    owner: "",
    repo: "",
    branch: "license-library",
  });
  const [autoDoc, setAutoDoc] = useState(true);
  const [history, setHistory] = useState<string[]>([]);
  const [recovery, setRecovery] = useState<string | null>(() =>
    localStorage.getItem("stf-word-draft-v1"),
  );
  const errors = validate(project);
  const run = async (work: () => Promise<void>) => {
    setBusy(true);
    try {
      await work();
    } catch (e) {
      setStatus((e as Error).message);
    } finally {
      setBusy(false);
    }
  };
  const refresh = async () => setRows(await api<Entry[]>("library"));
  useEffect(() => {
    void run(async () => {
      await refresh();
      const state = await api<{ config: typeof sync }>("sync");
      setSync(state.config);
    });
    void ready()
      .then(() => setInWord(true))
      .catch(() => {});
  }, []);
  // Recovery draft is separate from the DOCX; no automatic regeneration of Word content.
  useEffect(() => {
    if (recovery) return;
    const t = setTimeout(() => {
      try {
        localStorage.setItem("stf-word-draft-v1", JSON.stringify(project));
      } catch {
        setStatus("Не удалось сохранить черновик формы. Сохраните DOCX.");
      }
    }, 700);
    return () => clearTimeout(t);
  }, [project, recovery]);
  const edit = <K extends keyof Project>(key: K, value: Project[K]) =>
    setProject((p) => ({ ...p, [key]: value }));
  const updateBlock = (block: Module) =>
    setProject((p) => ({
      ...p,
      frame: p.frame.map((b) => (b.id === block.id ? block : b)),
      modules: p.modules.map((b) => (b.id === block.id ? block : b)),
      invoice: p.invoice.id === block.id ? block : p.invoice,
      act: p.act.id === block.id ? block : p.act,
    }));
  const save = async () => {
    if (!inWord)
      throw new Error("Сохранение текущего документа доступно в Word");
    const binding = Office.context.document.settings.get("stf-library-id") as
      string | undefined;
    if (revision && binding !== project.id)
      throw new Error(
        "Открытый Word-документ не связан с выбранной записью. Откройте её DOCX или создайте новую сборку для сохранения отдельной копии.",
      );
    Office.context.document.settings.set("stf-library-id", project.id);
    await new Promise<void>((resolve, reject) =>
      Office.context.document.settings.saveAsync((r) =>
        r.status === Office.AsyncResultStatus.Succeeded
          ? resolve()
          : reject(new Error(r.error.message)),
      ),
    );
    const base64 = await captureDocx();
    if (revision) {
      const previous = await api<Entry & { base64: string }>(
        `document?id=${project.id}`,
      );
      if (
        previous.base64 === base64 &&
        JSON.stringify(previous.project) === JSON.stringify(project)
      ) {
        setStatus("Локальная копия актуальна");
        return;
      }
    }
    const entry = await api<Entry>("document", {
      id: project.id,
      name,
      kind,
      project,
      base64,
      expectedRevision: revision,
    });
    setRevision(entry.revision);
    await refresh();
    setStatus("Текущий DOCX сохранён в локальную библиотеку");
  };
  useEffect(() => {
    if (!autoDoc || !inWord || !revision || busy) return;
    const timer = setInterval(() => {
      if (Office.context.document.settings.get("stf-library-id") === project.id)
        void run(save);
    }, 30000);
    return () => clearInterval(timer);
  }, [autoDoc, inWord, revision, busy, project, name, kind]);
  const download = (base64: string, title: string) => {
    const bytes = Uint8Array.from(atob(base64), (c) => c.charCodeAt(0));
    const url = URL.createObjectURL(
      new Blob([bytes], {
        type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      }),
    );
    const anchor = document.createElement("a");
    anchor.href = url;
    anchor.download = `${title}.docx`;
    anchor.click();
    setTimeout(() => URL.revokeObjectURL(url), 10000);
  };
  return (
    <FluentProvider theme={webLightTheme}>
      <main
        style={{
          padding: 16,
          display: "grid",
          gap: 12,
          maxWidth: 760,
          margin: "auto",
        }}
      >
        <h1>STF License Builder for Word</h1>
        <p>
          Текст редактируется в Word. Сборка вставляется перед выделением;
          существующий документ сохраняется. Шаблоны счёта и акта заполните
          согласованным текстом.
        </p>
        <div role="status" style={{ whiteSpace: "pre-wrap" }}>
          {busy ? "Выполняется…" : status}
        </div>
        {recovery && (
          <div>
            <p>Найден черновик формы.</p>
            <Button
              onClick={() => {
                try {
                  const p = JSON.parse(recovery) as Project;
                  assertProject(p);
                  setProject({ ...p, id: crypto.randomUUID() });
                  setRevision(undefined);
                  setRecovery(null);
                } catch {
                  setStatus("Черновик повреждён");
                }
              }}
            >
              Восстановить как новый
            </Button>
            <Button
              onClick={() => {
                localStorage.removeItem("stf-word-draft-v1");
                setRecovery(null);
              }}
            >
              Пропустить
            </Button>
          </div>
        )}
        <Button
          disabled={busy}
          onClick={() => {
            setProject(blank());
            setRevision(undefined);
            setName("Новый договор");
            setHistory([]);
          }}
        >
          Новая сборка
        </Button>
        <Field label="Название в библиотеке">
          <Input value={name} onChange={(_, d) => setName(d.value)} />
        </Field>
        <Field label="Тип записи">
          <Select value={kind} onChange={(e) => setKind(e.target.value)}>
            <option value="document">Документ</option>
            <option value="template">Шаблон DOCX</option>
            <option value="module">Модуль DOCX</option>
          </Select>
        </Field>
        <Field label="Номер">
          <Input
            value={project.number}
            onChange={(_, d) => edit("number", d.value)}
          />
        </Field>
        <Field label="Дата">
          <Input
            type="date"
            value={project.date}
            onChange={(_, d) => edit("date", d.value)}
          />
        </Field>
        <Field label="Валюта">
          <Select
            value={project.currency}
            onChange={(e) =>
              edit("currency", e.target.value as Project["currency"])
            }
          >
            <option>BYN</option>
            <option>RUB</option>
          </Select>
        </Field>
        <Field label="Сумма">
          <Input
            value={project.amount}
            onChange={(_, d) => edit("amount", d.value)}
          />
        </Field>
        <p>
          {(() => {
            try {
              return moneyWords(project.amount, project.currency);
            } catch {
              return "Проверьте сумму";
            }
          })()}
        </p>
        {(["licensor", "licensee"] as const).map((side) => (
          <div key={side}>
            <Field label={side === "licensor" ? "Лицензиар" : "Лицензиат"}>
              <Input
                value={project[side].name}
                onChange={(_, d) =>
                  edit(side, { ...project[side], name: d.value })
                }
              />
            </Field>
            <Field label="Реквизиты">
              <Textarea
                value={project[side].requisites}
                onChange={(_, d) =>
                  edit(side, { ...project[side], requisites: d.value })
                }
              />
            </Field>
          </div>
        ))}
        <h2>Модули</h2>
        {project.modules.map((m) => (
          <Checkbox
            key={m.id}
            label={m.title}
            checked={project.selected.includes(m.id)}
            onChange={(_, d) =>
              edit(
                "selected",
                d.checked
                  ? [...project.selected, m.id]
                  : project.selected.filter((id) => id !== m.id),
              )
            }
          />
        ))}
        <details>
          <summary>Тексты шаблона, счёта и акта</summary>
          <p>
            Введите согласованный текст. Каждый абзац — с новой строки.
            Изменения применяются только при следующей сборке.
          </p>
          {[
            ...project.frame,
            ...project.modules,
            project.invoice,
            project.act,
          ].map((b) => (
            <details key={b.id}>
              <summary>{b.title}</summary>
              <Field label="Название">
                <Input
                  value={b.title}
                  onChange={(_, d) => updateBlock({ ...b, title: d.value })}
                />
              </Field>
              <Field label="Текст">
                <Textarea
                  rows={6}
                  value={
                    b.paragraphs?.length ? b.paragraphs.join("\n") : b.body
                  }
                  onChange={(_, d) =>
                    updateBlock({
                      ...b,
                      body: d.value,
                      paragraphs: d.value.split("\n").filter(Boolean),
                    })
                  }
                />
              </Field>
              {project.modules.some((m) => m.id === b.id) && (
                <>
                  <Field label="Требует модулей (ID через запятую)">
                    <Input
                      value={(b.requires ?? []).join(", ")}
                      onChange={(_, d) =>
                        updateBlock({
                          ...b,
                          requires: d.value
                            .split(",")
                            .map((v) => v.trim())
                            .filter(Boolean),
                        })
                      }
                    />
                  </Field>
                  <Field label="Несовместим с модулями (ID через запятую)">
                    <Input
                      value={(b.excludes ?? []).join(", ")}
                      onChange={(_, d) =>
                        updateBlock({
                          ...b,
                          excludes: d.value
                            .split(",")
                            .map((v) => v.trim())
                            .filter(Boolean),
                        })
                      }
                    />
                  </Field>
                  <p>ID: {b.id}</p>
                </>
              )}
            </details>
          ))}
          <Button
            onClick={() =>
              edit("modules", [
                ...project.modules,
                {
                  id: crypto.randomUUID(),
                  title: "Новый модуль",
                  description: "",
                  body: "",
                  variables: [],
                },
              ])
            }
          >
            Добавить модуль
          </Button>
        </details>
        <details>
          <summary>Редактировать состав и согласованные тексты</summary>
          <p>
            JSON формы содержит frame, modules, invoice, act. Тексты — body или
            paragraphs. Переменные:{" "}
            {
              "{{number}}, {{date}}, {{amount}}, {{amountWords}}, {{currency}}, {{licensor}}, {{licensee}}, {{licensorRequisites}}, {{licenseeRequisites}}"
            }
            . requires и excludes содержат ID модулей. Порядок selected
            определяет порядок сборки. Автоматический анализ смысла юридических
            условий не выполняется.
          </p>
          <Button onClick={() => setSource(JSON.stringify(project, null, 2))}>
            Загрузить форму в редактор
          </Button>
          <Textarea
            aria-label="Шаблоны и модули JSON"
            rows={18}
            value={source}
            onChange={(_, d) => setSource(d.value)}
          />
          <Button
            onClick={() => {
              try {
                const next = JSON.parse(source) as Project;
                assertProject(next);
                setProject({ ...next, id: project.id });
                setStatus("Изменения формы применены; текст Word не изменён");
              } catch (e) {
                setStatus((e as Error).message);
              }
            }}
          >
            Применить изменения текстов
          </Button>
        </details>
        {errors.length > 0 && (
          <details>
            <summary>Проверка: {errors.length} замечаний</summary>
            <ul>
              {errors.map((e) => (
                <li key={e}>{e}</li>
              ))}
            </ul>
          </details>
        )}
        <Button
          disabled={busy || !!errors.length || !inWord}
          onClick={() =>
            void run(async () => {
              await insertDocx(await buildDocx(project));
              setStatus("Договор, счёт и акт вставлены в Word");
            })
          }
        >
          Собрать и вставить в Word
        </Button>
        <Button
          disabled={busy || !!errors.length}
          onClick={() =>
            void run(async () => download(await buildDocx(project), name))
          }
        >
          Скачать сборку DOCX
        </Button>
        <Button disabled={busy || !inWord} onClick={() => void run(save)}>
          Сохранить текущий DOCX
        </Button>
        <Checkbox
          label="Сохранять изменения связанного документа в локальную библиотеку каждые 30 секунд"
          checked={autoDoc}
          onChange={(_, d) => setAutoDoc(!!d.checked)}
        />
        <h2>Локальная библиотека</h2>
        <Button disabled={busy} onClick={() => void run(refresh)}>
          Обновить
        </Button>
        <Field label="Импорт DOCX без преобразования">
          <input
            type="file"
            accept=".docx"
            onChange={(e) => {
              const file = e.target.files?.[0];
              if (!file) return;
              void run(async () => {
                const data = new Uint8Array(await file.arrayBuffer());
                let binary = "";
                for (const b of data) binary += String.fromCharCode(b);
                await api("document", {
                  id: crypto.randomUUID(),
                  name: file.name.replace(/\.docx$/i, ""),
                  kind,
                  base64: btoa(binary),
                });
                await refresh();
                setStatus("DOCX импортирован без изменения текста");
              });
            }}
          />
        </Field>
        {rows.map((row) => (
          <div key={row.id}>
            <strong>{row.name}</strong> ({row.kind}){" "}
            {row.dirty ? "• локальные изменения" : "• синхронизирован"}
            <Button
              disabled={busy}
              onClick={() =>
                void run(async () => {
                  const item = await api<Entry & { base64: string }>(
                    `document?id=${row.id}`,
                  );
                  download(item.base64, item.name);
                })
              }
            >
              Скачать
            </Button>
            <Button
              disabled={busy || !inWord}
              onClick={() =>
                void run(async () => {
                  const item = await api<Entry & { base64: string }>(
                    `document?id=${row.id}`,
                  );
                  await Word.run(async (context) => {
                    context.application.createDocument(item.base64).open();
                    await context.sync();
                  });
                  setStatus("Открыт DOCX в отдельном окне Word");
                })
              }
            >
              Открыть DOCX
            </Button>
            <Button
              disabled={busy}
              onClick={() =>
                void run(async () => {
                  const item = await api<Entry>(`document?id=${row.id}`);
                  if (item.project) {
                    assertProject(item.project);
                    setProject(item.project);
                  } else {
                    setProject({ ...blank(), id: item.id });
                  }
                  setName(item.name);
                  setKind(item.kind);
                  setRevision(item.revision);
                  setHistory(await api<string[]>(`revisions?id=${row.id}`));
                  setStatus(
                    "Выбрана запись для сохранения. Убедитесь, что в Word открыт соответствующий DOCX.",
                  );
                })
              }
            >
              Выбрать запись
            </Button>
          </div>
        ))}
        {history.length > 0 && (
          <details>
            <summary>История выбранной записи</summary>
            {history.map((r) => (
              <div key={r}>
                {r}
                <Button
                  disabled={busy}
                  onClick={() =>
                    void run(async () => {
                      const result = await api<Entry>("restore", {
                        id: project.id,
                        revision: r,
                        expectedRevision: revision,
                      });
                      setRevision(result.revision);
                      if (result.project) setProject(result.project);
                      await refresh();
                      setStatus(
                        "Редакция восстановлена в библиотеке; откройте её DOCX отдельно",
                      );
                    })
                  }
                >
                  Восстановить
                </Button>
              </div>
            ))}
          </details>
        )}
        <details>
          <summary>Разрешить конфликт выбранной записи</summary>
          <p>
            Выберите запись в библиотеке и сравните её с GitHub. Другая редакция
            будет сохранена отдельной конфликтной копией. Выбор локальной
            разрешает отправить её в GitHub при следующей синхронизации.
          </p>
          {(["local", "remote"] as const).map((choice) => (
            <Button
              key={choice}
              disabled={busy || !revision}
              onClick={() =>
                void run(async () => {
                  const result = await api<Entry>("resolve", {
                    id: project.id,
                    expectedRevision: revision,
                    choice,
                  });
                  setRevision(result.revision);
                  await refresh();
                  setStatus(
                    "Конфликт разрешён. Другая редакция сохранена отдельной записью. Откройте DOCX выбранной редакции перед дальнейшим редактированием.",
                  );
                })
              }
            >
              {choice === "local"
                ? "Оставить локальную редакцию"
                : "Принять редакцию GitHub"}
            </Button>
          ))}
        </details>
        <h2>GitHub — по желанию</h2>
        <p>
          Только приватный репозиторий и отдельная ветка данных. Токен хранится
          зашифрованным через macOS Keychain, в Word не возвращается. Конфликт
          не перезаписывает документы. Перед включением проверьте выбранный
          репозиторий.
        </p>
        <Field label="Fine-grained токен (Contents read/write только нужного репозитория)">
          <Input
            type="password"
            value={token}
            onChange={(_, d) => setToken(d.value)}
          />
        </Field>
        <Button
          disabled={busy || !token}
          onClick={() =>
            void run(async () => {
              await api("token", { token });
              setToken("");
              setStatus("Токен сохранён");
            })
          }
        >
          Сохранить токен
        </Button>
        <Button
          disabled={busy}
          onClick={() =>
            void run(async () => {
              await api("token", { token: "" });
              setStatus("Токен удалён");
            })
          }
        >
          Удалить токен
        </Button>
        {(["owner", "repo", "branch"] as const).map((key) => (
          <Field key={key} label={key}>
            <Input
              value={sync[key]}
              onChange={(_, d) => setSync((s) => ({ ...s, [key]: d.value }))}
            />
          </Field>
        ))}
        <Checkbox
          label="Автоматически синхронизировать сохранённые DOCX каждую минуту"
          checked={sync.enabled}
          onChange={(_, d) => setSync((s) => ({ ...s, enabled: !!d.checked }))}
        />
        <Button
          disabled={busy}
          onClick={() =>
            void run(async () =>
              setStatus(JSON.stringify(await api("sync", sync), null, 2)),
            )
          }
        >
          Применить настройки и синхронизировать
        </Button>
        <p>
          При потере сети сохраняйте DOCX локально. Статус Word и надстройки
          проверяются отдельно; браузерный просмотр не подтверждает работу в
          Word.
        </p>
      </main>
    </FluentProvider>
  );
}
