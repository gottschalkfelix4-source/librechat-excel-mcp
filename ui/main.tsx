import { useEffect, useMemo, useRef, useState, type KeyboardEvent, type ClipboardEvent } from "react";
import { createRoot } from "react-dom/client";
import {
  columnName,
  MAX_COLUMNS,
  MAX_ROWS,
  MAX_SHEETS,
  PAGE_SIZE,
  type BookInfo,
  type Cell,
  type Page,
} from "../shared/grid.js";
import { app, asInput, call, changedCell, download, unpack } from "./bridge.js";
import { Icon } from "./Icon.js";
import "./style.css";

type Location = { workbookId: string; sheet?: string; rowOffset?: number };
type Edit = { raw?: string; bold?: boolean };
type Dialog = "add" | "delete" | "reset" | null;
const message = (error: unknown) => (error instanceof Error ? error.message : "Verbindung fehlgeschlagen.");
const ROW_HEIGHT = 29;
const addressOf = (row: number, col: number) => columnName(col) + row;
const range = (n: number) => Array.from({ length: n }, (_, i) => i + 1);

function Editor() {
  const [page, setPage] = useState<Page>();
  const [busy, setBusy] = useState("Verbinden …");
  const [error, setError] = useState("");
  const [notice, setNotice] = useState("");
  const [dialog, setDialog] = useState<Dialog>(null);
  const [sheetName, setSheetName] = useState("");
  const [edits, setEdits] = useState<Map<string, Edit>>(new Map());
  const [rows, setRows] = useState(0);
  const [cols, setCols] = useState(0);
  const [frozen, setFrozen] = useState(false);
  const [selected, setSelected] = useState({ row: 1, col: 1 });
  const [editing, setEditing] = useState(false);
  const [first, setFirst] = useState(0);
  const grid = useRef<HTMLDivElement>(null);
  const current = useRef<Location | null>(null);
  const previous = useRef<number[]>([]);
  const cells = useMemo(() => new Map(page?.cells.map((c) => [c.address, c])), [page]);

  async function perform(label: string, action: () => Promise<void>) {
    setBusy(label);
    setError("");
    setNotice("");
    try {
      await action();
    } catch (e) {
      setError(message(e));
    } finally {
      setBusy("");
    }
  }

  async function load(target: Location) {
    const { workbookId, sheet, rowOffset = 0 } = target;
    const data = await call<Page>("read_sheet", { workbookId, sheet, rowOffset, rowLimit: PAGE_SIZE });
    const info = data.sheets.find((s) => s.name === data.sheet)!;
    current.current = { workbookId, sheet: data.sheet, rowOffset };
    setPage(data);
    setSelected({ row: rowOffset + 1, col: 1 });
    setEditing(false);
    setEdits(new Map());
    setRows(0);
    setCols(0);
    setFrozen(info.freezeFirstRow);
    setFirst(0);
    grid.current?.scrollTo(0, 0);
  }

  useEffect(() => {
    app.ontoolresult = (result) => {
      void perform("Blatt laden …", async () => {
        const { workbookId, sheet, rowOffset } = unpack<Location>(result);
        if (!workbookId) throw new Error("Im Tool-Ergebnis fehlt die Arbeitsmappen-ID.");
        current.current = { workbookId, sheet, rowOffset };
        await load(current.current);
      });
    };
    app.ontoolcancelled = () => {
      setBusy("");
      setError("Aufruf abgebrochen.");
    };
    void app.connect().catch((e) => {
      setBusy("");
      setError(message(e));
    });
  }, []);

  if (!page)
    return (
      <div className="waiting" role="status">
        <Icon name="workbook" />
        {error || busy || "Warte auf die Arbeitsmappe …"}
        {error && current.current && (
          <button onClick={() => perform("Laden …", () => load(current.current!))}>Erneut laden</button>
        )}
      </div>
    );

  const { workbookId, revision, rowOffset, rowLimit, sheet, sheets } = page;
  const info = sheets.find((s) => s.name === sheet)!;
  const dirty = !!edits.size || !!rows || !!cols || frozen !== info.freezeFirstRow;
  const blocked = dirty || !!busy;
  const minVisible = rowOffset === 0 ? 24 : 1;
  const rowCount = Math.min(
    MAX_ROWS - rowOffset,
    Math.max(Math.min(minVisible, rowLimit), Math.min(info.rowCount - rowOffset, rowLimit)) + rows,
  );
  const colCount = Math.max(8, info.columnCount) + cols;
  const last = rowOffset + rowCount;
  const hasNext = rowOffset + rowLimit < info.rowCount;
  const address = addressOf(selected.row, selected.col);
  const inputValue = (key: string) => edits.get(key)?.raw ?? asInput(cells.get(key));
  const isBold = (key: string) => edits.get(key)?.bold ?? !!cells.get(key)?.style?.bold;
  const switchTo = (target: string, offset = 0) =>
    perform("Blatt laden …", async () => {
      await load({ workbookId, sheet: target, rowOffset: offset });
      if (target !== sheet || !offset) previous.current = [];
      else if (offset > rowOffset) previous.current.push(rowOffset);
      else if (offset < rowOffset) previous.current.pop();
    });
  const frozenTop = frozen && rowOffset === 0;
  const widths = range(colCount).map((i) => Math.max(64, Math.round((page.widths[i - 1] ?? 16) * 7.5)));

  function update(changes: [string, Edit][]) {
    const next = new Map(edits);
    for (const [key, change] of changes) {
      const edit = { ...next.get(key), ...change };
      if (edit.raw === asInput(cells.get(key))) delete edit.raw;
      if (edit.bold === !!cells.get(key)?.style?.bold) delete edit.bold;
      if (edit.bold === undefined && edit.raw === undefined) next.delete(key);
      else next.set(key, edit);
    }
    setNotice("");
    setEdits(next);
  }
  function focusCell(row: number, col: number) {
    const target = grid.current!;
    row = Math.max(rowOffset + 1, Math.min(last, row));
    col = Math.max(1, Math.min(colCount, col));
    setSelected({ row, col });
    setEditing(false);
    target.focus({ preventScroll: true });
    const top = (row - rowOffset) * ROW_HEIGHT;
    const left = 54 + widths.slice(0, col - 1).reduce((a, b) => a + b, 0);
    const head = ROW_HEIGHT * (frozenTop ? 2 : 1);
    if (top < target.scrollTop + head) target.scrollTop = top - head;
    else if (top + ROW_HEIGHT > target.scrollTop + target.clientHeight)
      target.scrollTop = top + ROW_HEIGHT - target.clientHeight;
    if (left < target.scrollLeft + 54) target.scrollLeft = left - 54;
    else if (left + widths[col - 1] > target.scrollLeft + target.clientWidth)
      target.scrollLeft = left + widths[col - 1] - target.clientWidth;
  }
  function keydown(event: KeyboardEvent) {
    if (busy || event.nativeEvent.isComposing) return;
    const { key, shiftKey } = event;
    const step = shiftKey ? -1 : 1;
    const { row, col } = selected;
    if (key === "Tab") focusCell(row, col + step);
    else if (key === "Enter") focusCell(row + step, col);
    else if (key === "Escape" && event.target !== grid.current) {
      update([[address, { raw: undefined }]]);
      focusCell(row, col);
    } else if (event.target !== grid.current || event.ctrlKey || event.metaKey || event.altKey) return;
    else if (key === "ArrowRight") focusCell(row, col + 1);
    else if (key === "ArrowLeft") focusCell(row, col - 1);
    else if (key === "ArrowDown") focusCell(row + 1, col);
    else if (key === "ArrowUp") focusCell(row - 1, col);
    else if (key === "Home") focusCell(row, 1);
    else if (key === "End") focusCell(row, colCount);
    else if (key === "Delete" || key === "Backspace") update([[address, { raw: "" }]]);
    else if (key === "F2" || key.length === 1) {
      if (key !== "F2") update([[address, { raw: key }]]);
      setEditing(true);
    } else return;
    event.preventDefault();
  }
  function paste(event: ClipboardEvent) {
    if (busy || editing) return;
    event.preventDefault();
    const pasted = event.clipboardData.getData("text/plain");
    if (pasted.length > 16384) {
      setError("Zu viele Daten für eine LibreChat-Freigabe. Bitte kleinere Bereiche einfügen.");
      return;
    }
    const matrix = pasted
      .replace(/\r/g, "")
      .replace(/\n$/, "")
      .split("\n")
      .map((line) => line.split("\t"));
    const endRow = selected.row + matrix.length - 1;
    const endCol = selected.col + Math.max(...matrix.map((row) => row.length)) - 1;
    if (endRow > last || endCol > colCount) {
      setError("Der Bereich passt nicht auf diese Seite. Zuerst Zeilen oder Spalten ergänzen.");
      return;
    }
    const changes: [string, Edit][] = [];
    matrix.forEach((row, i) =>
      row.forEach((raw, j) => changes.push([addressOf(selected.row + i, selected.col + j), { raw }])),
    );
    update(changes);
  }

  function save() {
    if (busy || !dirty) return;
    void perform("Speichern …", async () => {
      const changes: Cell[] = [];
      const next = new Map(cells);
      for (const [key, edit] of edits) {
        const change: Cell = edit.raw !== undefined ? changedCell(key, edit.raw) : { address: key };
        if (edit.bold !== undefined) change.style = { bold: edit.bold };
        changes.push(change);
        const old = cells.get(key);
        next.set(key, {
          ...(edit.raw === undefined ? old : {}),
          ...change,
          style: { ...old?.style, ...change.style },
        });
      }
      const result = await call<BookInfo>("save_cells", {
        workbookId,
        sheet,
        revision,
        cells: changes,
        minRows: rows ? last : undefined,
        minColumns: cols ? colCount : undefined,
        freezeFirstRow: frozen,
      });
      setPage({ ...page!, ...result, rowLimit: Math.max(rowLimit, rowCount), cells: [...next.values()] });
      setEdits(new Map());
      setRows(0);
      setCols(0);
      setNotice("Gespeichert");
    });
  }

  function confirm() {
    const action = dialog;
    setDialog(null);
    void perform("Aktualisieren …", async () => {
      if (action === "reset") return load({ workbookId, sheet, rowOffset });
      const add = action === "add";
      const result = await call<BookInfo>(
        add ? "add_sheet" : "delete_sheet",
        add ? { workbookId, revision, name: sheetName.trim() } : { workbookId, revision, sheet },
      );
      const target = { workbookId, sheet: add ? sheetName.trim() : result.sheets[0].name };
      previous.current = [];
      current.current = target;
      setPage(undefined);
      await load(target);
    });
  }

  const formulaInput = (inline: boolean) => (
    <input
      aria-label={inline ? "Zelle " + address : "Formelleiste"}
      value={inputValue(address)}
      autoFocus={inline}
      disabled={!!busy}
      spellCheck={false}
      autoComplete="off"
      maxLength={32768}
      onChange={(event) => update([[address, { raw: event.target.value }]])}
      onKeyDown={inline ? undefined : keydown}
      onBlur={() => setEditing(false)}
    />
  );

  function renderRow(index: number) {
    const r = rowOffset + index;
    return (
      <div key={r} role="row" className={"line" + (frozenTop && r === 1 ? " fixed" : "")}>
        <div role="rowheader" className={selected.row === r ? "lit" : ""}>
          {r}
        </div>
        {range(colCount).map((c) => {
          const key = addressOf(r, c);
          const cell = cells.get(key);
          const active = key === address;
          const style = cell?.style;
          const raw = edits.get(key)?.raw;
          const content = raw !== undefined ? changedCell(key, raw) : cell;
          const formula = content?.formula !== undefined;
          return (
            <div
              role="gridcell"
              aria-label={key}
              aria-selected={active}
              key={c}
              data-changed={edits.has(key)}
              data-formula={formula}
              style={{
                fontWeight: isBold(key) ? 650 : undefined,
                fontStyle: style?.italic ? "italic" : undefined,
                textAlign: style?.align ?? (typeof content?.value === "number" ? "right" : "left"),
                backgroundColor: style?.background,
                color: style?.color,
              }}
              onMouseDown={(e) => {
                if (busy || (active && editing)) return;
                e.preventDefault();
                focusCell(r, c);
              }}
              onDoubleClick={() => {
                if (!busy) {
                  focusCell(r, c);
                  setEditing(true);
                }
              }}
            >
              {active && editing
                ? formulaInput(true)
                : formula
                  ? "=" + content.formula
                  : String(content?.value ?? "")}
            </div>
          );
        })}
      </div>
    );
  }

  const start = Math.max(frozenTop ? 1 : 0, Math.min(first, rowCount) - 4);
  const end = Math.min(rowCount, start + 28);
  const hint = dirty ? "Vor dem Wechsel speichern oder verwerfen" : undefined;
  return (
    <main
      onKeyDown={(e) => {
        if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "s") {
          e.preventDefault();
          if (!dialog) save();
        }
      }}
    >
      <header>
        <div className="filename">
          <Icon name="workbook" />
          <strong title={page.name}>{page.name}.xlsx</strong>
        </div>
        <span className={dirty ? "unsaved" : ""} role="status">
          {busy || (dirty ? "Ungespeichert" : "Gespeichert")}
        </span>
        <button
          title={dirty ? "Änderungen verwerfen" : "Neu laden"}
          aria-label={dirty ? "Änderungen verwerfen" : "Neu laden"}
          disabled={!!busy}
          onClick={() => (dirty ? setDialog("reset") : switchTo(sheet, rowOffset))}
        >
          <Icon name={dirty ? "undo" : "refresh"} />
        </button>
        <button className="primary" disabled={!dirty || !!busy} onClick={save}>
          <Icon name="save" />
          Speichern
        </button>
        <button
          disabled={blocked}
          title={hint ?? "Als .xlsx herunterladen"}
          aria-label="Als .xlsx herunterladen"
          onClick={() => perform("Export …", async () => setNotice(await download(page)))}
        >
          <Icon name="download" />
          <span>Als .xlsx herunterladen</span>
        </button>
      </header>
      <div className="tools">
        <button
          aria-pressed={isBold(address)}
          disabled={!!busy}
          aria-label="Fett"
          title="Fett"
          onClick={() => update([[address, { bold: !isBold(address) }]])}
        >
          <b>F</b>
        </button>
        <button
          aria-pressed={frozen}
          disabled={!!busy}
          aria-label="Erste Zeile fixieren"
          title="Erste Zeile fixieren"
          onClick={() => setFrozen(!frozen)}
        >
          <Icon name="freeze" />
        </button>
        <button
          disabled={!!busy || hasNext || last >= MAX_ROWS}
          title={hasNext ? "Auf der letzten Seite ergänzen" : "Zeile anhängen"}
          onClick={() => {
            setRows(rows + 1);
            requestAnimationFrame(() => {
              if (grid.current) grid.current.scrollTop = grid.current.scrollHeight;
            });
          }}
        >
          <Icon name="add" />
          Zeile
        </button>
        <button
          disabled={!!busy || colCount >= MAX_COLUMNS}
          onClick={() => {
            setCols(cols + 1);
            requestAnimationFrame(() => {
              if (grid.current) grid.current.scrollLeft = grid.current.scrollWidth;
            });
          }}
        >
          <Icon name="add" />
          Spalte
        </button>
        <div className="pages">
          <button
            title={hint ?? "Vorherige Seite"}
            aria-label="Vorherige Seite"
            disabled={blocked || !rowOffset}
            onClick={() => switchTo(sheet, previous.current.at(-1) ?? Math.max(0, rowOffset - PAGE_SIZE))}
          >
            <Icon name="prev" />
          </button>
          <span>
            {rowOffset + 1}–{last} / {Math.max(info.rowCount, last)}
          </span>
          <button
            title={hint ?? "Nächste Seite"}
            aria-label="Nächste Seite"
            disabled={blocked || !hasNext}
            onClick={() => switchTo(sheet, rowOffset + rowLimit)}
          >
            <Icon name="next" />
          </button>
        </div>
      </div>
      <div className="formula">
        <output>{address}</output>
        <i>ƒx</i>
        {formulaInput(false)}
      </div>
      {(error || (notice && notice !== "Gespeichert")) && (
        <div role="alert" className={error ? "error" : "notice"}>
          {error || notice}
          <button
            aria-label="Schließen"
            onClick={() => {
              setError("");
              setNotice("");
            }}
          >
            <Icon name="close" />
          </button>
        </div>
      )}
      <div
        ref={grid}
        role="grid"
        aria-label={sheet}
        tabIndex={0}
        className="grid"
        style={{ "--cols": "54px " + widths.map((w) => w + "px").join(" ") } as React.CSSProperties}
        onScroll={(e) => setFirst(Math.floor(e.currentTarget.scrollTop / ROW_HEIGHT))}
        onKeyDown={keydown}
        onPaste={paste}
        onCopy={(e) => {
          if (!editing) {
            e.preventDefault();
            e.clipboardData.setData("text/plain", inputValue(address));
          }
        }}
      >
        <div role="row" className="line letters">
          <div role="columnheader" />
          {range(colCount).map((c) => (
            <div role="columnheader" key={c} className={selected.col === c ? "lit" : ""}>
              {columnName(c)}
            </div>
          ))}
        </div>
        {frozenTop && renderRow(1)}
        <div style={{ height: (start - (frozenTop ? 1 : 0)) * ROW_HEIGHT }} />
        {range(end - start).map((i) => renderRow(start + i))}
        <div style={{ height: (rowCount - end) * ROW_HEIGHT }} />
      </div>
      <footer>
        <div className="tabs" role="tablist" aria-label="Tabellenblätter">
          {sheets.map((s) => (
            <button
              key={s.name}
              role="tab"
              aria-selected={s.name === sheet}
              disabled={blocked}
              title={hint}
              onClick={() => switchTo(s.name)}
            >
              {s.name}
            </button>
          ))}
        </div>
        <button
          disabled={blocked || sheets.length >= MAX_SHEETS}
          title={hint ?? "Neues Blatt"}
          aria-label="Neues Blatt"
          onClick={() => {
            setSheetName("");
            setDialog("add");
          }}
        >
          <Icon name="add" />
        </button>
        <button
          disabled={blocked || sheets.length === 1}
          title={hint ?? "Blatt löschen"}
          aria-label="Blatt löschen"
          onClick={() => setDialog("delete")}
        >
          <Icon name="trash" />
        </button>
      </footer>
      {dialog && (
        <div className="overlay">
          <form
            role="dialog"
            aria-modal="true"
            onSubmit={(e) => {
              e.preventDefault();
              confirm();
            }}
            onKeyDown={(e) => {
              if (e.key === "Escape") setDialog(null);
            }}
          >
            {dialog === "add" ? (
              <label>
                Neues Tabellenblatt
                <input
                  required
                  maxLength={31}
                  autoFocus
                  value={sheetName}
                  onChange={(e) => setSheetName(e.target.value)}
                />
              </label>
            ) : dialog === "delete" ? (
              <p>Blatt „{sheet}“ samt Daten löschen? Formelbezüge können ungültig werden.</p>
            ) : (
              <p>Ungespeicherte Änderungen verwerfen und das Blatt neu laden?</p>
            )}
            <div>
              <button autoFocus={dialog !== "add"} type="button" onClick={() => setDialog(null)}>
                Abbrechen
              </button>
              <button
                type="submit"
                className={dialog === "add" ? "primary" : "danger"}
                disabled={dialog === "add" && !sheetName.trim()}
              >
                {dialog === "add" ? "Anlegen" : dialog === "delete" ? "Löschen" : "Verwerfen"}
              </button>
            </div>
          </form>
        </div>
      )}
    </main>
  );
}

createRoot(document.getElementById("root")!).render(<Editor />);
