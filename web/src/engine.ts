// Talks to the worker that runs the Python, so the rest of the page can just `await engine.tidy(...)`.

import type { FromWorker, PreviewOptions, PreviewResult, SpreadsheetFile, TidyOptions, TidyResult } from "./messages";

type Status = { state: "loading"; text: string } | { state: "ready" } | { state: "failed" };

interface Reply {
  result: PreviewResult | TidyResult;
  xlsx?: ArrayBuffer;
}

export class Engine {
  private readonly worker = new Worker(new URL("worker.js", import.meta.url), { type: "module" });
  private readonly waiting = new Map<number, (reply: Reply) => void>();
  private nextId = 1;

  /** Starts loading Python straight away, reporting progress through `onStatus`. */
  constructor(onStatus: (status: Status) => void) {
    this.worker.onmessage = ({ data }: MessageEvent<FromWorker>) => {
      switch (data.type) {
        case "progress":
          onStatus({ state: "loading", text: `${data.text} (step ${data.step} of 3, only slow the first time)` });
          break;
        case "ready":
          onStatus({ state: "ready" });
          break;
        case "failed":
          console.error("Tidy engine failed to load:", data.detail);
          onStatus({ state: "failed" });
          break;
        case "result":
          this.waiting.get(data.id)?.({ result: data.result, xlsx: data.xlsx });
          this.waiting.delete(data.id);
          break;
      }
    };
    this.worker.postMessage({ type: "init" });
  }

  /** A first look at a file: its sheets, columns, their guessed types and the first few rows. */
  async preview(file: SpreadsheetFile, options: PreviewOptions): Promise<PreviewResult> {
    const { result } = await this.send("preview", file, options);
    return result as PreviewResult;
  }

  /** Tidies a file. On success, `xlsx` is the tidy workbook. */
  async tidy(file: SpreadsheetFile, options: TidyOptions): Promise<{ result: TidyResult; xlsx?: ArrayBuffer }> {
    const { result, xlsx } = await this.send("tidy", file, options);
    return { result: result as TidyResult, xlsx };
  }

  private send(type: "preview" | "tidy", file: SpreadsheetFile, options: PreviewOptions | TidyOptions): Promise<Reply> {
    const id = this.nextId++;
    const bytes = file.bytes.slice(0); // the worker gets its own copy, so the page keeps the file for the next run
    this.worker.postMessage({ type, id, file: { name: file.name, bytes }, options }, [bytes]);
    return new Promise((resolve) => this.waiting.set(id, resolve));
  }
}
