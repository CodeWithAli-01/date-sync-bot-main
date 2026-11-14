import { useCallback, useEffect, useRef } from "react";
import type { ReportWorkerRequest, ReportWorkerReply } from "@/lib/dynamic-report-protocol";

type RequestBody = ReportWorkerRequest extends infer R
  ? R extends { id: number }
    ? Omit<R, "id">
    : never
  : never;
export function useReportWorker() {
  const worker = useRef<Worker | null>(null);
  const nextId = useRef(0);
  const pending = useRef(
    new Map<
      number,
      {
        resolve: (reply: ReportWorkerReply) => void;
        reject: (error: Error) => void;
        timer: ReturnType<typeof setTimeout>;
      }
    >(),
  );
  const reset = useCallback(() => {
    worker.current?.terminate();
    worker.current = null;
    for (const item of pending.current.values()) {
      clearTimeout(item.timer);
      item.reject(new Error("The report task was cancelled."));
    }
    pending.current.clear();
  }, []);
  useEffect(() => reset, [reset]);
  const request = useCallback(
    (body: RequestBody) =>
      new Promise<ReportWorkerReply>((resolve, reject) => {
        if (!worker.current) {
          worker.current = new Worker(new URL("../lib/dynamic-report.worker.ts", import.meta.url), {
            type: "module",
          });
          worker.current.onmessage = ({ data }: { data: ReportWorkerReply }) => {
            const item = pending.current.get(data.id);
            if (!item) return;
            clearTimeout(item.timer);
            pending.current.delete(data.id);
            if (data.type === "error") item.reject(new Error(data.message));
            else item.resolve(data);
          };
          worker.current.onerror = () => {
            for (const item of pending.current.values()) {
              clearTimeout(item.timer);
              item.reject(new Error("The workbook task failed. Upload the source again to retry."));
            }
            pending.current.clear();
            worker.current?.terminate();
            worker.current = null;
          };
        }
        const id = ++nextId.current;
        const timer = setTimeout(() => {
          const item = pending.current.get(id);
          pending.current.delete(id);
          item?.reject(new Error("The task took too long. Try a smaller source file."));
          reset();
        }, 30_000);
        pending.current.set(id, { resolve, reject, timer });
        worker.current.postMessage({ ...body, id });
      }),
    [reset],
  );
  return { request, reset };
}
