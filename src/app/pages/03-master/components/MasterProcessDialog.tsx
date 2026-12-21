import { AlertTriangle } from "lucide-react";
import {
  Dialog,
  DialogContent,
  DialogDescription,
  DialogFooter,
  DialogHeader,
  DialogTitle,
} from "../../../components/ui/dialog";
import { Button } from "../../../components/ui/button";
import type { AERow } from "../../../lib/utils/master-ae-processing";
import {
  defaultMasterProcessSelection,
  masterInputState,
  type MasterInputState,
} from "../../../lib/utils/master-process-selection";

const STATE_LABEL: Record<MasterInputState, string> = {
  new: "Mới",
  processed: "Đã xử lý",
  error: "Lỗi lần trước",
};

const STATE_CLASS: Record<MasterInputState, string> = {
  new: "border-primary/20 bg-primary/5 text-primary",
  processed: "border-emerald-200 bg-emerald-50 text-emerald-700",
  error: "border-rose-200 bg-rose-50 text-rose-700",
};

const pillClass =
  "inline-flex h-7 items-center rounded-full border border-border bg-card px-3 text-[0.625rem] font-bold uppercase tracking-widest text-foreground transition-colors hover:bg-muted active:scale-[0.98] disabled:opacity-40";

export function MasterProcessDialog({
  inputs,
  selection,
  onSelectionChange,
  onCancel,
  onConfirm,
}: {
  /** Setting Master rows that have a file attached. */
  inputs: AERow[];
  /** Ticked file ids; null closes the dialog. */
  selection: Set<string> | null;
  onSelectionChange: (selection: Set<string>) => void;
  onCancel: () => void;
  onConfirm: (targets: AERow[]) => void;
}) {
  const selected = selection ?? new Set<string>();
  const newCount = inputs.filter((row) => masterInputState(row) !== "processed").length;
  const processedCount = inputs.length - newCount;
  const targets = inputs.filter((row) => selected.has(row.id));
  const reprocessCount = targets.filter((row) => masterInputState(row) === "processed").length;

  const toggle = (id: string) => {
    const next = new Set(selected);
    if (next.has(id)) next.delete(id);
    else next.add(id);
    onSelectionChange(next);
  };

  return (
    <Dialog open={selection !== null} onOpenChange={(open) => !open && onCancel()}>
      <DialogContent className="max-w-2xl border border-primary/10 shadow-2xl bg-card text-card-foreground rounded-2xl p-6 max-h-[80vh] flex flex-col">
        <DialogHeader>
          <DialogTitle className="font-bold uppercase tracking-widest text-primary text-sm">
            Chọn file để xử lý
          </DialogTitle>
          <DialogDescription className="text-xs text-muted-foreground mt-2 leading-relaxed">
            {newCount > 0
              ? `${newCount} file mới chưa xử lý, ${processedCount} file đã xử lý trước đó. Mặc định chỉ xử lý file mới; dữ liệu của file đã xử lý được giữ nguyên.`
              : `Tất cả ${processedCount} file đã được xử lý. Chọn file muốn xử lý lại.`}
          </DialogDescription>
        </DialogHeader>

        <div className="mt-4 flex flex-wrap items-center gap-2">
          <button
            type="button"
            className={pillClass}
            disabled={newCount === 0}
            onClick={() => onSelectionChange(defaultMasterProcessSelection(inputs))}
          >
            Chỉ file mới
          </button>
          <button
            type="button"
            className={pillClass}
            onClick={() => onSelectionChange(new Set(inputs.map((row) => row.id)))}
          >
            Chọn tất cả
          </button>
          <button
            type="button"
            className={pillClass}
            disabled={selected.size === 0}
            onClick={() => onSelectionChange(new Set())}
          >
            Bỏ chọn
          </button>
        </div>

        <ul
          aria-label="File trong Setting Master"
          className="my-4 flex-1 overflow-auto custom-scrollbar rounded-xl border border-primary/10 divide-y divide-primary/5 font-[family-name:var(--font-table,var(--font-main))]"
        >
          {inputs.map((row) => {
            const state = masterInputState(row);
            return (
              <li key={row.id}>
                <label className="flex cursor-pointer items-center gap-3 px-4 py-2.5 hover:bg-muted/40">
                  <input
                    type="checkbox"
                    checked={selected.has(row.id)}
                    onChange={() => toggle(row.id)}
                    className="h-4 w-4 shrink-0 accent-primary"
                  />
                  <span className="min-w-0 flex-1">
                    <span className="block truncate text-xs font-bold uppercase tracking-tight text-foreground" title={row.name}>
                      {row.name || row.fileObj?.name}
                    </span>
                    <span className="block text-[0.6875rem] tabular-nums text-muted-foreground">
                      {[row.month, row.bank].filter(Boolean).join(" · ")}
                    </span>
                  </span>
                  <span className={`shrink-0 whitespace-nowrap rounded-full border px-2.5 py-0.5 text-[0.625rem] font-bold uppercase tracking-wider ${STATE_CLASS[state]}`}>
                    {STATE_LABEL[state]}
                  </span>
                </label>
              </li>
            );
          })}
        </ul>

        {reprocessCount > 0 && (
          <p role="status" className="mb-4 flex items-start gap-2 rounded-xl border border-amber-200 bg-amber-50 px-3 py-2 text-xs text-amber-900">
            <AlertTriangle className="mt-0.5 h-3.5 w-3.5 shrink-0" aria-hidden="true" />
            <span>
              {reprocessCount} file đã xử lý sẽ được đọc lại từ file gốc. Dữ liệu của các file này trong tháng tương ứng sẽ thay bằng dữ liệu gốc, chỉnh sửa trước đó sẽ mất.
            </span>
          </p>
        )}

        <DialogFooter className="gap-3">
          <Button
            variant="outline"
            onClick={onCancel}
            className="border-primary/10 bg-card text-card-foreground font-bold uppercase text-[0.625rem] tracking-widest px-6 py-2.5 rounded-xl hover:bg-primary/5 transition-all"
          >
            Hủy bỏ
          </Button>
          <Button
            disabled={targets.length === 0}
            onClick={() => onConfirm(targets)}
            className="bg-primary text-primary-foreground font-bold uppercase text-[0.625rem] tracking-widest px-6 py-2.5 rounded-xl hover:bg-primary/90 shadow-lg shadow-primary/20 transition-all"
          >
            Xử lý {targets.length} file
          </Button>
        </DialogFooter>
      </DialogContent>
    </Dialog>
  );
}
