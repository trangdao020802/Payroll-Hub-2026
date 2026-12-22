import { useMemo } from "react";
import { collectMissingRates } from "../../../lib/utils/missing-rates";

const SHOWN = 3;

interface MissingRateNoticeProps {
  employeeSummary: Parameters<typeof collectMissingRates>[0];
  onOpenRates: () => void;
}

/** Tells the user about hours paid 0 because the rate table has no rate for that scale and type. */
export function MissingRateNotice({ employeeSummary, onOpenRates }: MissingRateNoticeProps) {
  const missing = useMemo(() => collectMissingRates(employeeSummary), [employeeSummary]);
  if (!missing.length) return null;

  const hours = (value: number) => value.toLocaleString("vi-VN", { maximumFractionDigits: 2 });
  const lines = missing.map((item) => `${item.fullName || item.employeeId} (${item.scale}): ${item.type} ${hours(item.hours)} giờ`);
  const total = missing.reduce((sum, item) => sum + item.hours, 0);

  return (
    <div role="status" className="flex shrink-0 flex-wrap items-center gap-x-4 gap-y-2 border-b border-amber-200 bg-amber-50 px-4 py-2 text-xs text-amber-900">
      <p className="min-w-0 flex-1" title={lines.join("\n")}>
        <strong className="font-bold tabular-nums">{hours(total)} giờ chưa có đơn giá, đang tính 0đ.</strong>{" "}
        {lines.slice(0, SHOWN).join("; ")}
        {lines.length > SHOWN && `; và ${lines.length - SHOWN} mục khác`}.
      </p>
      <button
        type="button"
        onClick={onOpenRates}
        className="shrink-0 whitespace-nowrap rounded-full border border-amber-300 px-3 py-1 font-semibold transition-colors hover:bg-amber-100 active:scale-[0.98]"
      >
        Mở bảng đơn giá
      </button>
    </div>
  );
}
