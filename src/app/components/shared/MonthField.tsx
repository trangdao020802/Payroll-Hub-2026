import { useState } from "react";
import { CalendarIcon } from "lucide-react";
import { Popover, PopoverContent, PopoverTrigger } from "../ui/popover";
import { parseTypedPayrollMonth, shiftPayrollMonth } from "../../lib/utils/payroll-period";
import { MonthGrid } from "./MonthGrid";

interface MonthFieldProps {
  id: string;
  /** Read by screen readers; the column header is the visible label. */
  label: string;
  /** "MM.YYYY" */
  value: string;
  /** Month that decides the year when only a month is typed. */
  reference?: string;
  onChange: (value: string) => void;
}

/** A month that can be typed (12.2025, 1/2026, T12, 12) or picked from a calendar of any year. */
export function MonthField({ id, label, value, reference, onChange }: MonthFieldProps) {
  const [draft, setDraft] = useState<string | null>(null);
  const [invalid, setInvalid] = useState(false);
  const [open, setOpen] = useState(false);
  const errorId = `${id}-error`;

  const close = () => {
    setDraft(null);
    setInvalid(false);
  };
  const select = (month: string) => {
    close();
    setOpen(false);
    if (month !== value) onChange(month);
  };
  const commit = () => {
    if (draft === null) return;
    if (!draft.trim()) return close();
    const month = parseTypedPayrollMonth(draft, reference);
    if (month) select(month);
    else setInvalid(true);
  };

  return (
    <div>
      <div className="flex items-center justify-center gap-1">
        <input
          id={id}
          name={id}
          type="text"
          autoComplete="off"
          aria-label={label}
          aria-invalid={invalid}
          aria-describedby={invalid ? errorId : undefined}
          title="Gõ tháng: 12.2025, 1/2026, T12 hoặc 12. Phím ↑ ↓ để tăng giảm tháng."
          value={draft ?? value}
          onFocus={(event) => event.currentTarget.select()}
          onChange={(event) => {
            setDraft(event.target.value);
            setInvalid(false);
          }}
          onBlur={commit}
          onKeyDown={(event) => {
            if (event.key === "Enter") commit();
            else if (event.key === "Escape") close();
            else if (event.key === "ArrowUp" || event.key === "ArrowDown") {
              event.preventDefault();
              const from = (draft !== null && parseTypedPayrollMonth(draft, reference)) || value;
              select(shiftPayrollMonth(from, event.key === "ArrowUp" ? 1 : -1));
            }
          }}
          className={`w-[5.25rem] shrink-0 rounded-lg border bg-transparent px-1.5 py-1 text-center text-[0.875rem] font-bold tabular-nums transition-colors focus:outline-none focus:ring-2 ${
            invalid
              ? "border-rose-400 text-rose-700 focus:ring-rose-200"
              : "border-transparent text-foreground/70 hover:border-border focus:border-primary/40 focus:ring-primary/15"
          }`}
        />
        <Popover open={open} onOpenChange={setOpen}>
          <PopoverTrigger asChild>
            <button
              type="button"
              aria-label={`Mở lịch chọn ${label.toLowerCase()}`}
              title="Chọn từ lịch"
              className="rounded-full p-1.5 text-primary/70 transition-colors hover:bg-primary/10 hover:text-primary active:scale-[0.98]"
            >
              <CalendarIcon className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
          </PopoverTrigger>
          <PopoverContent className="w-[280px] p-4 rounded-2xl" align="end" sideOffset={6}>
            <MonthGrid value={value} onSelect={select} />
          </PopoverContent>
        </Popover>
      </div>
      {invalid && (
        <p id={errorId} role="alert" className="mt-1 whitespace-nowrap text-[0.6875rem] font-medium text-rose-700">
          Gõ dạng 12.2025
        </p>
      )}
    </div>
  );
}
