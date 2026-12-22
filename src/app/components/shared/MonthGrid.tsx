import { useState } from "react";
import { ChevronLeft, ChevronRight } from "lucide-react";

const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

const yearOf = (value: string) => Number(value.split(".")[1]) || new Date().getFullYear();

/** Year stepper and 12 months. Values are "MM.YYYY"; any year can be reached. */
export function MonthGrid({ value, onSelect }: { value: string; onSelect: (value: string) => void }) {
  const [year, setYear] = useState(() => yearOf(value));
  const [previousValue, setPreviousValue] = useState(value);
  if (value !== previousValue) {
    setPreviousValue(value);
    setYear(yearOf(value));
  }

  return (
    <>
      <div className="flex items-center justify-between pb-3 border-b border-slate-100 mb-3">
        <button
          type="button"
          onClick={() => setYear((current) => current - 1)}
          className="p-1.5 hover:bg-slate-100 rounded-lg text-slate-500 hover:text-slate-800 transition-colors"
          title="Năm trước"
          aria-label="Năm trước"
        >
          <ChevronLeft className="w-4 h-4" />
        </button>
        <span className="text-sm font-bold text-slate-800 tabular-nums tracking-wider" aria-live="polite">
          Năm {year}
        </span>
        <button
          type="button"
          onClick={() => setYear((current) => current + 1)}
          className="p-1.5 hover:bg-slate-100 rounded-lg text-slate-500 hover:text-slate-800 transition-colors"
          title="Năm sau"
          aria-label="Năm sau"
        >
          <ChevronRight className="w-4 h-4" />
        </button>
      </div>

      <div className="grid grid-cols-4 gap-2">
        {MONTHS.map((label, index) => {
          const month = `${String(index + 1).padStart(2, "0")}.${year}`;
          const isSelected = month === value;
          return (
            <button
              key={label}
              type="button"
              aria-label={`Tháng ${month}`}
              aria-pressed={isSelected}
              onClick={() => onSelect(month)}
              className={`py-2 rounded-xl text-center text-xs font-medium tracking-tight transition-all duration-300 ${
                isSelected
                  ? "bg-primary text-primary-foreground font-bold shadow-md shadow-primary/20 scale-105"
                  : "text-[#705850] hover:bg-primary/10 hover:text-primary hover:scale-102"
              }`}
            >
              {label}
            </button>
          );
        })}
      </div>
    </>
  );
}
