import { useState } from "react";
import { Popover, PopoverContent, PopoverTrigger } from "../ui/popover";
import { CalendarIcon } from "lucide-react";
import { MonthGrid } from "./MonthGrid";

interface MonthPickerProps {
  value: string; // Format: "MM.YYYY"
  onChange: (value: string) => void;
  align?: "start" | "center" | "end";
}

export function MonthPicker({ value, onChange, align = "end" }: MonthPickerProps) {
  const [open, setOpen] = useState(false);

  // Extract month from current selection
  const selectedMonthNum = value ? value.split(".")[0] : "";
  const selectedYearNum = value ? value.split(".")[1] : "";

  const handleSelectMonth = (month: string) => {
    onChange(month);
    setOpen(false);
  };

  const handleThisMonth = () => {
    const now = new Date();
    const mm = String(now.getMonth() + 1).padStart(2, "0");
    onChange(`${mm}.${now.getFullYear()}`);
    setOpen(false);
  };

  return (
    <Popover open={open} onOpenChange={setOpen}>
      <PopoverTrigger asChild>
        <button
          id="customMonthPickerTrigger"
          className="flex items-center gap-2 hover:bg-white/30 p-1.5 rounded-lg transition-all text-slate-800 text-xs font-semibold cursor-pointer relative group"
          style={{ fontFamily: "var(--font-main)" }}
        >
          <CalendarIcon className="w-4 h-4" style={{ color: "#a83e66" }} />
          <span
            className="tracking-wide"
            style={{ color: "#d67295", fontFamily: "var(--font-main)" }}
          >
            {value ? `${selectedMonthNum}/${selectedYearNum}` : "Chọn tháng"}
          </span>
        </button>
      </PopoverTrigger>
      <PopoverContent
        className="w-[280px] p-4 bg-popover dark:bg-[var(--card)] opacity-100 rounded-2xl shadow-xl border border-slate-200/80 z-[9999]"
        align={align}
        sideOffset={6}
      >
        <MonthGrid value={value} onSelect={handleSelectMonth} />

        {/* Footer shortcuts */}
        <div className="flex items-center justify-end mt-4 pt-3 border-t border-slate-100">
          <button
            onClick={handleThisMonth}
            className="text-[11px] font-bold uppercase tracking-wider text-sky-600 hover:text-sky-700 transition-colors py-1 px-2.5 rounded-lg hover:bg-sky-50"
          >
            Tháng này
          </button>
        </div>
      </PopoverContent>
    </Popover>
  );
}
