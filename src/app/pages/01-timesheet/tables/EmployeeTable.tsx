import type { MissingTimesheetCenters } from "../../../hooks/useMissingTimesheetCenters";
import { TimesheetCenterCount, TimesheetCenterSettings } from "../components/TimesheetCenterCoverage";
/* eslint-disable @typescript-eslint/no-explicit-any */
import { DataTable } from "../../../components/DataTable";
import {
  TableInitialMark,
  TableTitleRemainder,
} from "../../../components/TableInitialMark";
import { getDynamicEmployeeColumns } from "../../../constants/timesheet-columns";
import { memo, useMemo } from "react";

interface EmployeeTableProps {
  centerCoverage: MissingTimesheetCenters;
  data: Record<string, unknown>[];
  calculatedRosterData: Record<string, unknown>[];
  onFilteredDataChange?: (data: any[]) => void;
  onCellChange?: (row: any, colKey: string, value: any) => void;
  tableRef?: any;
  onColumnFiltersChange?: (hasFilters: boolean) => void;
  showSidebar?: boolean;
  onToggleSidebar?: () => void;
  onDeleteRows?: (rows: any[]) => void;
  onAddRow?: (idx?: number, row?: any) => void;
}

const describeRowDelete = (rows: any[]) =>
  `Mọi ca làm việc của ${rows.length} dòng nhân viên này trong kỳ đang xem sẽ bị xóa khỏi Raw Data.`;

function EmployeeTableComponent({
  centerCoverage,
  data, 
  calculatedRosterData, 
  onFilteredDataChange,
  onCellChange,
  tableRef,
  onColumnFiltersChange,
  showSidebar,
  onToggleSidebar,
  onDeleteRows,
  onAddRow
}: EmployeeTableProps) {
  const columns = useMemo(() => {
    return getDynamicEmployeeColumns(calculatedRosterData as any);
  }, [calculatedRosterData]);

  const totalHours = useMemo(() => {
    return data.reduce((sum, r) => sum + (Number((r as any).totalHours ?? (r as any).workingHours) || 0), 0);
  }, [data]);

  return (
    <div className="flex-1 flex flex-col min-h-0 bg-transparent overflow-hidden">
      <div className="flex-1 flex flex-col min-h-0 overflow-hidden bg-transparent border-0">
      <div 
        className="unified-table-frame-header table-header flex items-center justify-between shrink-0 w-full min-h-[50px] px-3.5 py-2 border-b border-border bg-[var(--table-header-bg,#FAF3E8)]"
      >
        <div className="app-table-title-lockup min-w-0">
          <div className="app-table-title-line">
            {onToggleSidebar ? (
              <button
                onClick={onToggleSidebar}
                className="table-initial-toggle shrink-0 cursor-pointer transition-all active:scale-95"
                title={showSidebar ? "Ẩn Panel Sidebar" : "Hiện Panel Sidebar"}
                aria-label={showSidebar ? "Ẩn Panel Sidebar" : "Hiện Panel Sidebar"}
                aria-expanded={showSidebar}
                type="button"
              >
                <TableInitialMark label="EMPLOYEE WORKING HOURS SUMMARY" />
              </button>
            ) : (
              <TableInitialMark label="EMPLOYEE WORKING HOURS SUMMARY" className="text-primary" />
            )}
            <h3 className="font-bold uppercase tracking-wider text-primary text-[12px] leading-snug">
              <TableTitleRemainder label="EMPLOYEE WORKING HOURS SUMMARY" />
            </h3>
          </div>
          <p className="app-table-title-meta text-[10px] text-muted-foreground/80 font-medium font-sans leading-tight">
            Summary of total working hours, overtime, and task allocations per employee
          </p>
        </div>
        <div className="flex items-center gap-4">
          <TimesheetCenterCount coverage={centerCoverage} />
          <div className="flex flex-col items-end border-l border-border/60 pl-4">
            <span className="text-[9px] font-bold text-foreground/60 uppercase tracking-tighter whitespace-nowrap">TOTAL HOURS</span>
            <div className="bg-card px-2.5 py-0.5 rounded-md border border-border/60 shadow-2xs">
              <span className="text-xs font-black text-primary tracking-tight">{totalHours.toLocaleString()}h</span>
            </div>
          </div>
          <TimesheetCenterSettings coverage={centerCoverage} />
        </div>
      </div>
      <div className="flex-1 flex flex-col min-h-0 overflow-hidden">
        <DataTable
          ref={tableRef}
          columns={columns as any}
          data={data as any}
          isEditable={true}
          onCellChange={onCellChange}
          showRowNumber={true}
          selectable={false}
          onDeleteRows={onDeleteRows}
          onAddRow={onAddRow}
          describeRowDelete={describeRowDelete}
          striped={false}
          stickyHeader={true}
          storageKey="timesheet_employee"
          hideSaveStatus={true}
          className="border-none"
          
          footerClassName="bg-[var(--secondary)] text-foreground font-black border-t border-border"
          showFooter={true}
          onFilteredDataChange={onFilteredDataChange}
          onColumnFiltersChange={onColumnFiltersChange}
          autoHideZeroSumColumns={true}
        />
      </div>
      </div>
    </div>
  );
}

export const EmployeeTable = memo(EmployeeTableComponent);
