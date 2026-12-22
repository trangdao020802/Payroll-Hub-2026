/* eslint-disable @typescript-eslint/no-explicit-any */

export interface CenterInfo {
  l07: string;
  aeCode: string;
  bus: string;
  url?: string;
}

export interface TableData {
  headers: string[];
  data: any[];
  /** Deductions only, derived for display: new rows that are not complete yet. Never saved here. */
  draftRows?: any[];
}

export interface AEConfig {
  name: string;
  bus: string;
}

export interface AutoMappingRule {
  pattern: string;
  name: string;
  bus: string;
}

export interface PivotConfig {
  headers: Record<string, string>;
  chargeCols: ChargeCol[];
}

export interface ChargeCol {
  key: string;
  code: string;
  label: string;
}

export interface TimesheetDates {
  from: string;
  to: string;
}

export interface AppData {
  TableOriginals?: import('../lib/utils/table-originals').TableOriginals;
  globalMonth?: string;
  Timesheet_InputList: any[];
  Final_AE: TableData;
  Bank_North_AE: TableData;
  Sheet1_AE: TableData;
  /** Complete Gross Pay tables saved with Batch Payment, indexed by MM.YYYY. */
  SavedGrossPayByMonth?: Record<string, TableData>;
  Hold_AE: TableData;
  Hold_AE_Source?: TableData;
  SoSanh_AE: TableData;
  AuditReport: TableData;
  BankExport: TableData;
  CustomReport: TableData;
  AE_Map: Record<string, AEConfig>;
  AE_AutoMappingRules: AutoMappingRule[];
  Ae_Global_Inputs: any[];
  PivotConfig: PivotConfig;
  Q_Staff: any[];
  Q_Salary_Scale: any[];
  /** Custom Unit Prices / Rates configured by the user */
  customSalaryRates?: Record<string, any>;
  customTypeRates?: Record<string, number>;
  /** Timesheet-owned roster. Master must never read or mutate this collection. */
  Timesheet_Roster: any[];
  /** Master-owned MKT Local roster used only by Gross Pay/Pivot Master. */
  Master_Roster: any[];
  /** Pivot-only month deletions survive rebuilds from the unchanged Master sources. */
  PivotMasterClearedMonths?: string[];
  /** Provinces typed in Pivot Master, by "MM.YYYY|BU|L07". */
  PivotProvinceOverrides?: Record<string, string>;
  Q_Cache: any[];
  Q_BonusData?: any[];
  Q_BonusSheetName?: string;
  Timesheet_Dates: TimesheetDates;
  Timesheets: any[];
  TA_Employee_Summary?: TableData;
  TA_Center_Summary?: TableData;
  Q_TeacherHours?: any[];
  Q_TeacherHoursFileName?: string;
  Timesheet_RosterFileName?: string;
  Master_RosterFileName?: string;
  Q_CheckTAsFileName?: string;
  Q_CheckTAs?: any[];
  Q_AllowedTARules?: Array<{
    id: string;
    classNameContains: string;
    studentCondition: string;
    result: number;
  }>;
  /** Persisted display reset for independently cleared Audit result tables. */
  AuditClearedTables?: Partial<Record<"main" | "detail" | "rules", boolean>>;
  updatedAt?: any;
  lastSupabaseSyncAt?: string;
  /** Prevent automatic Supabase restore after the user explicitly clears Timesheet. */
  Timesheet_SkipSupabaseRestore?: boolean;
  Timesheet_LocalClearedAt?: string;
  SavedBal_PayrollTrial?: Record<string, any>;
  SavedPeriods_HoldAdd?: Record<string, boolean>;
  SavedRows_HoldAdd?: Record<string, any[] | undefined>;
  SavedRows_HoldAdd_Meta?: Record<
    string,
    { transactionVersion: number; savedAt: string }
  >;
  TransactionActivity?: {
    generatedAt?: string;
    lastSavedAt?: string;
    editCount: number;
    saveVersion: number;
    lastAction: "generated" | "edited" | "saved";
  };
  /** Working Transaction months and verified history, both persisted with the cloud workspace. */
  TransactionMonthCache?: {
    activePeriod: string;
    months: Record<string, {table: TableData; activity?: AppData['TransactionActivity']; cloudVersionId?: string; masterDraft?: boolean}>;
    cloudMonths?: Record<string, import('../lib/transaction-history-store').TransactionVersion>;
    pendingMaster?: Record<string, {sources: import('../lib/utils/master-source-refresh').MasterSourceScope[]; refreshBatch: boolean}>;
  };
  /** Respect explicit table/page deletion until new payments are generated or a month is loaded. */
  TransactionHistoryRestoreDisabled?: boolean;
  TrialBalanceTransactionVersion?: number;
  TrialBalanceTransactionVersions?: Record<string, number>;
  TrialBalanceRefreshedAt?: string;
  ReconciliationByMonth?: Record<
    string,
    {
      actual: number;
      expected: number;
      variance: number;
      grossPayTotal: number;
      deductionsTotal: number;
      generatedAt: string;
    }
  >;
  HoldCarrySnapshots?: Record<
    string,
    {
      savedAt: string;
      eligibleCount: number;
      carriedCount: number;
      nextMonth?: string;
      /** Immutable month rows and displayed totals until Delete saved Hold. */
      rows?: TableData['data'];
      displayRows?: TableData['data'];
      displayHeaders?: string[];
      reconciliationTotals?: import('../lib/utils/reconciliation-sync').ReconciliationTotals;
    }
  >;
  ConfirmedIds_HoldAdd?: string[];
  Timesheet_RosterEditHistory?: any[];
  Timesheet_EmployeeOverrides?: Record<string, Record<string, any>>;
  Timesheet_CenterOverrides?: Record<string, Record<string, any>>;
}

export interface SalaryRate {
  ac: number;
  ad: number;
  su: number;
  ou: number;
  si: number;
  sCode: string;
}

export interface SalaryScaleDef {
  ac: number;
  ad: number;
  summer: number;
  outing: number;
  summerInstructors: number;
}
