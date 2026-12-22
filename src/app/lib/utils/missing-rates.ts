export interface MissingRate {
  employeeId: string;
  fullName: string;
  scale: string;
  type: string;
  hours: number;
}

type EmployeeRow = {
  employeeId?: string;
  fullName?: string;
  salaryScale?: string;
  _missingRates?: Record<string, number>;
};

/** Hours paid 0 because the person's salary scale has no rate for that type, one entry per person and type. */
export function collectMissingRates(employeeSummary: EmployeeRow[]): MissingRate[] {
  const found = new Map<string, MissingRate>();
  for (const row of employeeSummary) {
    for (const [type, hours] of Object.entries(row._missingRates || {})) {
      const employeeId = row.employeeId || "";
      const fullName = row.fullName || "";
      const key = `${employeeId || fullName}|${type}`;
      const entry = found.get(key);
      if (entry) entry.hours += hours;
      else found.set(key, { employeeId, fullName, scale: row.salaryScale || "", type, hours });
    }
  }
  return [...found.values()];
}
