interface PivotColumnSize {
  key: string;
  preferred: number;
  minimum: number;
}

/** Fit the saved column preferences into the scroll region, down to readable widths. */
export function fitPivotColumns(columns: readonly PivotColumnSize[], viewportWidth: number) {
  const minimumWidth = columns.reduce((sum, column) => sum + column.minimum, 0);
  const preferredWidth = columns.reduce((sum, column) => sum + Math.max(column.minimum, column.preferred), 0);
  const available = viewportWidth > 0 ? Math.floor(viewportWidth) : preferredWidth;
  const width = Math.max(minimumWidth, Math.min(preferredWidth, available));
  const flexTotal = preferredWidth - minimumWidth;
  const flexBudget = width - minimumWidth;

  let cumulativeFlex = 0;
  let allocated = 0;
  const fitted = columns.map(({ key, minimum, preferred }) => {
    cumulativeFlex += Math.max(0, preferred - minimum);
    const next = flexTotal ? Math.round(cumulativeFlex / flexTotal * flexBudget) : 0;
    const columnWidth = minimum + next - allocated;
    allocated = next;
    return { key, width: columnWidth };
  });

  return { columns: fitted, width, compact: available < preferredWidth };
}
