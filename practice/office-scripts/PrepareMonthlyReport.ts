/**
 * Prepare a report from the existing department-by-month summary table.
 * @param period Reporting month in YYYY-MM form, such as 2026-10.
 * @param outputSheetName Destination worksheet name, such as Report_2026_10.
 */
function main(
  workbook: ExcelScript.Workbook,
  period: string,
  outputSheetName: string
) {
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(period)) {
    throw new Error('Enter period as YYYY-MM, for example 2026-10.');
  }
  if (!/^Report_[A-Za-z0-9_]{1,20}$/.test(outputSheetName)) {
    throw new Error('Use a destination sheet name beginning Report_, followed by letters, numbers, or underscores.');
  }

  const source = workbook.getTable('tblDeptMonthly');
  if (!source) {
    throw new Error('Required table tblDeptMonthly is missing. No report was written.');
  }

  const headers = source.getColumns().map(column => column.getName());
  for (const name of ['Period', 'Department', 'RecordCount', 'Amount']) {
    if (!headers.includes(name)) {
      throw new Error(`tblDeptMonthly is missing column ${name}. No report was written.`);
    }
  }
  if (source.getRowCount() === 0) {
    throw new Error('tblDeptMonthly has no data rows. No report was written.');
  }

  const periodIndex = headers.indexOf('Period');
  const departmentIndex = headers.indexOf('Department');
  const countIndex = headers.indexOf('RecordCount');
  const amountIndex = headers.indexOf('Amount');
  const values = source.getRangeBetweenHeaderAndTotal().getValues();
  const rows: (string | number | boolean)[][] = [];

  const departments: string[] = [];
  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    if (row[periodIndex] !== period) {
      continue;
    }

    const department = row[departmentIndex];
    const count = row[countIndex];
    const amount = row[amountIndex];
    if (
      typeof department !== 'string' ||
      department.trim().length === 0 ||
      /^[=+\-@]/.test(department.trim())
    ) {
      throw new Error(`Unusable Department in matching table row ${i + 1}. No report was written.`);
    }
    if (departments.includes(department.trim().toUpperCase())) {
      throw new Error('Duplicate department in selected period. No report was written.');
    }
    departments.push(department.trim().toUpperCase());
    if (typeof count !== 'number' || !Number.isSafeInteger(count) || count < 0) {
      throw new Error(`Invalid RecordCount in matching table row ${i + 1}. No report was written.`);
    }
    if (typeof amount !== 'number' || !Number.isFinite(amount)) {
      throw new Error(`Invalid Amount in matching table row ${i + 1}. No report was written.`);
    }
    rows.push([department, count, amount]);
  }

  if (rows.length === 0) {
    throw new Error(`No rows found for ${period}. No report was written.`);
  }
  if (source.getWorksheet().getName() === outputSheetName) {
    throw new Error('The destination cannot be the source table worksheet.');
  }

  let sheet = workbook.getWorksheet(outputSheetName);
  if (sheet) {
    if (
      sheet.getRange('A1').getValue() !== 'Monthly department report' ||
      sheet.getTables().length !== 0
    ) {
      throw new Error(`Destination ${outputSheetName} is not a dedicated report sheet. No report was written.`);
    }
  } else {
    sheet = workbook.addWorksheet(outputSheetName);
  }

  const used = sheet.getUsedRange();
  if (used) {
    used.clear(ExcelScript.ClearApplyTo.all);
  }

  sheet.getRange('A1').setValue('Monthly department report');
  sheet.getRange('A2').setValue('Period');
  sheet.getRange('B2').setValue(period);
  sheet.getRange('A3').setValue('Source');
  sheet.getRange('B3').setValue('tblDeptMonthly');
  sheet.getRange('A4:C4').setValues([['Department', 'Records', 'Amount']]);
  sheet.getRangeByIndexes(4, 0, rows.length, 3).setValues(rows);

  const title = sheet.getRange('A1:C1').getFormat();
  title.getFill().setColor('#17365D');
  title.getFont().setColor('#FFFFFF');
  title.getFont().setBold(true);

  const header = sheet.getRange('A4:C4').getFormat();
  header.getFill().setColor('#D9EAF7');
  header.getFont().setBold(true);

  sheet.getRangeByIndexes(4, 1, rows.length, 1).setNumberFormat('#,##0');
  sheet.getRangeByIndexes(4, 2, rows.length, 1).setNumberFormat('#,##0.00');
  sheet.getRangeByIndexes(0, 0, rows.length + 4, 3)
    .getFormat().autofitColumns();
  sheet.activate();
  console.log(`Prepared ${rows.length} department rows for ${period} on ${outputSheetName}.`);
}
