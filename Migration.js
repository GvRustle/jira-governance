function migrateResourcesToMultiYear() {
  const ui = SpreadsheetApp.getUi();
  
  const confirm = ui.alert(
    "⚠️ МІГРАЦІЯ Resources Sheet",
    "Цей скрипт конвертує місяці з формату 'January' → 'January 2025'.\n\n" +
    "Всі існуючі години збережуться.\n\n" +
    "⚠️ Рекомендується спочатку зробити копію таблиці!\n\n" +
    "Продовжити?",
    ui.ButtonSet.YES_NO
  );
  
  if (confirm !== ui.Button.YES) return;

  const config = loadConfiguration();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(config.sheets.resources);

  // Читаємо Baseline Start
  const baselineStart = sheet.getRange(config.columns.resources.baselineStartCell).getValue();
  if (!(baselineStart instanceof Date) || isNaN(baselineStart.getTime())) {
    ui.alert(`❌ Baseline Start (${config.columns.resources.baselineStartCell}) не є валідною датою`);
    return;
  }

  // Читаємо Project End Date з Config B4
  const configSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Config");
  const projectEndStr = configSheet.getRange("B4").getValue().toString().trim();
  const projectEndDate = configSheet.getRange("B4").getValue();
  if (isNaN(projectEndDate.getTime())) {
    ui.alert(`❌ Не вдалося розпарсити дату "${projectEndStr}".\nФормат має бути: "September 2026"`);
    return;
  }

  const monthsStartRow = config.columns.rows.monthsStartRow;
  const monthCol = config.columns.resources.monthColumn;
  const teamStartCol = config.columns.resources.teamStartColumn;
  const teamEndCol = config.columns.resources.teamEndColumn;
  const numTeamCols = teamEndCol - teamStartCol + 1;

  // Генеруємо новий список місяців
  const newMonths = generateProjectMonths(baselineStart, projectEndDate);
  console.log(`Generated ${newMonths.length} months: ${newMonths[0]} → ${newMonths[newMonths.length - 1]}`);

  // Крок 1: Зберігаємо існуючі години (читаємо 12 рядків — дефолт)
  const existingMonths = sheet.getRange(monthsStartRow, monthCol, 12, 1).getValues().flat();
  const existingHours = sheet.getRange(monthsStartRow, teamStartCol, 12, numTeamCols).getValues();

  const savedData = {}; // { "September": [hours...] }
  for (let i = 0; i < existingMonths.length; i++) {
    const val = existingMonths[i].toString().trim();
    if (val) savedData[val] = existingHours[i];
  }
  console.log("Saved existing months:", Object.keys(savedData));

  // Крок 2: Якщо місяців більше 12 — вставляємо додаткові рядки перед PV
  if (newMonths.length > 12) {
    const extraRows = newMonths.length - 12;
    const pvRow = monthsStartRow + 12; // Рядок одразу після 12 місяців
    sheet.insertRowsBefore(pvRow, extraRows);
    console.log(`✅ Inserted ${extraRows} rows before row ${pvRow}`);
  }

  // Крок 3: Очищаємо рядки місяців
  sheet.getRange(monthsStartRow, monthCol, newMonths.length, 1 + numTeamCols).clearContent();

  // Крок 4: Записуємо нові місяці + відновлюємо години
// Додаємо Set щоб відстежувати вже використані короткі назви
const usedShortNames = new Set();

for (let i = 0; i < newMonths.length; i++) {
  const newMonthStr = newMonths[i];
  const targetRow = monthsStartRow + i;
  const shortName = newMonthStr.split(" ")[0]; // "September"

  sheet.getRange(targetRow, monthCol).setValue(newMonthStr);

  // Відновлюємо години — короткою назвою тільки один раз
  const hoursData = savedData[newMonthStr] || 
    (!usedShortNames.has(shortName) ? savedData[shortName] : null);
  
  if (hoursData) {
    sheet.getRange(targetRow, teamStartCol, 1, numTeamCols).setValues([hoursData]);
    usedShortNames.add(shortName); // Маркуємо як використане
    console.log(`✅ Restored: ${newMonthStr}`);
  } else {
    // Новий порожній рядок — копіюємо форматування з попереднього рядка
    const sourceRange = sheet.getRange(targetRow - 1, monthCol, 1, 1 + numTeamCols);
    const targetRange = sheet.getRange(targetRow, monthCol, 1, 1 + numTeamCols);
    sourceRange.copyTo(targetRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    console.log(`ℹ️ Empty (new): ${newMonthStr}`);
  }
}

  ui.alert(
    "✅ Міграція завершена!\n\n" +
    `Згенеровано ${newMonths.length} місяців:\n` +
    `${newMonths[0]} → ${newMonths[newMonths.length - 1]}\n\n` +
    (newMonths.length > 12 
      ? `⚠️ Додано ${newMonths.length - 12} нових рядків перед PV.\nОновіть формули PV/AC/EV вручну.`
      : "✅ Кількість рядків не змінилась, формули не потребують правки.")
  );
}