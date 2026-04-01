function resetForNewProject() {
  const ui = SpreadsheetApp.getUi();
  
  const confirm = ui.alert(
    "⚠️ СКИДАННЯ ДЛЯ НОВОГО ПРОЕКТУ",
    "Це видалить:\n" +
    "• Всі дані з вкладки Project Plan\n" +
    "• Всі фактичні години з Resources\n" +
    "• Всі дані з Change Requests\n" +
    "• Вкладку Config\n\n" +
    "⚠️ Зроби копію таблиці перед цим!\n\n" +
    "Продовжити?",
    ui.ButtonSet.YES_NO
  );
  
  if (confirm !== ui.Button.YES) return;

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. Видаляємо Config sheet
  try {
    const configSheet = ss.getSheetByName("Config");
    if (configSheet) ss.deleteSheet(configSheet);
  } catch (e) {
    console.log("Config sheet not found, skipping");
  }

  // 2. Очищаємо Project Plan (рядки з 3 і нижче, зберігаємо заголовки)
  try {
    const planSheet = ss.getSheetByName("Project Plan");
    if (planSheet) {
      planSheet.getRange("A5:J1000").clearContent();
      planSheet.getRange("A5:J1000").setBackground(null);
    }
  } catch (e) {
    console.log("Project Plan not found, skipping");
  }

  // 3. Очищаємо фактичні години в Resources (зберігаємо структуру і PV)
  try {
    const resourcesSheet = ss.getSheetByName("Resources");
    if (resourcesSheet) {
      // Очищаємо тільки колонки з фактичними годинами (C:L, рядки 6-20)
      resourcesSheet.getRange("C6:L20").clearContent();
    }
  } catch (e) {
    console.log("Resources not found, skipping");
  }

  // 4. Очищаємо Change Requests (рядки з 8, зберігаємо заголовки)
  try {
    const crSheet = ss.getSheetByName("Change Requests");
    if (crSheet) {
      crSheet.getRange("A8:Z100").clearContent();
    }
  } catch (e) {
    console.log("Change Requests not found, skipping");
  }

  ui.alert(
    "✅ Готово!\n\n" +
    "Наступний крок:\n" +
    "Jira Tools → Configuration → Create Config Sheet\n" +
    "і заповни налаштування свого проекту."
  );
}