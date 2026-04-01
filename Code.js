// ====================================
// 📋 CONFIGURATION MANAGEMENT SYSTEM
// ====================================
// This system loads configuration from the "Config" sheet
// making it easy for PMs to adapt without touching code

/**
 * Loads all configuration from the Config sheet
 * @returns {Object} Complete configuration object
 */
function loadConfiguration() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let configSheet;
  
  try {
    configSheet = ss.getSheetByName("Config");
  } catch (e) {
    throw new Error("❌ Config sheet not found. Please create a 'Config' sheet with proper configuration.");
  }

  const config = {};
  
  // Read all configuration sections
  config.project = loadProjectConfig(configSheet);
  config.team = loadTeamConfig(configSheet);
  config.sheets = loadSheetsConfig(configSheet);
  config.columns = loadColumnsConfig(configSheet);
  config.filtering = loadFilteringConfig(configSheet);
  config.status = loadStatusConfig(configSheet);
  config.formatting = loadFormattingConfig(configSheet);
  config.api = loadApiConfig(configSheet);
  
  return config;
}

/**
 * Loads project-specific configuration
 */
function loadProjectConfig(sheet) {
  return {
    jiraProjectKey: getCellValue(sheet, "B3", "YOUR_PROJECT_KEY"),
    projectEndDate: getCellValue(sheet, "B4", ""),  // Було: projectYear
    jiraJqlFilter: getCellValue(sheet, "B5", "project = YOUR_PROJECT_KEY ORDER BY Rank")
  };
}

/**
 * Loads team configuration
 */
function loadTeamConfig(sheet) {
  const backendMembers = getListFromRange(sheet, "A9:A20").filter(name => name);
  const frontendMembers = getListFromRange(sheet, "B9:B20").filter(name => name);
  
  return {
    backendMembers: backendMembers.length > 0 ? backendMembers : ["BE Name Surname"],
    frontendMembers: frontendMembers.length > 0 ? frontendMembers : ["FE Name Surname"]
  };
}

/**
 * Loads sheets configuration
 */
function loadSheetsConfig(sheet) {
  return {
    projectPlan: getCellValue(sheet, "B22", "Project Plan"),
    resources: getCellValue(sheet, "B23", "Resources"),
    metadata: getCellValue(sheet, "B24", "metadata")
  };
}

/**
 * Loads column mappings configuration
 */
function loadColumnsConfig(sheet) {
  return {
    projectPlan: {
      taskName: parseInt(getCellValue(sheet, "B27", "1")),
      jiraId: parseInt(getCellValue(sheet, "B28", "2")),
      beStatus: parseInt(getCellValue(sheet, "B29", "3")),
      feStatus: parseInt(getCellValue(sheet, "B30", "4")),
      beEstimate: parseInt(getCellValue(sheet, "B31", "5")),
      feEstimate: parseInt(getCellValue(sheet, "B32", "6")),
      beActual: parseInt(getCellValue(sheet, "B33", "7")),
      feActual: parseInt(getCellValue(sheet, "B34", "8")),
      beDeviation: parseInt(getCellValue(sheet, "B35", "9")),
      feDeviation: parseInt(getCellValue(sheet, "B36", "10"))
    },
    resources: {
      monthColumn: parseInt(getCellValue(sheet, "B37", "2")),
      teamStartColumn: parseInt(getCellValue(sheet, "B38", "3")),
      teamEndColumn: parseInt(getCellValue(sheet, "B39", "10")),
      baselineStartCell: getCellValue(sheet, "B40", "Z4"),
      percentCompleteCell: getCellValue(sheet, "B41", "C25:L25")
    },
    rows: {
      dataStartRow: parseInt(getCellValue(sheet, "B44", "5")),
      headerRow: parseInt(getCellValue(sheet, "B45", "4")),
      teamNamesRow: parseInt(getCellValue(sheet, "B46", "5")),
      monthsStartRow: parseInt(getCellValue(sheet, "B47", "6")),
      maxDataRows: parseInt(getCellValue(sheet, "B48", "1000"))
    }
  };
}

/**
 * Loads filtering configuration
 */
function loadFilteringConfig(sheet) {
  const ignoredTags = getListFromRange(sheet, "A52:A62").filter(tag => tag);
  const ignoredIssueTypes = getListFromRange(sheet, "B52:B62").filter(type => type);
  const ignoredLabels = getListFromRange(sheet, "C52:C62").filter(label => label); // НОВЕ: колонка C для Labels
  
  return {
    ignoredTaskTags: ignoredTags.length > 0 ? ignoredTags : ["[ba]", "[design]", "[duplicate]", "[pm]", "[v2]", "[out of scope]"],
    ignoredIssueTypes: ignoredIssueTypes.length > 0 ? ignoredIssueTypes : ["Epic", "Bug"],
    ignoredLabels: ignoredLabels.length > 0 ? ignoredLabels : ["ba", "design", "duplicate", "pm", "v2", "out-of-scope"] // НОВЕ: ігноровані Labels
  };
}

/**
 * Loads status weights configuration
 */
function loadStatusConfig(sheet) {
  const statusWeights = {};
  const statusRange = sheet.getRange("A66:B80").getValues();
  
  for (const [status, weight] of statusRange) {
    if (status && weight !== "") {
      statusWeights[status.toString().toLowerCase()] = parseFloat(weight);
    }
  }
  
  // Default weights if none configured
  if (Object.keys(statusWeights).length === 0) {
    return {
      "backlog": 0,
      "selected for development": 0,
      "in progress": 0.5,
      "ready for test stage": 0.8,
      "stage testing": 0.8,
      "done on stage": 1,
      "done": 1
    };
  }
  
  return statusWeights;
}

/**
 * Loads formatting configuration
 */
function loadFormattingConfig(sheet) {
  return {
    deviationColors: {
      highRisk: getCellValue(sheet, "B76", "#f28b82"),
      mediumRisk: getCellValue(sheet, "B77", "#fff475"),
      lowRisk: getCellValue(sheet, "B78", "#ccff90")
    },
    deviationThresholds: {
      high: parseFloat(getCellValue(sheet, "B80", "0.5")),
      medium: parseFloat(getCellValue(sheet, "B81", "0.25"))
    },
    statusColors: loadStatusColors(sheet)
  };
}
/**
 * Loads custom status color mappings from Config sheet
 */
function loadStatusColors(sheet) {
  const statusColors = {};
  
  try {
    // Читаємо статуси та кольори з діапазону A86:B100
    const statusRange = sheet.getRange("A86:B100").getValues();
    
    for (const [status, color] of statusRange) {
      if (status && status.toString().trim() !== "" && 
          color && color.toString().trim() !== "") {
        const statusName = status.toString().trim();
        const colorCode = color.toString().trim();
        
        // Валідація формату кольору (hex)
        if (colorCode.match(/^#([0-9A-Fa-f]{6}|[0-9A-Fa-f]{3})$/)) {
          statusColors[statusName] = colorCode;
        }
      }
    }
    
    // Дефолтні кольори, якщо нічого не налаштовано
    if (Object.keys(statusColors).length === 0) {
      return {
        "Done": "#d9ead3",
        "Done on Stage": "#d9ead3"
      };
    }
    
  } catch (error) {
    console.log(`Error loading status colors: ${error.message}`);
    return {
      "Done": "#d9ead3", 
      "Done on Stage": "#d9ead3"
    };
  }
  
  return statusColors;
}

/**
 * Loads API configuration
 */
function loadApiConfig(sheet) {
  return {
    maxResultsPerRequest: parseInt(getCellValue(sheet, "B102", "250")),
    worklogBatchSize: parseInt(getCellValue(sheet, "B103", "100"))
  };
}

/**
 * Helper function to get cell value with default
 */
function getCellValue(sheet, cell, defaultValue = "") {
  try {
    const value = sheet.getRange(cell).getValue();
    return (value !== null && value !== undefined && value !== "") ? value : defaultValue;
  } catch (e) {
    console.log(`Error reading ${cell}: ${e.message}, using default: "${defaultValue}"`);
    return defaultValue;
  }
}

/**
 * Helper function to get list from range
 */
function getListFromRange(sheet, range) {
  try {
    const values = sheet.getRange(range).getValues().flat().filter(item => 
      item !== null && item !== undefined && item !== "" && item.toString().trim() !== ""
    );
    return values.map(item => item.toString().trim());
  } catch (e) {
    console.log(`Error reading range ${range}: ${e.message}`);
    return [];
  }
}

function createConfigSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let existingConfig = {};
  
  try {
    // Спочатку зберігаємо існуючі налаштування
    const existingSheet = ss.getSheetByName("Config");
    if (existingSheet) {
      existingConfig = backupExistingConfig(existingSheet);
      console.log("Existing config backed up:", Object.keys(existingConfig));
    }
  } catch (e) {
    console.log("No existing config to backup");
  }
  
  // ПОВНІСТЮ видаляємо старий Config sheet
  try {
    const existingSheet = ss.getSheetByName("Config");
    ss.deleteSheet(existingSheet);
    // Додаємо затримку для повного видалення
    Utilities.sleep(500);
  } catch (e) {
    // Sheet doesn't exist, continue
  }
  
  // Створюємо новий лист
  const configSheet = ss.insertSheet("Config");
  
  // КРИТИЧНО ВАЖЛИВО: Очищуємо ВСІ заморожені рядки/колонки
  try {
    configSheet.setFrozenRows(0);
    configSheet.setFrozenColumns(0);
    console.log("Cleared all frozen rows/columns");
  } catch (e) {
    console.log("Could not clear frozen rows/columns:", e.message);
  }
  
  // ДОДАТКОВО: Очищуємо весь лист перед налаштуванням
  try {
    configSheet.clear();
    configSheet.clearFormats();
    configSheet.clearConditionalFormatRules();
    console.log("Completely cleared new config sheet");
  } catch (e) {
    console.log("Warning: Could not completely clear sheet:", e.message);
  }
  
  // Тепер налаштовуємо template
  try {
    setupConfigTemplate(configSheet, existingConfig);
    console.log("Config template setup completed");
  } catch (e) {
    console.error("Error setting up config template:", e.message);
    throw new Error(`Failed to setup config template: ${e.message}`);
  }
  
  // Повідомляємо про результат
  try {
    if (Object.keys(existingConfig).length > 0) {
      SpreadsheetApp.getUi().alert("✅ Config sheet updated successfully!\n\n🔄 Your existing settings have been preserved.\n📝 New features added - please review configuration.");
    } else {
      SpreadsheetApp.getUi().alert("✅ Config sheet created successfully!\nPlease review and update the configuration values.");
    }
  } catch (e) {
    console.log("Config sheet created successfully (silent mode)");
  }
}

/**
 * Створює резервну копію існуючих налаштувань
 */
function backupExistingConfig(existingSheet) {
  const config = {};
  
  try {
    // Зберігаємо основні налаштування проекту
    config.jiraProjectKey = getCellValue(existingSheet, "B3");
    config.projectYear = getCellValue(existingSheet, "B4");
    config.jiraJqlFilter = getCellValue(existingSheet, "B5");
    
    // Зберігаємо команду
    config.backendMembers = getListFromRange(existingSheet, "A9:A20").filter(name => name);
    config.frontendMembers = getListFromRange(existingSheet, "B9:B20").filter(name => name);
    
    // Зберігаємо назви sheets
    config.projectPlanSheet = getCellValue(existingSheet, "B22");
    config.resourcesSheet = getCellValue(existingSheet, "B23");
    config.metadataSheet = getCellValue(existingSheet, "B24");
    
    // Зберігаємо column mappings
    const columnMappings = {};
    for (let i = 27; i <= 41; i++) {
      const key = existingSheet.getRange(`A${i}`).getValue();
      const value = existingSheet.getRange(`B${i}`).getValue();
      if (key && value) {
        columnMappings[key] = value;
      }
    }
    config.columnMappings = columnMappings;
    
    // Зберігаємо row configuration
    const rowMappings = {};
    for (let i = 44; i <= 48; i++) {
      const key = existingSheet.getRange(`A${i}`).getValue();
      const value = existingSheet.getRange(`B${i}`).getValue();
      if (key && value) {
        rowMappings[key] = value;
      }
    }
    config.rowMappings = rowMappings;
    
    // Зберігаємо filtering settings
    config.ignoredTags = getListFromRange(existingSheet, "A52:A62").filter(tag => tag);
    config.ignoredTypes = getListFromRange(existingSheet, "B52:B62").filter(type => type);
    config.ignoredLabels = getListFromRange(existingSheet, "C52:C62").filter(label => label);
    
    // Зберігаємо status weights
    const statusWeights = {};
    for (let i = 66; i <= 80; i++) {
      const status = existingSheet.getRange(`A${i}`).getValue();
      const weight = existingSheet.getRange(`B${i}`).getValue();
      if (status && weight !== "") {
        statusWeights[status] = weight;
      }
    }
    config.statusWeights = statusWeights;
    
    // Зберігаємо formatting settings
    config.highRiskColor = getCellValue(existingSheet, "B76");
    config.mediumRiskColor = getCellValue(existingSheet, "B77");
    config.lowRiskColor = getCellValue(existingSheet, "B78");
    config.highThreshold = getCellValue(existingSheet, "B80");
    config.mediumThreshold = getCellValue(existingSheet, "B81");
    
    // Зберігаємо status colors (якщо існують)
    const statusColors = {};
    try {
      for (let i = 86; i <= 100; i++) {
        const status = existingSheet.getRange(`A${i}`).getValue();
        const color = existingSheet.getRange(`B${i}`).getValue();
        if (status && color) {
          statusColors[status] = color;
        }
      }
      config.statusColors = statusColors;
    } catch (e) {
      // Status colors section might not exist in old configs
    }
    
    // Зберігаємо API settings
    try {
      config.maxResults = getCellValue(existingSheet, "B102") || getCellValue(existingSheet, "B84");
      config.worklogBatch = getCellValue(existingSheet, "B103") || getCellValue(existingSheet, "B85");
    } catch (e) {
      // Use defaults
    }
    
  } catch (error) {
    console.log("Error backing up config:", error.message);
  }
  
  return config;
}

/**
 * Sets up the configuration template with smart defaults
 */
function setupConfigTemplate(sheet, existingConfig = {}) {
  // Header
  sheet.getRange("A1").setValue("🔧 PROJECT GOVERNANCE CONFIGURATION").setFontWeight("bold").setFontSize(14);
  
  // Project Settings
  sheet.getRange("A2").setValue("📋 PROJECT SETTINGS").setFontWeight("bold").setBackground("#e1f5fe");
  sheet.getRange("A2:B2").merge();
  
  sheet.getRange("A3").setValue("Jira Project Key:");
  sheet.getRange("B3").setValue(existingConfig.jiraProjectKey || "YOUR_PROJECT_KEY"); // ЗМІНЕНО
  
  sheet.getRange("A4").setValue("Project Year:");
  sheet.getRange("B4").setValue(existingConfig.projectYear || new Date().getFullYear()); // ЗМІНЕНО
  
  sheet.getRange("A5").setValue("Jira JQL Filter:");
  sheet.getRange("B5").setValue(existingConfig.jiraJqlFilter || "project = YOUR_PROJECT_KEY ORDER BY Rank"); // ЗМІНЕНО
  
  // Team Settings
  sheet.getRange("A7").setValue("👥 TEAM CONFIGURATION").setFontWeight("bold").setBackground("#e8f5e8");
  sheet.getRange("A7:C7").merge();
  
  sheet.getRange("A8").setValue("Backend Team Members:").setFontWeight("bold");
  sheet.getRange("B8").setValue("Frontend Team Members:").setFontWeight("bold");
  
  // Smart team members - використовуємо існуючі або дефолтні
  const backendMembers = existingConfig.backendMembers && existingConfig.backendMembers.length > 0 
    ? existingConfig.backendMembers 
    : ["Backend Developer 1"]; // ЗМІНЕНО
    
  const frontendMembers = existingConfig.frontendMembers && existingConfig.frontendMembers.length > 0 
    ? existingConfig.frontendMembers 
    : ["Frontend Developer 1", "Frontend Developer 2"]; // ЗМІНЕНО
  
  for (let i = 0; i < Math.max(backendMembers.length, frontendMembers.length, 10); i++) {
    if (i < backendMembers.length) sheet.getRange(`A${9 + i}`).setValue(backendMembers[i]);
    if (i < frontendMembers.length) sheet.getRange(`B${9 + i}`).setValue(frontendMembers[i]);
  }
  
  // Sheet Names
  sheet.getRange("A21").setValue("📊 SHEET CONFIGURATION").setFontWeight("bold").setBackground("#fff3e0");
  sheet.getRange("A21:B21").merge();
  
  sheet.getRange("A22").setValue("Project Plan Sheet:");
  sheet.getRange("B22").setValue(existingConfig.projectPlanSheet || "Project Plan");
  
  sheet.getRange("A23").setValue("Resources Sheet:");
  sheet.getRange("B23").setValue(existingConfig.resourcesSheet || "Resources");
  
  sheet.getRange("A24").setValue("Metadata Sheet:");
  sheet.getRange("B24").setValue(existingConfig.metadataSheet || "metadata");
  
  // Column Mappings
  sheet.getRange("A26").setValue("🗂️ COLUMN MAPPINGS").setFontWeight("bold").setBackground("#f3e5f5");
  sheet.getRange("A26:B26").merge();
  
  const columnMappings = [
    ["Task Name Column:", existingConfig.columnMappings?.["Task Name Column:"] || "1"],
    ["Jira ID Column:", existingConfig.columnMappings?.["Jira ID Column:"] || "2"],
    ["BE Status Column:", existingConfig.columnMappings?.["BE Status Column:"] || "3"],
    ["FE Status Column:", existingConfig.columnMappings?.["FE Status Column:"] || "4"],
    ["BE Estimate Column:", existingConfig.columnMappings?.["BE Estimate Column:"] || "5"],
    ["FE Estimate Column:", existingConfig.columnMappings?.["FE Estimate Column:"] || "6"],
    ["BE Actual Column:", existingConfig.columnMappings?.["BE Actual Column:"] || "7"],
    ["FE Actual Column:", existingConfig.columnMappings?.["FE Actual Column:"] || "8"],
    ["BE Deviation Column:", existingConfig.columnMappings?.["BE Deviation Column:"] || "9"],
    ["FE Deviation Column:", existingConfig.columnMappings?.["FE Deviation Column:"] || "10"],
    ["Month Column (Resources):", existingConfig.columnMappings?.["Month Column (Resources):"] || "2"],
    ["Team Start Column:", existingConfig.columnMappings?.["Team Start Column:"] || "3"],
    ["Team End Column:", existingConfig.columnMappings?.["Team End Column:"] || "10"],
    ["Baseline Start Cell:", existingConfig.columnMappings?.["Baseline Start Cell:"] || "Z4"],
    ["Percent Complete Cell:", existingConfig.columnMappings?.["Percent Complete Cell:"] || "C25:L25"]
  ];
  
  for (let i = 0; i < columnMappings.length; i++) {
    sheet.getRange(`A${27 + i}`).setValue(columnMappings[i][0]);
    sheet.getRange(`B${27 + i}`).setValue(columnMappings[i][1]);
  }
  
  // Row Configuration
  sheet.getRange("A43").setValue("📏 ROW CONFIGURATION").setFontWeight("bold").setBackground("#ffebee");
  sheet.getRange("A43:B43").merge();
  
  const rowMappings = [
    ["Data Start Row:", existingConfig.rowMappings?.["Data Start Row:"] || "5"],
    ["Header Row:", existingConfig.rowMappings?.["Header Row:"] || "4"],
    ["Team Names Row:", existingConfig.rowMappings?.["Team Names Row:"] || "5"],
    ["Months Start Row:", existingConfig.rowMappings?.["Months Start Row:"] || "6"],
    ["Max Data Rows:", existingConfig.rowMappings?.["Max Data Rows:"] || "1000"]
  ];
  
  for (let i = 0; i < rowMappings.length; i++) {
    sheet.getRange(`A${44 + i}`).setValue(rowMappings[i][0]);
    sheet.getRange(`B${44 + i}`).setValue(rowMappings[i][1]);
  }
  
  // Filtering Configuration
  sheet.getRange("A50").setValue("🔍 FILTERING CONFIGURATION").setFontWeight("bold").setBackground("#e0f2f1");
  sheet.getRange("A50:C50").merge();
  
  sheet.getRange("A51").setValue("Ignored Task Tags:").setFontWeight("bold");
  sheet.getRange("B51").setValue("Ignored Issue Types:").setFontWeight("bold");
  sheet.getRange("C51").setValue("Ignored Labels:").setFontWeight("bold");
  
  const ignoredTags = existingConfig.ignoredTags && existingConfig.ignoredTags.length > 0 
    ? existingConfig.ignoredTags 
    : ["[ba]", "[design]", "[duplicate]", "[pm]", "[v2]", "[out of scope]"];
    
  const ignoredTypes = existingConfig.ignoredTypes && existingConfig.ignoredTypes.length > 0 
    ? existingConfig.ignoredTypes 
    : ["Epic", "Bug"];
    
  const ignoredLabels = existingConfig.ignoredLabels && existingConfig.ignoredLabels.length > 0 
    ? existingConfig.ignoredLabels 
    : ["ba", "design", "duplicate", "pm", "v2", "out-of-scope"];
  
  for (let i = 0; i < Math.max(ignoredTags.length, ignoredTypes.length, ignoredLabels.length, 10); i++) {
    if (i < ignoredTags.length) sheet.getRange(`A${52 + i}`).setValue(ignoredTags[i]);
    if (i < ignoredTypes.length) sheet.getRange(`B${52 + i}`).setValue(ignoredTypes[i]);
    if (i < ignoredLabels.length) sheet.getRange(`C${52 + i}`).setValue(ignoredLabels[i]);
  }
  
  // Status Weights
  sheet.getRange("A64").setValue("⚖️ STATUS WEIGHTS").setFontWeight("bold").setBackground("#fce4ec");
  sheet.getRange("A64:B64").merge();
  
  sheet.getRange("A65").setValue("Status Name").setFontWeight("bold");
  sheet.getRange("B65").setValue("Weight (0-1)").setFontWeight("bold");
  
  const defaultStatusWeights = [
    ["backlog", "0"],
    ["selected for development", "0"],
    ["in progress", "0.5"],
    ["ready for test stage", "0.8"],
    ["stage testing", "0.8"],
    ["done on stage", "1"],
    ["done", "1"]
  ];
  
  // Використовуємо існуючі status weights або дефолтні
  if (existingConfig.statusWeights && Object.keys(existingConfig.statusWeights).length > 0) {
    let row = 66;
    Object.entries(existingConfig.statusWeights).forEach(([status, weight]) => {
      if (row <= 80) {
        sheet.getRange(`A${row}`).setValue(status);
        sheet.getRange(`B${row}`).setValue(weight);
        row++;
      }
    });
  } else {
    for (let i = 0; i < defaultStatusWeights.length; i++) {
      sheet.getRange(`A${66 + i}`).setValue(defaultStatusWeights[i][0]);
      sheet.getRange(`B${66 + i}`).setValue(defaultStatusWeights[i][1]);
    }
  }
  
  // Formatting Configuration
  sheet.getRange("A75").setValue("🎨 FORMATTING CONFIGURATION").setFontWeight("bold").setBackground("#f1f8e9");
  sheet.getRange("A75:B75").merge();
  
  sheet.getRange("A76").setValue("High Risk Color:");
  sheet.getRange("B76").setValue(existingConfig.highRiskColor || "#f28b82").setBackground(existingConfig.highRiskColor || "#f28b82");
  
  sheet.getRange("A77").setValue("Medium Risk Color:");
  sheet.getRange("B77").setValue(existingConfig.mediumRiskColor || "#fff475").setBackground(existingConfig.mediumRiskColor || "#fff475");
  
  sheet.getRange("A78").setValue("Low Risk Color:");
  sheet.getRange("B78").setValue(existingConfig.lowRiskColor || "#ccff90").setBackground(existingConfig.lowRiskColor || "#ccff90");
  
  sheet.getRange("A80").setValue("High Threshold (%):");
  sheet.getRange("B80").setValue(existingConfig.highThreshold || "0.5");
  
  sheet.getRange("A81").setValue("Medium Threshold (%):");
  sheet.getRange("B81").setValue(existingConfig.mediumThreshold || "0.25");
  
  // Status Color Mapping Configuration
  sheet.getRange("A83").setValue("🎨 STATUS COLOR MAPPING").setFontWeight("bold").setBackground("#f3e5f5");
  sheet.getRange("A83:B83").merge();
  
  sheet.getRange("A84").setValue("Configure colors for specific statuses").setFontStyle("italic");
  sheet.getRange("A84:B84").merge();
  
  sheet.getRange("A85").setValue("Status Name").setFontWeight("bold");
  sheet.getRange("B85").setValue("Hex Color Code").setFontWeight("bold");
  
  // Default або існуючі status color mappings
  const defaultStatusColors = [
    ["Done", "#d9ead3"],
    ["Done on Stage", "#d9ead3"], 
    ["Stage Testing", "#fff2cc"],
    ["Ready for test stage", "#fff2cc"],
    ["In Progress", "#fce5cd"],
    ["Selected for Development", "#f4cccc"],
    ["Backlog", "#efefef"]
  ];
  
  if (existingConfig.statusColors && Object.keys(existingConfig.statusColors).length > 0) {
    let row = 86;
    Object.entries(existingConfig.statusColors).forEach(([status, color]) => {
      if (row <= 100) {
        sheet.getRange(`A${row}`).setValue(status);
        sheet.getRange(`B${row}`).setValue(color).setBackground(color);
        row++;
      }
    });
  } else {
    for (let i = 0; i < defaultStatusColors.length; i++) {
      const row = 86 + i;
      sheet.getRange(`A${row}`).setValue(defaultStatusColors[i][0]);
      sheet.getRange(`B${row}`).setValue(defaultStatusColors[i][1]).setBackground(defaultStatusColors[i][1]);
    }
  }
  
  // API Configuration
  sheet.getRange("A101").setValue("🔗 API CONFIGURATION").setFontWeight("bold").setBackground("#e8eaf6");
  sheet.getRange("A101:B101").merge();
  
  sheet.getRange("A102").setValue("Max Results Per Request:");
  sheet.getRange("B102").setValue(existingConfig.maxResults || "250");
  
  sheet.getRange("A103").setValue("Worklog Batch Size:");
  sheet.getRange("B103").setValue(existingConfig.worklogBatch || "100");
  
  // Auto-resize columns
  sheet.autoResizeColumns(1, 3);

  // Timeline Configuration (додати після API Configuration)
  sheet.getRange("A105").setValue("📅 CLIENT TIMELINE CONFIGURATION")
  .setFontWeight("bold").setBackground("#fce4ec");
  sheet.getRange("A105:D105").merge();

  sheet.getRange("A106").setValue("Configure project milestones and target dates for client")
  .setFontStyle("italic");
  sheet.getRange("A106:D106").merge();

// Headers
const timelineHeaders = ["Milestone Name", "Target Date", "Status", "Description"];
sheet.getRange("A107:D107").setValues([timelineHeaders])
  .setFontWeight("bold").setBackground("#f8bbd9");

// Default milestones або існуючі
const defaultMilestones = [
  ["Project Kickoff", "", "Completed", "Project initiated and team onboarded"],
  ["Requirements Complete", "", "Completed", "Requirements gathering completed"],
  ["Development Phase 1", "", "In Progress", "Core functionality development"],
  ["Testing Phase", "", "Planned", "Quality assurance and testing"],
  ["Go Live", "", "Planned", "Production deployment and launch"],
  ["", "", "", ""], // Порожні рядки для додавання
  ["", "", "", ""],
  ["", "", "", ""],
  ["", "", "", ""],
  ["", "", "", ""]
];

sheet.getRange("A108:D117").setValues(defaultMilestones);

// Форматування колонки дат з чітким форматом
sheet.getRange("B108:B117").setNumberFormat("dd/mm/yyyy");

// Додатково встановлюємо правила валідації для дат
const dateValidation = SpreadsheetApp.newDataValidation()
  .requireDate()
  .setHelpText("Введіть дату в форматі ДД/ММ/РРРР (наприклад: 15/01/2025)")
  .build();
sheet.getRange("B108:B117").setDataValidation(dateValidation);
}

/**
 * Validates the current configuration
 */
function validateConfiguration() {
  try {
    const config = loadConfiguration();
    const errors = [];
    
    // Validate project settings
    if (!config.project.jiraProjectKey) {
      errors.push("❌ Jira Project Key is missing");
    }
    
    if (!config.project.projectEndDate) {
      errors.push("❌ Project End Date is missing");
    }
    
    // Validate team settings
    if (config.team.backendMembers.length === 0 && config.team.frontendMembers.length === 0) {
      errors.push("❌ No team members configured");
    }
    
    // Validate filtering settings
    if (!config.filtering.ignoredTaskTags || config.filtering.ignoredTaskTags.length === 0) {
      errors.push("⚠️ No ignored task tags configured");
    }
    
    if (!config.filtering.ignoredLabels || config.filtering.ignoredLabels.length === 0) {
      errors.push("⚠️ No ignored labels configured");
    }
    
    // Validate sheet names
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    try {
      ss.getSheetByName(config.sheets.projectPlan);
    } catch (e) {
      errors.push(`❌ Project Plan sheet '${config.sheets.projectPlan}' not found`);
    }
    
    try {
      ss.getSheetByName(config.sheets.resources);
    } catch (e) {
      errors.push(`❌ Resources sheet '${config.sheets.resources}' not found`);
    }
    
    if (errors.length > 0) {
      SpreadsheetApp.getUi().alert("⚠️ Configuration Validation Failed:\n\n" + errors.join("\n"));
      return false;
    } else {
      SpreadsheetApp.getUi().alert("✅ Configuration is valid!");
      return true;
    }
    
  } catch (e) {
    SpreadsheetApp.getUi().alert("❌ Error validating configuration: " + e.message);
    return false;
  }
}

// ====================================
// 🔐 CREDENTIALS MANAGEMENT
// ====================================

function getCredentials() {
  const props = PropertiesService.getScriptProperties();
  const domain = props.getProperty('JIRA_DOMAIN');
  const email = props.getProperty('EMAIL');
  const token = props.getProperty('API_TOKEN');

  if (!domain || !email || !token) {
    throw new Error("Missing credentials. Please set JIRA_DOMAIN, EMAIL, and API_TOKEN in script properties.");
  }

  return { domain, email, token };
}

function testCredentials() {
  try {
    const { domain, email, token } = getCredentials();
    SpreadsheetApp.getUi().alert(`✅ Credentials are set:\nDomain: ${domain}\nEmail: ${email}`);
  } catch (e) {
    SpreadsheetApp.getUi().alert("❌ Error: " + e.message);
  }
}

// ====================================
// 🎨 UI MENU CREATION
// ====================================

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu("🛠 Jira Tools")
    .addItem("📥 Update Actual Monthly Hours", "updateActualMonthlyHoursWrapper")
    .addItem("📌 Load Tasks from Jira", "loadJiraTasks")
    .addItem("📊 Calculate % Complete", "calculatePercentCompleteScript")
    .addItem("🔄 Load Change Requests", "loadChangeRequests")
    .addSeparator()
    .addSubMenu(ui.createMenu("🎨 Status Colors")           
      .addItem("🎨 Apply Status Colors", "applyStatusFormatting")
      .addItem("📋 Show Current Configuration", "showStatusConfiguration"))
    .addSeparator()
    .addSubMenu(ui.createMenu("⚙️ Configuration")
      .addItem("🔧 Create Config Sheet", "createConfigSheet")
      .addItem("✅ Validate Configuration", "validateConfiguration")
      .addItem("🔐 Test Credentials", "testCredentials"))
    .addToUi();

  addClientDashboardMenu();
}

// ====================================
// 📊 DEVIATION CALCULATION & FORMATTING
// ====================================

function applyDeviationFormatting() {
  const config = loadConfiguration();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(config.sheets.projectPlan);

  const beColumn = String.fromCharCode(64 + config.columns.projectPlan.beDeviation);
  const feColumn = String.fromCharCode(64 + config.columns.projectPlan.feDeviation);
  
  const rangeBE = sheet.getRange(`${beColumn}${config.columns.rows.dataStartRow + 1}:${beColumn}${config.columns.rows.maxDataRows}`);
  const rangeFE = sheet.getRange(`${feColumn}${config.columns.rows.dataStartRow + 1}:${feColumn}${config.columns.rows.maxDataRows}`);

  // Clear existing formatting
  rangeBE.setBackground(null);
  rangeFE.setBackground(null);
  rangeBE.setNumberFormat("0.0%");
  rangeFE.setNumberFormat("0.0%");

  // Create conditional formatting rules
  const rules = [
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberGreaterThan(config.formatting.deviationThresholds.high)
      .setBackground(config.formatting.deviationColors.highRisk)
      .setRanges([rangeBE, rangeFE])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberBetween(config.formatting.deviationThresholds.medium, config.formatting.deviationThresholds.high)
      .setBackground(config.formatting.deviationColors.mediumRisk)
      .setRanges([rangeBE, rangeFE])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberLessThanOrEqualTo(config.formatting.deviationThresholds.medium)
      .setBackground(config.formatting.deviationColors.lowRisk)
      .setRanges([rangeBE, rangeFE])
      .build()
  ];

  // Preserve existing rules for other columns
  const existingRules = sheet.getConditionalFormatRules();
  const preservedRules = existingRules.filter(rule =>
    rule.getRanges().every(r => {
      const col = r.getA1Notation().charAt(0);
      return col !== beColumn && col !== feColumn;
    })
  );

  sheet.setConditionalFormatRules([...preservedRules, ...rules]);
}
/**
 * Застосовує колоркодінг для всіх налаштованих статусів
 */
function applyStatusFormatting() {
  const config = loadConfiguration();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(config.sheets.projectPlan);
  
  const beColumn = String.fromCharCode(64 + config.columns.projectPlan.beStatus);
  const feColumn = String.fromCharCode(64 + config.columns.projectPlan.feStatus);
  
  const rangeBE = sheet.getRange(`${beColumn}${config.columns.rows.dataStartRow + 1}:${beColumn}${config.columns.rows.maxDataRows}`);
  const rangeFE = sheet.getRange(`${feColumn}${config.columns.rows.dataStartRow + 1}:${feColumn}${config.columns.rows.maxDataRows}`);

  // Очищаємо існуюче форматування
  rangeBE.setBackground(null);
  rangeFE.setBackground(null);
  
  // Зберігаємо правила для інших колонок
  const existingRules = sheet.getConditionalFormatRules();
  const preservedRules = existingRules.filter(rule =>
    rule.getRanges().every(r => {
      const col = r.getA1Notation().charAt(0);
      return col !== beColumn && col !== feColumn;
    })
  );
  
  // Створюємо правила для кожного статусу
  const statusRules = [];
  const statusColors = config.formatting.statusColors;
  
  for (const [statusName, colorCode] of Object.entries(statusColors)) {
    const rule = SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo(statusName)
      .setBackground(colorCode)
      .setRanges([rangeBE, rangeFE])
      .build();
    
    statusRules.push(rule);
  }

  // Застосовуємо всі правила
  sheet.setConditionalFormatRules([...preservedRules, ...statusRules]);
  
  try {
    const statusCount = Object.keys(statusColors).length;
    SpreadsheetApp.getUi().alert(`✅ Status colors applied for ${statusCount} configured statuses`);
  } catch (e) {
    console.log("✅ Status colors applied");
  }
}

/**
 * Показує поточну конфігурацію статусів
 */
function showStatusConfiguration() {
  try {
    const config = loadConfiguration();
    const statusColors = config.formatting.statusColors;
    
    let message = "📊 Current Status Color Configuration:\n\n";
    
    if (Object.keys(statusColors).length === 0) {
      message += "❌ No status colors configured";
    } else {
      for (const [status, color] of Object.entries(statusColors)) {
        message += `• "${status}" -> ${color}\n`;
      }
    }
    
    message += "\nTo modify: go to Config sheet -> STATUS COLOR MAPPING section (rows 86-100)";
    
    SpreadsheetApp.getUi().alert(message);
  } catch (e) {
    SpreadsheetApp.getUi().alert("❌ Error loading status configuration: " + e.message);
  }
}

// ====================================
// 📈 WORKLOG MANAGEMENT
// ====================================

function getWorklogs(from, to, domain, email, token) {
  const config = loadConfiguration();
  const worklogs = [];
  let nextPageToken = null;

  const fromStr = from.toISOString().slice(0, 10);
  const toStr = to.toISOString().slice(0, 10);

  const jql = `project = ${config.project.jiraProjectKey} AND worklogDate >= "${fromStr}" AND worklogDate <= "${toStr}"`;

  while (true) {
    let url = `https://${domain}/rest/api/3/search/jql?jql=${encodeURIComponent(jql)}&fields=key&maxResults=${config.api.maxResultsPerRequest}`;
    if (nextPageToken) url += `&nextPageToken=${nextPageToken}`;

    const response = UrlFetchApp.fetch(url, {
      method: "get",
      headers: {
        Authorization: "Basic " + Utilities.base64Encode(email + ":" + token),
        Accept: "application/json"
      },
      muteHttpExceptions: true
    });

    const data = JSON.parse(response.getContentText());

    if (data.issues && data.issues.length > 0) {
      for (const issue of data.issues) {
        const issueKey = issue.key;
        const logs = getWorklogsForIssue(domain, email, token, issueKey);
        for (const log of logs) {
          const started = new Date(log.started);
          if (started >= from && started <= to) {
            worklogs.push({
              issueKey,
              author: log.author?.displayName || "Unknown",
              started,
              hours: (log.timeSpentSeconds || 0) / 3600
            });
          }
        }
      }
    }

    if (data.nextPageToken) {
      nextPageToken = data.nextPageToken;
    } else {
      break;
    }
  }

  return worklogs;
}

function updateActualMonthlyHoursWrapper() {
  const config = loadConfiguration();
  const { domain, email, token } = getCredentials();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(config.sheets.resources);

  // Старт — з Resources sheet (AD4)
  const baselineStart = sheet.getRange(config.columns.resources.baselineStartCell).getValue();
  if (!(baselineStart instanceof Date)) {
    throw new Error(`❌ Baseline Start (${config.columns.resources.baselineStartCell}) is not a valid date`);
  }

  // Кінець — з Config B4 (Project End Date)
  let projectEndDate = config.project.projectEndDate;
  if (!(projectEndDate instanceof Date)) {
    projectEndDate = new Date(projectEndDate);
  }
  if (isNaN(projectEndDate.getTime())) {
    throw new Error("❌ Project End Date в Config (B4) не є валідною датою");
  }

  const from = new Date(baselineStart);
  // to — кінець останнього місяця проекту
  const to = new Date(projectEndDate.getFullYear(), projectEndDate.getMonth() + 1, 0, 23, 59, 59);

  const worklogs = getWorklogs(from, to, domain, email, token);

  // Будуємо monthRowMap по форматі "January 2026"
  const monthRowMap = {};
  const monthRange = sheet.getRange(
    config.columns.rows.monthsStartRow,
    config.columns.resources.monthColumn,
    50, // читаємо більше рядків для multi-year
    1
  ).getValues().flat();

  const monthNames = ["January","February","March","April","May","June","July",
                    "August","September","October","November","December"];

for (let i = 0; i < monthRange.length; i++) {
    const cellValue = monthRange[i];
    if (cellValue) {
      let key;
      if (cellValue instanceof Date) {
        key = `${monthNames[cellValue.getMonth()]} ${cellValue.getFullYear()}`;
      } else {
        key = cellValue.toString().trim();
      }
      if (key) monthRowMap[key] = i + config.columns.rows.monthsStartRow;
    }
  }

  // Будуємо nameColMap
  const teamNames = sheet.getRange(
    config.columns.rows.teamNamesRow,
    config.columns.resources.teamStartColumn,
    1,
    config.columns.resources.teamEndColumn - config.columns.resources.teamStartColumn + 1
  ).getValues()[0];

  const nameColMap = {};
  for (let i = 0; i < teamNames.length; i++) {
    if (teamNames[i]) nameColMap[teamNames[i]] = i + config.columns.resources.teamStartColumn;
  }

  // Агрегуємо — фільтруємо по діапазону дат (без прив'язки до року)
  const summary = {};
  worklogs.forEach(log => {
    const date = log.started;
    const hours = log.hours;
    const name = log.author;

    if (!(date instanceof Date)) return;
    if (date < from || date > to) return;

    // Ключ: "September 2025"
    const monthKey = `${monthNames[date.getMonth()]} ${date.getFullYear()}`;
    const row = monthRowMap[monthKey];
    if (!row) return;

    if (!summary[row]) summary[row] = {};
    if (!summary[row][name]) summary[row][name] = 0;
    summary[row][name] += hours;
  });

  for (const row in summary) {
    for (const name in summary[row]) {
      const col = nameColMap[name];
      if (!col) continue;
      const value = Math.round(summary[row][name] * 10) / 10;
      sheet.getRange(parseInt(row), col).setValue(value);
    }
  }

  try {
    SpreadsheetApp.getUi().alert("✅ Actual Monthly Hours updated!");
  } catch (e) {
    Logger.log("✅ Actual Monthly Hours updated (silent mode)");
  }
}

function scheduledUpdateActualMonthlyHours() {
  updateActualMonthlyHoursWrapper();
}

// ====================================
// 📋 JIRA TASK LOADING
// ====================================
// Допоміжна функція для перевірки чи обробляти issue
function shouldProcessIssue(issue, config, duplicateStoryIds) {
  const issueType = issue.fields.issuetype.name;
  
  // НЕ фільтруємо Subtask через ignoredIssueTypes
  // Subtasks завжди обробляємо, якщо вони не мають інших причин для фільтрації
  if (issueType !== "Subtask" && issueType !== "Sub-task") {
    if (config.filtering.ignoredIssueTypes.includes(issueType)) {
      return false;
    }
  }
  
  const name = issue.fields.summary || '';
  const lowerName = name.toLowerCase();
  
  // Skip tasks with ignored tags
  if (config.filtering.ignoredTaskTags.some(tag => lowerName.includes(tag))) {
    console.log(`Skipping ${issue.key} due to ignored tag: ${name}`);
    return false;
  }
  
  // Skip tasks with ignored labels
  const issueLabels = issue.fields.labels || [];
  if (config.filtering.ignoredLabels.some(ignoredLabel => 
    issueLabels.some(issueLabel => 
      issueLabel.toLowerCase() === ignoredLabel.toLowerCase()
    )
  )) {
    console.log(`Skipping ${issue.key} due to ignored label`);
    return false;
  }
  
  // Skip duplicate stories
  if (issueType === "Story" && name.includes("[Duplicate]")) {
    return false;
  }
  
  // Skip subtasks of duplicate stories
  if (issue.fields.parent && duplicateStoryIds.has(issue.fields.parent.id)) {
    console.log(`Skipping subtask ${issue.key} of duplicate story`);
    return false;
  }
  
  return true;
}
function loadJiraTasks() {
  const config = loadConfiguration();
  const { domain, email, token } = getCredentials();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(config.sheets.projectPlan);

  // Clear existing data
  sheet.getRange(`A${config.columns.rows.dataStartRow}:J${config.columns.rows.maxDataRows}`).clearContent();
  sheet.getRange(`A${config.columns.rows.dataStartRow}:A${config.columns.rows.maxDataRows}`).setBackground(null);

  console.log(`🔍 Fetching issues with JQL: ${config.project.jiraJqlFilter}`);

  const allIssues = fetchAllJiraIssues(config.project.jiraJqlFilter, domain, {
    "Authorization": "Basic " + Utilities.base64Encode(email + ":" + token),
    "Accept": "application/json"
  });

  console.log(`📊 Fetched ${allIssues.length} issues from Jira`);
  
  // ДОДАНО: Якщо 0 issues - діагностика
  if (allIssues.length === 0) {
    console.log(`❌ No issues found! Check your JQL filter in Config sheet (B5)`);
    try {
      SpreadsheetApp.getUi().alert(
        `❌ No issues found!\n\n` +
        `JQL: ${config.project.jiraJqlFilter}\n\n` +
        `Possible reasons:\n` +
        `1. Wrong project key\n` +
        `2. No issues match the filter\n` +
        `3. Permission issues\n\n` +
        `Run "diagnoseLoadIssues()" function for detailed diagnostics`
      );
    } catch (e) {
      console.log("Cannot show UI alert (trigger mode)");
    }
    return;
  }

  // Створюємо мапи для організації ієрархії
  const storyMap = {};
  const subtasksByParent = {};
  const standaloneIssues = [];
  const duplicateStoryIds = new Set();
  
  // Організуємо issues за ієрархією
  for (const issue of allIssues) {
    const issueType = issue.fields.issuetype.name;
    const name = issue.fields.summary || '';
    
    const isSubtask = issueType === "Subtask" || 
                     issueType === "Sub-task" || 
                     issueType.toLowerCase() === "subtask" ||
                     issueType.toLowerCase() === "sub-task";
    
    if (issueType === "Story") {
      storyMap[issue.id] = issue;
      if (name.includes("[Duplicate]")) {
        duplicateStoryIds.add(issue.id);
      }
    } else if (isSubtask && issue.fields.parent) {
      const parentId = issue.fields.parent.id;
      if (!subtasksByParent[parentId]) {
        subtasksByParent[parentId] = [];
      }
      subtasksByParent[parentId].push(issue);
    } else {
      standaloneIssues.push(issue);
    }
  }
  
  console.log(`Organized: ${Object.keys(storyMap).length} stories with ${Object.keys(subtasksByParent).length} having subtasks`);
  console.log(`Standalone issues: ${standaloneIssues.length}`);

  let row = config.columns.rows.dataStartRow;
  let processedSubtasks = 0;

  // Обробляємо Stories з їх Subtasks
  for (const storyId in storyMap) {
    const story = storyMap[storyId];
    
    if (!shouldProcessIssue(story, config, duplicateStoryIds)) continue;
    
    const storyProcessed = processIssue(story, sheet, row, config, domain, email, token, storyMap, allIssues, false);
    if (storyProcessed) {
      row++;
      
      if (subtasksByParent[storyId]) {
        for (const subtask of subtasksByParent[storyId]) {
          if (shouldProcessIssue(subtask, config, duplicateStoryIds)) {
            const subtaskProcessed = processIssue(subtask, sheet, row, config, domain, email, token, storyMap, allIssues, true);
            if (subtaskProcessed) {
              row++;
              processedSubtasks++;
            }
          }
        }
      }
    }
  }
  
  // Обробляємо standalone issues
  for (const issue of standaloneIssues) {
    if (!shouldProcessIssue(issue, config, duplicateStoryIds)) continue;
    
    const processed = processIssue(issue, sheet, row, config, domain, email, token, storyMap, allIssues, false);
    if (processed) row++;
  }

  const totalRows = row - config.columns.rows.dataStartRow;
  console.log(`✅ Loaded ${totalRows} items, including ${processedSubtasks} subtasks`);
  
  // ВИПРАВЛЕНО: Перевіряємо перед викликом calculateDeviations
  if (totalRows > 0) {
    calculateDeviations(sheet, totalRows, config);
    applyDeviationFormatting();
    applyStatusFormatting();
  } else {
    console.log(`⚠️ No items loaded, skipping formatting`);
  }
  
  try {
    SpreadsheetApp.getUi().alert(
      `${totalRows > 0 ? '✅' : '⚠️'} Loaded ${totalRows} items\n` +
      `Including ${processedSubtasks} subtasks with hierarchy`
    );
  } catch (e) {
    console.log(`Trigger execution completed: ${totalRows} items loaded`);
  }
}

// Оновлена функція обробки issue
function processIssue(issue, sheet, row, config, domain, email, token, storyMap, allIssues, isSubtask) {
  const issueType = issue.fields.issuetype.name;
  const key = issue.key;
  const name = issue.fields.summary || '';
  const status = issue.fields.status.name;
  const estimate = (issue.fields.timetracking.originalEstimateSeconds || 0) / 3600;
  const worklogs = getWorklogsForIssue(domain, email, token, key);
  const parent = issue.fields.parent ? storyMap[issue.fields.parent.id] : null;
  
  // Calculate actual hours by team
  let beHours = 0;
  let feHours = 0;
  worklogs.forEach(log => {
    const hours = log.timeSpentSeconds / 3600;
    const author = log.author.displayName;
    if (config.team.backendMembers.includes(author)) beHours += hours;
    if (config.team.frontendMembers.includes(author)) feHours += hours;
  });
  beHours = Math.round(beHours * 10) / 10;
  feHours = Math.round(feHours * 10) / 10;
  
  // Special handling for Tasks
  if (issueType === "Task") {
    const hasTag = name.match(/\[(BE|FE)\]/i);
    const hasWorklogFromTeam = worklogs.some(log =>
      config.team.backendMembers.includes(log.author.displayName) || 
      config.team.frontendMembers.includes(log.author.displayName)
    );
    if (!hasTag && !hasWorklogFromTeam) return false;
  }
  
  const isStory = issueType === "Story";
  const storyTag = isStory ? (name.match(/\[(BE|FE)\]/i) || [])[1] : null;
  const storyTagRole = storyTag ? storyTag.toUpperCase() : null;
  
  let hasBE = true;
  let hasFE = true;
  if (isStory) {
    const subtaskRoles = getSubtaskRolesForStory(issue.id, allIssues);
    if (subtaskRoles.size > 0) {
      hasBE = subtaskRoles.has("BE");
      hasFE = subtaskRoles.has("FE");
    }
  }
  
  // ВАЖЛИВО: Додаємо префікс для subtasks
  const prefix = isSubtask ? "↳ " : "";
  const rowName = prefix + name;
  
  const actualRole = isSubtask && parent
    ? determineRole(issue, (parent.fields.summary.match(/\[(BE|FE)\]/i) || [])[1]?.toUpperCase())
    : storyTagRole;
  
  const isBE = actualRole === "BE" || (isStory && hasBE) || (issueType === "Task" && beHours > 0);
  const isFE = actualRole === "FE" || (isStory && hasFE) || (issueType === "Task" && feHours > 0);
  
  populateTaskRow(sheet, row, rowName, key, status, estimate, beHours, feHours, isBE, isFE, config);
  
  if (isStory) {
    sheet.getRange(row, config.columns.projectPlan.taskName).setFontWeight("bold");
    sheet.getRange(row, config.columns.projectPlan.taskName).setBackground("#eeeeee");
  }
  
  return true;
}

// Також оновимо функцію getSubtaskRolesForStory
function getSubtaskRolesForStory(storyId, allIssues) {
  const roles = new Set();
  for (const issue of allIssues) {
    const parentId = issue.fields.parent ? issue.fields.parent.id : null;
    if (parentId !== storyId) continue;
    
    // ВИПРАВЛЕНО: перевіряємо "Subtask"
    const issueType = issue.fields.issuetype.name;
    const isSubtask = issueType === "Subtask" || issueType === "Sub-task";
    
    if (isSubtask) {
      const name = issue.fields.summary || '';
      const tagMatch = name.match(/\[(BE|FE)\]/i);
      if (tagMatch) {
        roles.add(tagMatch[1].toUpperCase());
      }
    }
  }
  return roles;
}

function populateTaskRow(sheet, row, name, key, status, estimate, beHours, feHours, isBE, isFE, config) {
  sheet.getRange(row, config.columns.projectPlan.taskName).setValue(name);
  const { domain } = getCredentials();
sheet.getRange(row, config.columns.projectPlan.jiraId).setFormula(
  `=HYPERLINK("https://${domain}/browse/${key}", "${key}")`
);
  
  if (isBE) {
    sheet.getRange(row, config.columns.projectPlan.beStatus).setValue(status);
    sheet.getRange(row, config.columns.projectPlan.beEstimate).setValue(estimate);
    sheet.getRange(row, config.columns.projectPlan.beActual).setValue(beHours);
  }
  
  if (isFE) {
    sheet.getRange(row, config.columns.projectPlan.feStatus).setValue(status);
    sheet.getRange(row, config.columns.projectPlan.feEstimate).setValue(estimate);
    sheet.getRange(row, config.columns.projectPlan.feActual).setValue(feHours);
  }
}

function calculateDeviations(sheet, numRows, config) {
  // ВАЖЛИВО: Перевірка на пустий результат
  if (numRows <= 0) {
    console.log("⚠️ No rows to calculate deviations for");
    return;
  }
  
  const beEstimates = sheet.getRange(config.columns.rows.dataStartRow, config.columns.projectPlan.beEstimate, numRows, 1).getValues();
  const feEstimates = sheet.getRange(config.columns.rows.dataStartRow, config.columns.projectPlan.feEstimate, numRows, 1).getValues();
  const beActuals = sheet.getRange(config.columns.rows.dataStartRow, config.columns.projectPlan.beActual, numRows, 1).getValues();
  const feActuals = sheet.getRange(config.columns.rows.dataStartRow, config.columns.projectPlan.feActual, numRows, 1).getValues();
  
  const deviationBE = [];
  const deviationFE = [];

  for (let i = 0; i < numRows; i++) {
    const estBE = parseFloat(beEstimates[i][0]) || 0;
    const actBE = parseFloat(beActuals[i][0]) || 0;
    const estFE = parseFloat(feEstimates[i][0]) || 0;
    const actFE = parseFloat(feActuals[i][0]) || 0;

    const devBE = estBE ? ((actBE - estBE) / estBE) : "N/A";
    const devFE = estFE ? ((actFE - estFE) / estFE) : "N/A";

    deviationBE.push([devBE]);
    deviationFE.push([devFE]);
  }

  sheet.getRange(config.columns.rows.dataStartRow, config.columns.projectPlan.beDeviation, numRows, 1).setValues(deviationBE);
  sheet.getRange(config.columns.rows.dataStartRow, config.columns.projectPlan.feDeviation, numRows, 1).setValues(deviationFE);
  sheet.getRange(config.columns.rows.dataStartRow, config.columns.projectPlan.beDeviation, numRows, 1).setNumberFormat("0.0%");
  sheet.getRange(config.columns.rows.dataStartRow, config.columns.projectPlan.feDeviation, numRows, 1).setNumberFormat("0.0%");
}

// ====================================
// 🔍 HELPER FUNCTIONS
// ====================================

function determineRole(issue, parentTagRole) {
  const name = issue.fields.summary || '';
  const match = name.match(/\[(BE|FE)\]/i);
  if (match) {
    const role = match[1].toUpperCase();
    return (role === "BE" || role === "FE") ? role : parentTagRole;
  }
  return parentTagRole;
}

function fetchAllJiraIssues(jql, domain, headers) {
  const config = loadConfiguration();
  const allIssues = [];
  let nextPageToken = null;

  while (true) {
    let url = `https://${domain}/rest/api/3/search/jql?jql=${encodeURIComponent(jql)}&maxResults=${config.api.maxResultsPerRequest}&fields=summary,issuetype,labels,parent,status,timetracking,worklog,subtasks,created`;
    if (nextPageToken) {
      url += `&nextPageToken=${nextPageToken}`;
    }

    const response = UrlFetchApp.fetch(url, { headers });
    const data = JSON.parse(response.getContentText());

    if (data.issues && data.issues.length > 0) {
      allIssues.push(...data.issues);
    }

    if (data.nextPageToken) {
      nextPageToken = data.nextPageToken;
    } else {
      break;
    }
  }

  return allIssues;
}

function getWorklogsForIssue(domain, email, token, issueKey) {
  const url = `https://${domain}/rest/api/3/issue/${issueKey}/worklog`;
  const headers = {
    "Authorization": "Basic " + Utilities.base64Encode(email + ":" + token),
    "Accept": "application/json"
  };

  try {
    const response = UrlFetchApp.fetch(url, { headers });
    if (response.getResponseCode() !== 200) return [];
    const data = JSON.parse(response.getContentText());
    return data.worklogs || [];
  } catch (e) {
    return [];
  }
}

// ====================================
// 📊 PERCENTAGE COMPLETE CALCULATION
// ====================================

function calculatePercentCompleteScript() {
  const config = loadConfiguration();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const planSheet = ss.getSheetByName(config.sheets.projectPlan);
  const resourceSheet = ss.getSheetByName(config.sheets.resources);

  // Знаходимо останній рядок з даними замість використання maxDataRows
  const lastRow = planSheet.getLastRow();
  const actualRows = Math.max(lastRow - config.columns.rows.dataStartRow + 1, 0);
  
  if (actualRows === 0) {
    console.log("No data rows found");
    resourceSheet.getRange(config.columns.resources.percentCompleteCell.split(":")[0]).setValue(0);
    return;
  }

  // Беремо тільки рядки з даними
  const range = planSheet.getRange(
    config.columns.rows.dataStartRow, 
    config.columns.projectPlan.beStatus, 
    actualRows, 
    2
  ).getValues();

  let total = 0;
  let sum = 0;
  
  // Логування для діагностики
  const statusCount = {};

  for (let row of range) {
    for (let status of row) {
      if (!status || status === "") continue;
      
      const normalizedStatus = status.toString().toLowerCase().trim();
      
      if (config.status.hasOwnProperty(normalizedStatus)) {
        total++;
        sum += config.status[normalizedStatus];
        
        // Рахуємо кількість кожного статусу для діагностики
        statusCount[normalizedStatus] = (statusCount[normalizedStatus] || 0) + 1;
      }
    }
  }

  const percent = total > 0 ? sum / total : 0;
  
  // Логування для перевірки
  console.log("Status distribution:", statusCount);
  console.log(`Total statuses: ${total}, Sum: ${sum}, Percent: ${(percent * 100).toFixed(1)}%`);

  // Update the percentage complete in Resources sheet
  const targetRange = resourceSheet.getRange(config.columns.resources.percentCompleteCell);
  targetRange.breakApart();
  targetRange.getCell(1, 1).setValue(percent);
  targetRange.getCell(1, 1).setNumberFormat("0.0%");
  targetRange.mergeAcross();
  
  // Опціонально: показати деталі
  try {
    SpreadsheetApp.getUi().alert(
      `📊 Calculation Details:\n\n` +
      `Total status cells: ${total}\n` +
      `Weighted sum: ${sum.toFixed(2)}\n` +
      `Completion: ${(percent * 100).toFixed(1)}%\n\n` +
      `Status breakdown:\n${Object.entries(statusCount).map(([status, count]) => 
        `• ${status}: ${count} (weight: ${config.status[status]})`
      ).join('\n')}`
    );
  } catch (e) {
    // Якщо викликано через тригер
    console.log("Cannot show UI - running in trigger mode");
  }
}

// ====================================
// 📅 UTILITY FUNCTIONS
// ====================================

function getDateRangeForMonth(monthYearStr) {
  try {
    const date = new Date(`1 ${monthYearStr}`);
    if (isNaN(date.getTime())) return [null, null];
    const start = new Date(date.getFullYear(), date.getMonth(), 1);
    const end = new Date(date.getFullYear(), date.getMonth() + 1, 0);
    return [start, end];
  } catch {
    return [null, null];
  }
}
function generateProjectMonths(startDate, endDate) {
  const months = [];
  const monthNames = [
    "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December"
  ];

  const current = new Date(startDate.getFullYear(), startDate.getMonth(), 1);
  
  // Порівнюємо по року і місяцю явно, без порівняння Date об'єктів
  const endYear = endDate.getFullYear();
  const endMonth = endDate.getMonth();

  while (
    current.getFullYear() < endYear || 
    (current.getFullYear() === endYear && current.getMonth() <= endMonth)
  ) {
    months.push(`${monthNames[current.getMonth()]} ${current.getFullYear()}`);
    current.setMonth(current.getMonth() + 1);
  }

  return months;
}

// ====================================
// 📋 АВТОМАТИЗАЦІЯ CHANGE REQUESTS
// ====================================

/**
 * Завантажує Change Requests з Jira в таблицю
 */
function loadChangeRequests() {
  const config = loadConfiguration();
  const { domain, email, token } = getCredentials();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Change Requests");
  
  if (!sheet) {
    throw new Error("❌ Sheet 'Change Requests' not found");
  }

  const jql = `project = ${config.project.jiraProjectKey} AND issuetype = "Change Request" ORDER BY created DESC`;
  
  // ВИПРАВЛЕНО: Використовуємо існуючу функцію
  const changeRequests = fetchAllJiraIssues(jql, domain, {
    "Authorization": "Basic " + Utilities.base64Encode(email + ":" + token),
    "Accept": "application/json"
  });

  const existingData = sheet.getRange("D8:D1000").getValues().flat().filter(key => key);
  const existingKeys = new Set(existingData.map(key => typeof key === 'string' ? key : ''));

  let newRowsAdded = 0;

  for (const issue of changeRequests) {
    const key = issue.key;
    
    if (existingKeys.has(key)) continue;

    const emptyRow = findFirstEmptyRowForChangeRequest(sheet);
    
    addChangeRequestRow(sheet, emptyRow, issue, domain);
    newRowsAdded++;
  }

  if (newRowsAdded > 0) {
    SpreadsheetApp.getUi().alert(`✅ Додано ${newRowsAdded} нових Change Requests`);
  } else {
    SpreadsheetApp.getUi().alert("ℹ️ Нових Change Requests не знайдено");
  }
}

/**
 * Створює новий рядок для Change Request перед підсумковими рядками
 */
function findFirstEmptyRowForChangeRequest(sheet) {
  // Знаходимо рядок з "Total for approved change requests"
  const totalRowRange = sheet.getRange("A1:A50");
  const totalRowValues = totalRowRange.getValues();
  let totalRowIndex = -1;
  
  for (let i = 0; i < totalRowValues.length; i++) {
    if (totalRowValues[i][0] && totalRowValues[i][0].toString().includes("Total for approved")) {
      totalRowIndex = i + 1; // +1 тому що getValues() починається з 0
      break;
    }
  }
  
  // Якщо знайшли рядок з підсумками, вставляємо новий рядок перед ним
  if (totalRowIndex > 0) {
    sheet.insertRowBefore(totalRowIndex);
    return totalRowIndex;
  }
  
  // Якщо не знайшли підсумки, додаємо в кінець даних
  const lastRow = sheet.getLastRow();
  return lastRow + 1;
}

/**
 * Додає новий Change Request в таблицю з правильним форматуванням
 */
function addChangeRequestRow(sheet, row, issue, domain) {
  const key = issue.key;
  const summary = issue.fields.summary || '';
  const estimate = (issue.fields.timetracking.originalEstimateSeconds || 0) / 3600;
  const jiraUrl = `https://${domain}/browse/${key}`;
  
  // Отримуємо дату створення задачі
  let dateAdded = "Unknown Date";
  if (issue.fields.created) {
    const createdDate = new Date(issue.fields.created);
    if (!isNaN(createdDate.getTime())) {
      dateAdded = createdDate.toLocaleDateString('en-US', { 
        year: 'numeric', 
        month: 'long', 
        day: 'numeric' 
      });
    }
  }
  
  // Створюємо гіперпосилання з назвою задачі (екрануємо лапки)
  const cleanSummary = (summary || "No Title").replace(/"/g, '""');
  const hyperlink = `=HYPERLINK("${jiraUrl}", "${key} ${cleanSummary}")`;
  
  // Перевіряємо Confluence контент
  const { email, token } = getCredentials();
  const confluenceDescription = getConfluenceContent(key, domain, email, token);
  
  // Заповнюємо дані
  const range = sheet.getRange(row, 2, 1, 6); // Колонки B-G
  range.setValues([[
    dateAdded,                    // Date Added (колонка B)
    "Client",                     // Requested by (колонка C) 
    hyperlink,                    // Related Task (колонка D)
    confluenceDescription,        // Change description (колонка E)
    "",                          // Change reason (колонка F)
    ""                           // Original Estimate (колонка G)
  ]]);
  
  // Заповнюємо Changed Estimate (колонка H) окремо
  sheet.getRange(row, 8).setValue(estimate);
  
  // Очищуємо будь-яке форматування (включно з оранжевою заливкою)
  const fullRowRange = sheet.getRange(row, 1, 1, sheet.getLastColumn());
  fullRowRange.clearFormat();
  
  // Простий коментар з базовою інформацією
  sheet.getRange(row, 4).setNote(`Назва: ${summary}\nДодано автоматично: ${dateAdded}`);
  
  // СПОЧАТКУ копіюємо формули з попереднього рядка
  copyFormulasFromPreviousRowForChangeRequest(sheet, row);
  
  // ПОТІМ застосовуємо форматування (після копіювання формул)
  // 1. Borders для всього рядка
  fullRowRange.setBorder(true, true, true, true, true, true);
  
  // 2. Text wrapping для колонок D і E (Related Task і Change description)
  sheet.getRange(row, 4).setWrap(true);  // Related Task
  sheet.getRange(row, 5).setWrap(true);  // Change description
  
  // 3. Центрування цифр (колонки H і далі)
  const numberColumns = sheet.getRange(row, 8, 1, sheet.getLastColumn() - 7); // Від H до кінця
  numberColumns.setHorizontalAlignment('center');
  
  // 4. Форматування гіперпосилання (повторно після копіювання)
  const hyperlinkCell = sheet.getRange(row, 4);
  hyperlinkCell.setFontColor("#1155cc");
  hyperlinkCell.setFontLine('underline');
}

/**
 * Копіює формули та форматування з попереднього рядка в новий
 */
function copyFormulasFromPreviousRowForChangeRequest(sheet, targetRow) {
  if (targetRow <= 8) return; // Не копіюємо для перших рядків
  
  const previousRow = targetRow - 1;
  
  // Колонки з формулами (I до T) - колонки 9-20
  const formulaColumns = [];
  for (let col = 9; col <= 20; col++) {
    formulaColumns.push(col);
  }
  
  // Зберігаємо вже заповнені дані в цільовому рядку
  const targetRowData = sheet.getRange(targetRow, 1, 1, sheet.getLastColumn()).getValues()[0];
  
  // Копіюємо тільки формули з колонок I-T
  for (const col of formulaColumns) {
    try {
      const sourceCell = sheet.getRange(previousRow, col);
      const sourceFormula = sourceCell.getFormula();
      
      if (sourceFormula) {
        // Копіюємо формулу в цільову комірку
        sheet.getRange(targetRow, col).setFormula(sourceFormula);
      } else {
        // Якщо немає формули, копіюємо значення
        const sourceValue = sourceCell.getValue();
        if (sourceValue !== "") {
          sheet.getRange(targetRow, col).setValue(sourceValue);
        }
      }
    } catch (error) {
      console.log(`Warning: Could not copy formula from column ${col}: ${error.message}`);
    }
  }
  
  // Відновлюємо оригінальні дані в колонках A-H, але ЗБЕРІГАЄМО гіперпосилання в колонці D
  for (let col = 1; col <= 8; col++) {
    if (col === 4) {
      // Пропускаємо колонку D (Related Task) щоб зберегти гіперпосилання
      continue;
  }
  
  if (targetRowData[col - 1] !== "") {
    sheet.getRange(targetRow, col).setValue(targetRowData[col - 1]);
  }
}
  
  // Очищуємо форматування ще раз після копіювання
  const dataRange = sheet.getRange(targetRow, 1, 1, 8);
  dataRange.clearFormat();
  
  // Відновлюємо форматування тільки для гіперпосилання в колонці D
  const hyperlinkCell = sheet.getRange(targetRow, 4);
  if (hyperlinkCell.getFormula().includes("HYPERLINK")) {
    hyperlinkCell.setFontColor("#1155cc");
    hyperlinkCell.setFontLine('underline');
  }
}

/**
 * Створює новий рядок з правильним копіюванням формул
 */
function createNewTaskRow() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Change Requests");
  
  if (!sheet) {
    SpreadsheetApp.getUi().alert("❌ Sheet 'Change Requests' not found");
    return;
  }

  const emptyRow = findFirstEmptyRowForChangeRequest(sheet);
  const previousRow = emptyRow - 1;
  
  if (previousRow < 8) {
    SpreadsheetApp.getUi().alert("❌ Не знайдено попередній рядок для копіювання формул");
    return;
  }

  // Копіюємо тільки формули та базове форматування
  copyRowTemplate(sheet, previousRow, emptyRow);
  
  // Очищаємо дані, які не потрібно копіювати
  clearNonTemplateData(sheet, emptyRow);
  
  // Додаємо маркер "NEW TASK"
  sheet.getRange(emptyRow, 4).setValue("NEW TASK");
  
  SpreadsheetApp.getUi().alert(`✅ Створено новий рядок ${emptyRow} з формулами`);
}

/**
 * Копіює шаблон рядка (формули + форматування)
 */
function copyRowTemplate(sheet, sourceRow, targetRow) {
  const sourceRange = sheet.getRange(sourceRow, 1, 1, 20); // Копіюємо всі колонки
  const targetRange = sheet.getRange(targetRow, 1, 1, 20);
  
  // Копіюємо формули та форматування
  sourceRange.copyTo(targetRange, SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false);
  sourceRange.copyTo(targetRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
}

/**
 * Очищає дані, які не потрібно копіювати в новий рядок
 */
function clearNonTemplateData(sheet, row) {
  // Колонки, які потрібно очистити (дані, а не формули)
  const columnsToFlat = [
    1,  // A - # (номер)
    2,  // B - Date Added
    3,  // C - Requested by
    4,  // D - Related Task
    5,  // E - Change description (Confluence link)
    6,  // F - Change reason
    7,  // G - Original Estimate
    8,  // H - Changed Estimate
  ];
  
  columnsToFlat.forEach(col => {
    const cell = sheet.getRange(row, col);
    // Очищаємо тільки якщо немає формули
    if (!cell.getFormula()) {
      cell.clearContent();
    }
  });
}
function getConfluenceContent(issueKey, domain, email, token) {
  const url = `https://${domain}/rest/api/3/issue/${issueKey}/remotelink`;
  const headers = {
    "Authorization": "Basic " + Utilities.base64Encode(email + ":" + token),
    "Accept": "application/json"
  };

  try {
    const response = UrlFetchApp.fetch(url, { headers, muteHttpExceptions: true });
    if (response.getResponseCode() !== 200) return "No Confluence Page";

    const data = JSON.parse(response.getContentText());
    if (!Array.isArray(data)) return "No Confluence Page";

    const links = data.filter(link =>
      link.object?.url &&
      (link.object.url.includes('confluence') || link.object.url.includes('/wiki/'))
    );

    if (links.length === 0) return "No Confluence Page";
    if (links.length === 1) {
      return `=HYPERLINK("${links[0].object.url}", "${links[0].object.title || 'Confluence Page'}")`;
    }

    return links.map((link, i) =>
      `${i + 1}. ${link.object.title || 'Confluence Page'}: ${link.object.url}`
    ).join('\n');

  } catch (e) {
    console.log(`Error getting Confluence content for ${issueKey}: ${e.message}`);
    return "Check Failed";
  }
}
