// =================== GLOBAL CONFIGURATION VARIABLES ===================
// 🔧 CẤU HÌNH CHUNG - CHỈNH SỬA TẠI ĐÂY
const GLOBAL_CONFIG = {
  // Cấu hình vùng dữ liệu sinh viên
  STUDENT_START_ROW: 4,
  STUDENT_END_ROW_NEW: 33,
  STUDENT_END_ROW_OLD: 34,
  STUDENT_NAME_COLUMN: 2, // Cột B

  // Cấu hình vùng task headers
  TASK_HEADER_ROW: 3,
  TASK_START_COLUMN: 3, // Cột C
  TASK_END_COLUMN_NEW: 6, // Cột F cho bảng mới
  TASK_END_COLUMN_OLD: 11, // Cột K cho bảng cũ

  // Cấu hình vùng kết quả
  RESULT_START_ROW: 37,
  RESULT_COLUMNS: {
    date: 1,
    name: 2,
    task: 3,
    time: 4,
    day: 5,
    status: 6,
  },

  // Vùng xóa khi reset
  CLEAR_RANGE_NEW: "C4:F33",
  CLEAR_RANGE_OLD: "C4:K34",
  CLEAR_OUTPUT_RANGE: "A36:H200", // Mở rộng để chứa text output

  // Cấu hình spacing giữa các bảng
  TABLE_SPACING: 3, // Số dòng trống giữa các bảng
  COLUMNS_PER_TABLE: 6, // Số cột mỗi bảng

  // Cấu hình Text Output
  TEXT_OUTPUT_COLUMN: 8, // Cột H cho text output
  TEXT_OUTPUT_ENABLED: true,
};

// 🕐 CẤU HÌNH THỜI GIAN CHO BẢNG MỚI
const NEW_SHEET_TIME_RULES = {
  3: "7h45", // C3 - 7h45
  4: "Sau điểm danh", // D3 - Sau điểm danh
  5: "7h45", // E3 - 7h45
  6: "Sau giờ học trực", // F3 - Sau giờ học trực
};

// 🕐 CẤU HÌNH THỜI GIAN CHO BẢNG CŨ
const OLD_SHEET_TIME_RULES = {
  3: "9h30",
  4: "9h30",
  6: "9h30", // C3, D3, F3
  5: "9h40", // E3
  7: "10h15", // G3
  8: "10h10",
  9: "10h10",
  10: "10h10", // H3, I3, J3
  11: "Sau giờ học trực", // K3
};

// 📊 CẤU HÌNH TRẠNG THÁI
const NEW_SHEET_STATUS_RULE = "Sáng trực lại"; // Tất cả task cùng status
const OLD_SHEET_STATUS_RULES = {
  3: "Không trực lại",
  4: "Không trực lại",
  5: "Không trực lại",
  6: "Không trực lại",
  7: "Trực lại",
  8: "Trực lại",
  9: "Trực lại",
  10: "Trực lại",
  11: "Trực lại",
};

// 📅 MAPPING NGÀY TRONG TUẦN
const DAY_MAPPING = {
  "Chủ nhật": 0,
  "Chủ Nhật": 0,
  CN: 0,
  "Thứ 2": 1,
  "Thứ hai": 1,
  T2: 1,
  "Thứ 3": 2,
  "Thứ ba": 2,
  T3: 2,
  "Thứ 4": 3,
  "Thứ tư": 3,
  T4: 3,
  "Thứ 5": 4,
  "Thứ năm": 4,
  T5: 4,
  "Thứ 6": 5,
  "Thứ sáu": 5,
  T6: 5,
  "Thứ 7": 6,
  "Thứ bảy": 6,
  T7: 6,
};

const DAY_NAMES = ["Chủ nhật", "Thứ 2", "Thứ 3", "Thứ 4", "Thứ 5", "Thứ 6", "Thứ 7"];

// 🎨 CẤU HÌNH ĐỊNH DẠNG BẢNG
const TABLE_FORMATTING = {
  HEADER_BACKGROUND: "#4A90E2",
  HEADER_FONT_COLOR: "white",
  ALTERNATE_ROW_COLOR: "#F8F9FA",
  BORDER_STYLE: true,
  TEXT_OUTPUT_BACKGROUND: "#FFF9C4",
  TEXT_OUTPUT_BORDER_COLOR: "#FF9800",
};

// 🔄 CẤU HÌNH AUTO-UPDATE
const AUTO_UPDATE_CONFIG = {
  TRIGGER_FUNCTION_NAME: "onEdit",
  ENABLE_AUTO_UPDATE: true,
};

// =================== CONFIGURATION SYSTEM ===================
function getSheetConfig() {
  const sheet = SpreadsheetApp.getActiveSheet();
  const sheetName = sheet.getName();
  console.log("📄 Sheet hiện tại:", sheetName);

  // CẤU HÌNH CHO BẢNG MỚI
  const newSheetConfig = {
    studentStartRow: GLOBAL_CONFIG.STUDENT_START_ROW,
    studentEndRow: GLOBAL_CONFIG.STUDENT_END_ROW_NEW,
    nameColumn: GLOBAL_CONFIG.STUDENT_NAME_COLUMN,
    taskHeaderRow: GLOBAL_CONFIG.TASK_HEADER_ROW,
    taskStartColumn: GLOBAL_CONFIG.TASK_START_COLUMN,
    taskEndColumn: GLOBAL_CONFIG.TASK_END_COLUMN_NEW,
    resultStartRow: GLOBAL_CONFIG.RESULT_START_ROW,
    resultColumns: GLOBAL_CONFIG.RESULT_COLUMNS,
    clearRange: GLOBAL_CONFIG.CLEAR_RANGE_NEW,
    timeRules: NEW_SHEET_TIME_RULES,
    statusRule: NEW_SHEET_STATUS_RULE,
  };

  // CẤU HÌNH CHO BẢNG CŨ
  const oldSheetConfig = {
    studentStartRow: GLOBAL_CONFIG.STUDENT_START_ROW,
    studentEndRow: GLOBAL_CONFIG.STUDENT_END_ROW_OLD,
    nameColumn: GLOBAL_CONFIG.STUDENT_NAME_COLUMN,
    taskHeaderRow: GLOBAL_CONFIG.TASK_HEADER_ROW,
    taskStartColumn: GLOBAL_CONFIG.TASK_START_COLUMN,
    taskEndColumn: GLOBAL_CONFIG.TASK_END_COLUMN_OLD,
    resultStartRow: GLOBAL_CONFIG.RESULT_START_ROW,
    resultColumns: GLOBAL_CONFIG.RESULT_COLUMNS,
    clearRange: GLOBAL_CONFIG.CLEAR_RANGE_OLD,
    timeRules: OLD_SHEET_TIME_RULES,
    statusRules: OLD_SHEET_STATUS_RULES,
  };
  console.log("📄 Sheet hiện tại:", `"${sheetName}"`);
  console.log("📏 Độ dài tên:", sheetName.length);
  console.log("🔍 So sánh 'Trực Bảng':", sheetName === "Trực Bảng");
  console.log("🔍 So sánh 'Trực Tổng':", sheetName === "Trực Tổng");
  if (sheetName === "Trực Bảng") {
    console.log("🎯 Đang ở BẢNG MỚI - áp dụng cấu hình đơn giản");
    return newSheetConfig;
  } else if (sheetName === "Trực Tổng") {
    console.log("🎯 Đang ở BẢNG CŨ - áp dụng cấu hình phức tạp");
    return oldSheetConfig;
  } else {
    console.log(`⚠️ Không nhận diện được sheet: ${sheetName} → mặc định dùng BẢNG CŨ`);
    return oldSheetConfig;
  }
}
function debugAllSheets() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const allSheets = spreadsheet.getSheets();
  const activeSheet = SpreadsheetApp.getActiveSheet();

  console.log("=== THÔNG TIN TẤT CẢ SHEETS ===");
  allSheets.forEach((sheet, index) => {
    console.log(`Sheet ${index}: "${sheet.getName()}"`);
  });

  console.log("=== SHEET HIỆN TẠI ===");
  console.log(`Active sheet: "${activeSheet.getName()}"`);
  console.log(`Index: ${activeSheet.getIndex()}`);
}
// =================== MAIN FUNCTIONS ===================
function updateDutySchedule() {
  console.log("=== BẮT ĐẦU updateDutySchedule ===");
  const sheet = SpreadsheetApp.getActiveSheet();
  const CONFIG = getSheetConfig();

  console.log("📋 Config được áp dụng:", JSON.stringify(CONFIG, null, 2));

  // Lấy tasks từ header
  const taskHeaders = sheet
    .getRange(CONFIG.taskHeaderRow, CONFIG.taskStartColumn, 1, CONFIG.taskEndColumn - CONFIG.taskStartColumn + 1)
    .getValues()[0];
  const TASKS = taskHeaders.filter((task) => task && task.toString().trim() !== "");

  // Tạo TASK_TIMES và TASK_STATUS dựa trên config
  const TASK_TIMES = {};
  const TASK_STATUS = {};

  taskHeaders.forEach((taskName, index) => {
    if (!taskName || taskName.toString().trim() === "") return;

    const columnIndex = CONFIG.taskStartColumn + index;

    // Áp dụng quy tắc thời gian
    TASK_TIMES[taskName] = CONFIG.timeRules[columnIndex] || "9h00";

    // Áp dụng quy tắc status
    if (CONFIG.statusRule) {
      TASK_STATUS[taskName] = CONFIG.statusRule;
    } else if (CONFIG.statusRules) {
      TASK_STATUS[taskName] = CONFIG.statusRules[columnIndex] || "Không xác định";
    }
  });

  console.log("📝 Tasks:", TASKS);
  console.log("⏰ Task Times:", TASK_TIMES);
  console.log("📊 Task Status:", TASK_STATUS);

  // Lấy dữ liệu sinh viên
  const studentData = sheet
    .getRange(
      CONFIG.studentStartRow,
      CONFIG.nameColumn,
      CONFIG.studentEndRow - CONFIG.studentStartRow + 1,
      CONFIG.taskEndColumn - CONFIG.nameColumn + 1
    )
    .getValues();

  console.log("👥 Dữ liệu sinh viên:", studentData.length, "dòng");

  // Xử lý và xuất kết quả theo từng ngày
  const dutyList = processDutyData(studentData, TASKS, TASK_TIMES, TASK_STATUS);

  // Chỉ lấy những công việc có người trực
  const activeDutyList = dutyList.filter((duty) => duty.name && duty.name.trim() !== "");

  outputDutyTablesByDay(sheet, activeDutyList, CONFIG);

  console.log("=== HOÀN TẤT updateDutySchedule ===");
}

// =================== AUTO-TRIGGER SYSTEM ===================
function onEdit(e) {
  if (!AUTO_UPDATE_CONFIG.ENABLE_AUTO_UPDATE) return;

  const sheet = e.source.getActiveSheet();
  const range = e.range;
  const CONFIG = getSheetConfig();

  // Kiểm tra thay đổi trong vùng input
  const isInInputRange =
    (range.getRow() >= CONFIG.studentStartRow &&
      range.getRow() <= CONFIG.studentEndRow &&
      range.getColumn() >= CONFIG.nameColumn &&
      range.getColumn() <= CONFIG.taskEndColumn) ||
    (range.getRow() === CONFIG.taskHeaderRow && range.getColumn() >= CONFIG.taskStartColumn && range.getColumn() <= CONFIG.taskEndColumn);

  if (isInInputRange) {
    console.log("🔄 Phát hiện thay đổi trong vùng input, tự động cập nhật...");
    updateDutySchedule();
  }
}

function setupAutoUpdate() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach((trigger) => {
    if (trigger.getHandlerFunction() === AUTO_UPDATE_CONFIG.TRIGGER_FUNCTION_NAME) {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger(AUTO_UPDATE_CONFIG.TRIGGER_FUNCTION_NAME).onEdit().create();
  console.log("✅ Đã cài đặt auto-update thành công!");
}

// =================== DATE & TIME CALCULATION ===================
function calculateDutyDate(selectedDay, taskName, taskTimes) {
  const today = new Date();
  const currentDay = today.getDay();

  const targetDay = DAY_MAPPING[selectedDay.toString().trim()];

  if (targetDay === undefined) {
    console.log("⚠️ Không nhận diện được thứ:", selectedDay);
    return { date: today, time: taskTimes[taskName] || "9h00" };
  }

  let daysToAdd = targetDay - currentDay;
  if (daysToAdd <= 0) daysToAdd += 7;

  const dutyDate = new Date(today);
  dutyDate.setDate(today.getDate() + daysToAdd);

  // Xử lý thời gian đặc biệt
  let dutyTime = taskTimes[taskName] || "9h00";
  if (taskTimes[taskName] === "Sau giờ học trực") {
    if (targetDay === 2 || targetDay === 5 || targetDay === 0) {
      dutyTime = "9h30";
    } else if (targetDay === 1 || targetDay === 3 || targetDay === 4 || targetDay === 6) {
      dutyTime = "9h45";
    }
  }

  return { date: dutyDate, time: dutyTime };
}

function getDayOfWeek(date) {
  return DAY_NAMES[date.getDay()];
}

// =================== DATA PROCESSING ===================
function processDutyData(data, tasks, taskTimes, taskStatus) {
  const dutyList = [];

  data.forEach((row, rowIndex) => {
    const studentName = row[0];
    if (!studentName || studentName.trim() === "") return;

    tasks.forEach((taskName, taskIndex) => {
      const cellValue = row[1 + taskIndex];
      if (!cellValue) return;

      let dutyDate, dutyTime;
      const selectedDay = cellValue.toString().trim();

      if (selectedDay.match(/(Chủ nhật|Chủ Nhật|CN|Thứ [2-7]|T[2-7])/i)) {
        const result = calculateDutyDate(selectedDay, taskName, taskTimes);
        dutyDate = result.date;
        dutyTime = result.time;
      } else {
        const today = new Date();
        dutyDate = new Date(today);
        dutyDate.setDate(today.getDate() + rowIndex);
        dutyTime = taskTimes[taskName] || "9h00";
      }

      dutyList.push({
        date: Utilities.formatDate(dutyDate, Session.getScriptTimeZone(), "dd/MM/yyyy"),
        name: studentName,
        task: taskName,
        time: dutyTime,
        day: getDayOfWeek(dutyDate),
        dayIndex: dutyDate.getDay(),
        status: taskStatus[taskName] || "Không xác định",
      });
    });
  });

  return dutyList.sort((a, b) => new Date(a.date.split("/").reverse().join("-")) - new Date(b.date.split("/").reverse().join("-")));
}

// =================== NEW OUTPUT SYSTEM - SEPARATE TABLES BY DAY ===================
function outputDutyTablesByDay(sheet, dutyList, config) {
  console.log("📤 Bắt đầu xuất kết quả theo từng ngày...");

  // Xóa vùng output cũ
  sheet.getRange(GLOBAL_CONFIG.CLEAR_OUTPUT_RANGE).clear();

  if (dutyList.length === 0) {
    console.log("ℹ️ Không có dữ liệu để xuất.");
    return;
  }

  // Nhóm dữ liệu theo ngày trong tuần
  const dutyByDay = {};
  DAY_NAMES.forEach((day) => {
    dutyByDay[day] = [];
  });

  dutyList.forEach((duty) => {
    dutyByDay[duty.day].push(duty);
  });

  // Tính toán vị trí cho từng bảng
  let currentRow = config.resultStartRow;
  const tablesInfo = [];

  DAY_NAMES.forEach((dayName, dayIndex) => {
    const dayDuties = dutyByDay[dayName];
    if (dayDuties.length === 0) return;

    // Tạo bảng cho ngày này
    const tableInfo = createDayTable(sheet, dayName, dayDuties, currentRow);
    tablesInfo.push(tableInfo);

    // Cập nhật vị trí cho bảng tiếp theo
    currentRow = tableInfo.nextRow + GLOBAL_CONFIG.TABLE_SPACING;
  });

  console.log("✅ Xuất dữ liệu thành công:", tablesInfo.length, "bảng");
  console.log("📊 Chi tiết các bảng:", tablesInfo);
}

function createDayTable(sheet, dayName, duties, startRow) {
  // Header của bảng
  const headers = ["NGÀY", "HỌ TÊN", "CÔNG VIỆC", "THỜI GIAN", "THỨ", "TRẠNG THÁI"];
  const dayHeader = `--- ${dayName.toUpperCase()} (${duties.length} nhiệm vụ) ----`;

  // Tạo tiêu đề ngày
  const dayHeaderRange = sheet.getRange(startRow, 1, 1, GLOBAL_CONFIG.COLUMNS_PER_TABLE);
  dayHeaderRange.setValue(dayHeader).setFontWeight("bold").setFontSize(12).setBackground("#E8F4FD").setHorizontalAlignment("center").merge();

  // Tạo header cột
  const headerRange = sheet.getRange(startRow + 1, 1, 1, GLOBAL_CONFIG.COLUMNS_PER_TABLE);
  headerRange
    .setValues([headers])
    .setFontWeight("bold")
    .setBackground(TABLE_FORMATTING.HEADER_BACKGROUND)
    .setFontColor(TABLE_FORMATTING.HEADER_FONT_COLOR)
    .setHorizontalAlignment("center");

  // Xuất dữ liệu
  const outputData = duties.map((duty) => [duty.date, duty.name, duty.task, duty.time, duty.day, duty.status]);

  const dataStartRow = startRow + 2;
  sheet.getRange(dataStartRow, 1, outputData.length, GLOBAL_CONFIG.COLUMNS_PER_TABLE).setValues(outputData);

  // Định dạng bảng
  formatDayTable(sheet, startRow, outputData.length + 2, GLOBAL_CONFIG.COLUMNS_PER_TABLE);

  const tableEndRow = dataStartRow + outputData.length - 1;
  let nextRow = tableEndRow + 1;

  // Tạo Text Output nếu được bật (đặt xuống dưới bảng)
  if (GLOBAL_CONFIG.TEXT_OUTPUT_ENABLED) {
    nextRow = createTextOutput(sheet, dayName, duties, tableEndRow + 1);
  }

  return {
    dayName: dayName,
    startRow: startRow,
    endRow: tableEndRow,
    nextRow: nextRow,
    recordCount: duties.length,
  };
}

// =================== MODIFIED OUTPUT SYSTEM - WITH FIXED ROW HEIGHTS ===================
function outputDutyTablesByDay(sheet, dutyList, config) {
  console.log("📤 Bắt đầu xuất kết quả theo từng ngày...");

  // Xóa vùng output cũ
  sheet.getRange(GLOBAL_CONFIG.CLEAR_OUTPUT_RANGE).clear();

  if (dutyList.length === 0) {
    console.log("ℹ️ Không có dữ liệu để xuất.");
    return;
  }

  // Nhóm dữ liệu theo ngày trong tuần
  const dutyByDay = {};
  DAY_NAMES.forEach((day) => {
    dutyByDay[day] = [];
  });

  dutyList.forEach((duty) => {
    dutyByDay[duty.day].push(duty);
  });

  // Tính toán vị trí cho từng bảng
  let currentRow = config.resultStartRow;
  const tablesInfo = [];

  DAY_NAMES.forEach((dayName, dayIndex) => {
    const dayDuties = dutyByDay[dayName];
    if (dayDuties.length === 0) return;

    // Tạo bảng cho ngày này
    const tableInfo = createDayTable(sheet, dayName, dayDuties, currentRow);
    tablesInfo.push(tableInfo);

    // Cập nhật vị trí cho bảng tiếp theo
    currentRow = tableInfo.nextRow + GLOBAL_CONFIG.TABLE_SPACING;
  });

  console.log("✅ Xuất dữ liệu thành công:", tablesInfo.length, "bảng");
  console.log("📊 Chi tiết các bảng:", tablesInfo);
}

function createDayTable(sheet, dayName, duties, startRow) {
  // Header của bảng
  const headers = ["NGÀY", "HỌ TÊN", "CÔNG VIỆC", "THỜI GIAN", "THỨ", "TRẠNG THÁI"];
  const dayHeader = `--- ${dayName.toUpperCase()} (${duties.length} nhiệm vụ) ----`;

  // Tạo tiêu đề ngày
  const dayHeaderRange = sheet.getRange(startRow, 1, 1, GLOBAL_CONFIG.COLUMNS_PER_TABLE);
  dayHeaderRange.setValue(dayHeader).setFontWeight("bold").setFontSize(12).setBackground("#E8F4FD").setHorizontalAlignment("center").merge();

  // *** ĐẶT CHIỀU CAO MẶC ĐỊNH CHO TIÊU ĐỀ NGÀY ***
  sheet.setRowHeight(startRow, 25);

  // Tạo header cột
  const headerRange = sheet.getRange(startRow + 1, 1, 1, GLOBAL_CONFIG.COLUMNS_PER_TABLE);
  headerRange
    .setValues([headers])
    .setFontWeight("bold")
    .setBackground(TABLE_FORMATTING.HEADER_BACKGROUND)
    .setFontColor(TABLE_FORMATTING.HEADER_FONT_COLOR)
    .setHorizontalAlignment("center");

  // *** ĐẶT CHIỀU CAO MẶC ĐỊNH CHO HEADER ***
  sheet.setRowHeight(startRow + 1, 25);

  // Xuất dữ liệu
  const outputData = duties.map((duty) => [duty.date, duty.name, duty.task, duty.time, duty.day, duty.status]);

  const dataStartRow = startRow + 2;
  sheet.getRange(dataStartRow, 1, outputData.length, GLOBAL_CONFIG.COLUMNS_PER_TABLE).setValues(outputData);

  // *** ĐẶT CHIỀU CAO MẶC ĐỊNH CHO TẤT CẢ CÁC DÒNG DỮ LIỆU ***
  for (let i = 0; i < outputData.length; i++) {
    sheet.setRowHeight(dataStartRow + i, 21); // Chiều cao mặc định cho dòng dữ liệu
  }

  // Định dạng bảng
  formatDayTable(sheet, startRow, outputData.length + 2, GLOBAL_CONFIG.COLUMNS_PER_TABLE);

  const tableEndRow = dataStartRow + outputData.length - 1;
  let nextRow = tableEndRow + 1;

  // Tạo Text Output nếu được bật (đặt xuống dưới bảng)
  if (GLOBAL_CONFIG.TEXT_OUTPUT_ENABLED) {
    nextRow = createTextOutput(sheet, dayName, duties, tableEndRow + 1);
  }

  return {
    dayName: dayName,
    startRow: startRow,
    endRow: tableEndRow,
    nextRow: nextRow,
    recordCount: duties.length,
  };
}

function createTextOutput(sheet, dayName, duties, textStartRow) {
  // Lấy ngày từ duty đầu tiên (vì tất cả cùng ngày)
  const dutyDate = duties.length > 0 ? duties[0].date : "";

  // Tạo text output cho ngày này với ngày chỉ xuất hiện một lần
  let textOutput = `📅 ${dayName.toUpperCase()}`;
  if (dutyDate) {
    textOutput += ` (${dutyDate})\n`;
  }
  textOutput += `═══════════════════════════════════\n`;

  duties.forEach((duty, index) => {
    textOutput += `${index + 1}. ${duty.name} - ${duty.task}\n`;
    textOutput += `   ⏰ ${duty.time} | 📊 ${duty.status}\n`;
    if (index < duties.length - 1) {
      textOutput += `\n`;
    }
  });

  textOutput += `═══════════════════════════════════`;

  // Tạo header cho text output
  const textHeaderRange = sheet.getRange(textStartRow, 1, 1, GLOBAL_CONFIG.COLUMNS_PER_TABLE);
  textHeaderRange
    .setValue(`📝 TEXT OUTPUT - ${dayName.toUpperCase()}`)
    .setFontWeight("bold")
    .setFontSize(11)
    .setBackground("#FFF9C4")
    .setHorizontalAlignment("center")
    .merge();

  // *** ĐẶT CHIỀU CAO MẶC ĐỊNH CHO HEADER TEXT OUTPUT ***
  sheet.setRowHeight(textStartRow, 25);

  // Đặt text vào ô bên dưới header
  const textOutputRange = sheet.getRange(textStartRow + 1, 1, 1, GLOBAL_CONFIG.COLUMNS_PER_TABLE);
  textOutputRange
    .setValue(textOutput)
    .setWrap(true)
    .setVerticalAlignment("top")
    .setBackground(TABLE_FORMATTING.TEXT_OUTPUT_BACKGROUND)
    .setBorder(true, true, true, true, false, false, TABLE_FORMATTING.TEXT_OUTPUT_BORDER_COLOR, SpreadsheetApp.BorderStyle.SOLID)
    .setFontFamily("Courier New")
    .setFontSize(10)
    .merge();

  // *** TÍNH TOÁN VÀ ĐẶT CHIỀU CAO CHO TEXT OUTPUT ***
  const estimatedLines = textOutput.split("\n").length;
  const minHeight = 100; // Chiều cao tối thiểu
  const lineHeight = 16; // Chiều cao mỗi dòng text
  const padding = 20; // Padding cho ô
  const calculatedHeight = Math.max(minHeight, estimatedLines * lineHeight + padding);

  sheet.setRowHeight(textStartRow + 1, calculatedHeight);

  console.log(`📝 Tạo text output cho ${dayName}: ${duties.length} nhiệm vụ tại dòng ${textStartRow} (Chiều cao: ${calculatedHeight}px)`);

  // Trả về dòng tiếp theo sau text output
  return textStartRow + 2;
}

function formatDayTable(sheet, startRow, numRows, numCols) {
  const totalRange = sheet.getRange(startRow, 1, numRows, numCols);

  // Border cho toàn bộ bảng
  if (TABLE_FORMATTING.BORDER_STYLE) {
    totalRange.setBorder(true, true, true, true, true, true);
  }

  // Màu xen kẽ cho các dòng dữ liệu (bỏ qua header và tiêu đề)
  for (let i = 2; i < numRows; i++) {
    // Bắt đầu từ dòng 2 (sau tiêu đề và header)
    const rowRange = sheet.getRange(startRow + i, 1, 1, numCols);
    if ((i - 2) % 2 === 0) {
      // i-2 vì bỏ qua 2 dòng đầu
      rowRange.setBackground(TABLE_FORMATTING.ALTERNATE_ROW_COLOR);
    }

    // *** ĐẢM BẢO CHIỀU CAO MẶC ĐỊNH CHO MỖI DÒNG DỮ LIỆU ***
    // (Đã được set trong createDayTable, nhưng đảm bảo thêm ở đây)
    if (sheet.getRowHeight(startRow + i) > 30) {
      // Nếu chiều cao > 30px thì reset
      sheet.setRowHeight(startRow + i, 21);
    }
  }

  // Căn giữa một số cột
  const dataStartRow = startRow + 2;
  const dataRows = numRows - 2;
  if (dataRows > 0) {
    sheet.getRange(dataStartRow, 1, dataRows, 1).setHorizontalAlignment("center"); // Ngày
    sheet.getRange(dataStartRow, 4, dataRows, 1).setHorizontalAlignment("center"); // Thời gian
    sheet.getRange(dataStartRow, 5, dataRows, 1).setHorizontalAlignment("center"); // Thứ
  }

  // Tự động điều chỉnh độ rộng cột (nhưng giữ chiều cao cố định)
  for (let i = 1; i <= numCols; i++) {
    sheet.autoResizeColumn(i);
  }
}

function formatDayTable(sheet, startRow, numRows, numCols) {
  const totalRange = sheet.getRange(startRow, 1, numRows, numCols);

  // Border cho toàn bộ bảng
  if (TABLE_FORMATTING.BORDER_STYLE) {
    totalRange.setBorder(true, true, true, true, true, true);
  }

  // Màu xen kẽ cho các dòng dữ liệu (bỏ qua header và tiêu đề)
  for (let i = 2; i < numRows; i++) {
    // Bắt đầu từ dòng 2 (sau tiêu đề và header)
    const rowRange = sheet.getRange(startRow + i, 1, 1, numCols);
    if ((i - 2) % 2 === 0) {
      // i-2 vì bỏ qua 2 dòng đầu
      rowRange.setBackground(TABLE_FORMATTING.ALTERNATE_ROW_COLOR);
    }
  }

  // Căn giữa một số cột
  const dataStartRow = startRow + 2;
  const dataRows = numRows - 2;
  if (dataRows > 0) {
    sheet.getRange(dataStartRow, 1, dataRows, 1).setHorizontalAlignment("center"); // Ngày
    sheet.getRange(dataStartRow, 4, dataRows, 1).setHorizontalAlignment("center"); // Thời gian
    sheet.getRange(dataStartRow, 5, dataRows, 1).setHorizontalAlignment("center"); // Thứ
  }

  // Tự động điều chỉnh độ rộng cột
  for (let i = 1; i <= numCols; i++) {
    sheet.autoResizeColumn(i);
  }
}

// =================== TEXT OUTPUT UTILITIES ===================
function toggleTextOutput() {
  GLOBAL_CONFIG.TEXT_OUTPUT_ENABLED = !GLOBAL_CONFIG.TEXT_OUTPUT_ENABLED;
  console.log("📝 Text Output:", GLOBAL_CONFIG.TEXT_OUTPUT_ENABLED ? "BẬT" : "TẮT");

  // Cập nhật lại bảng
  updateDutySchedule();
}

function copyTextOutputByDay(dayName) {
  const sheet = SpreadsheetApp.getActiveSheet();

  // Tìm text output của ngày được chỉ định
  const lastRow = sheet.getLastRow();
  for (let i = GLOBAL_CONFIG.RESULT_START_ROW; i <= lastRow; i++) {
    const cellValue = sheet.getRange(i, 1).getValue();
    if (cellValue && cellValue.toString().includes(`TEXT OUTPUT - ${dayName.toUpperCase()}`)) {
      // Lấy nội dung text từ dòng tiếp theo
      const textContent = sheet
        .getRange(i + 1, 1)
        .getValue()
        .toString();
      console.log(`📋 Text output cho ${dayName}:`);
      console.log(textContent);
      return textContent;
    }
  }

  console.log(`⚠️ Không tìm thấy text output cho ${dayName}`);
  return null;
}

function getAllTextOutputs() {
  const sheet = SpreadsheetApp.getActiveSheet();
  const allTexts = [];

  const lastRow = sheet.getLastRow();
  for (let i = GLOBAL_CONFIG.RESULT_START_ROW; i <= lastRow; i++) {
    const cellValue = sheet.getRange(i, 1).getValue();
    if (cellValue && cellValue.toString().includes("TEXT OUTPUT -")) {
      // Lấy nội dung text từ dòng tiếp theo
      const textContent = sheet.getRange(i + 1, 1).getValue();
      if (textContent && textContent.toString().trim() !== "") {
        allTexts.push(textContent.toString());
      }
    }
  }

  const combinedText = allTexts.join("\n\n" + "=".repeat(60) + "\n\n");
  console.log("📋 Tất cả text outputs:");
  console.log(combinedText);
  return combinedText;
}

// =================== RESET FUNCTION ===================
// =================== IMPROVED RESET FUNCTIONS ===================

// Hàm reset chung với khả năng chọn sheet
function resetDutyTable(targetSheetName = null) {
  console.log("🗑️ === Reset Duty Table ===");

  let sheet;
  let CONFIG;

  if (targetSheetName) {
    // Nếu có chỉ định tên sheet
    sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(targetSheetName);
    if (!sheet) {
      console.log(`❌ KHÔNG TÌM THẤY sheet '${targetSheetName}'`);
      console.log("📋 Các sheet có sẵn:");
      const allSheets = SpreadsheetApp.getActiveSpreadsheet().getSheets();
      allSheets.forEach((s, i) => console.log(`   ${i}: "${s.getName()}"`));
      return;
    }
  } else {
    // Nếu không chỉ định, dùng active sheet
    sheet = SpreadsheetApp.getActiveSheet();
  }

  const actualSheetName = sheet.getName();
  console.log(`📄 Đang reset sheet: "${actualSheetName}"`);

  // Xác định config dựa trên tên sheet thực tế
  if (actualSheetName === "Trực Bảng") {
    CONFIG = {
      clearRange: GLOBAL_CONFIG.CLEAR_RANGE_NEW,
      type: "BẢNG MỚI",
    };
  } else if (actualSheetName === "Trực Tổng") {
    CONFIG = {
      clearRange: GLOBAL_CONFIG.CLEAR_RANGE_OLD,
      type: "BẢNG CŨ",
    };
  } else {
    console.log(`⚠️ Sheet không được nhận diện: "${actualSheetName}" → dùng config BẢNG CŨ`);
    CONFIG = {
      clearRange: GLOBAL_CONFIG.CLEAR_RANGE_OLD,
      type: "BẢNG KHÔNG XÁC ĐỊNH (dùng config cũ)",
    };
  }

  console.log(`🎯 Loại bảng: ${CONFIG.type}`);

  // Thực hiện reset
  try {
    sheet.getRange(CONFIG.clearRange).clear();
    sheet.getRange(GLOBAL_CONFIG.CLEAR_OUTPUT_RANGE).clear();

    console.log("✅ Reset thành công!");
    console.log(`   - Sheet: "${actualSheetName}"`);
    console.log(`   - Vùng input: ${CONFIG.clearRange}`);
    console.log(`   - Vùng output: ${GLOBAL_CONFIG.CLEAR_OUTPUT_RANGE}`);
  } catch (error) {
    console.log("❌ Lỗi khi reset:");
    console.log(error.toString());
  }
}

// Hàm reset riêng cho bảng mới
function resetBangMoi() {
  console.log("🆕 === Reset BẢNG MỚI ===");
  resetDutyTable("Trực Bảng");
}

// Hàm reset riêng cho bảng cũ
function resetBangCu() {
  console.log("🔄 === Reset BẢNG CŨ ===");
  resetDutyTable("Trực Tổng");
}

// Hàm reset tất cả các bảng
function resetAllTables() {
  console.log("🗑️ === Reset TẤT CẢ BẢNG ===");

  resetDutyTable("Trực Bảng");
  console.log("─".repeat(50));
  resetDutyTable("Trực Tổng");

  console.log("✅ Đã reset tất cả bảng!");
}

// Hàm kiểm tra trạng thái tất cả sheet
function checkAllSheetsStatus() {
  console.log("📊 === KIỂM TRA TRẠNG THÁI TẤT CẢ SHEET ===");

  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const allSheets = spreadsheet.getSheets();
  const activeSheet = SpreadsheetApp.getActiveSheet();

  console.log(`📁 Tổng số sheet: ${allSheets.length}`);
  console.log(`🎯 Active sheet: "${activeSheet.getName()}" (Index: ${activeSheet.getIndex()})`);
  console.log("📋 Chi tiết tất cả sheet:");

  allSheets.forEach((sheet, index) => {
    const name = sheet.getName();
    const isActive = sheet.getName() === activeSheet.getName();
    const sheetType = name === "Trực Bảng" ? "BẢNG MỚI" : name === "Trực Tổng" ? "BẢNG CŨ" : "KHÔNG XÁC ĐỊNH";

    console.log(`   ${index}: "${name}" ${isActive ? "← ACTIVE" : ""} [${sheetType}]`);
  });

  console.log("✅ Kiểm tra hoàn tất!");
}

// =================== UTILITY FUNCTIONS ===================
function checkSheetType() {
  const config = getSheetConfig();
  console.log("🔍 Loại bảng hiện tại:", config.clearRange);
  console.log("📊 Cấu hình áp dụng:", JSON.stringify(config, null, 2));
}

function testConfig() {
  console.log("🧪 === Test Configuration ===");
  checkSheetType();

  console.log("🔧 GLOBAL_CONFIG:", JSON.stringify(GLOBAL_CONFIG, null, 2));
  console.log("🕐 NEW_SHEET_TIME_RULES:", NEW_SHEET_TIME_RULES);
  console.log("🕐 OLD_SHEET_TIME_RULES:", OLD_SHEET_TIME_RULES);
  console.log("📅 DAY_MAPPING:", DAY_MAPPING);

  console.log("✅ Test hoàn tất!");
}

// =================== ADDITIONAL UTILITY FUNCTIONS ===================
function toggleAutoUpdate() {
  AUTO_UPDATE_CONFIG.ENABLE_AUTO_UPDATE = !AUTO_UPDATE_CONFIG.ENABLE_AUTO_UPDATE;
  console.log("🔄 Auto-update:", AUTO_UPDATE_CONFIG.ENABLE_AUTO_UPDATE ? "BẬT" : "TẮT");
}

function getDutyStatistics() {
  const sheet = SpreadsheetApp.getActiveSheet();
  const CONFIG = getSheetConfig();

  const studentData = sheet
    .getRange(
      CONFIG.studentStartRow,
      CONFIG.nameColumn,
      CONFIG.studentEndRow - CONFIG.studentStartRow + 1,
      CONFIG.taskEndColumn - CONFIG.nameColumn + 1
    )
    .getValues();

  const stats = {
    totalStudents: 0,
    totalTasks: 0,
    activeTasks: 0, // Nhiệm vụ có người trực
    dutyByDay: {},
  };

  DAY_NAMES.forEach((day) => {
    stats.dutyByDay[day] = 0;
  });

  studentData.forEach((row) => {
    const studentName = row[0];
    if (!studentName || studentName.trim() === "") return;

    stats.totalStudents++;

    for (let i = 1; i < row.length; i++) {
      const cellValue = row[i];
      if (!cellValue) continue;

      stats.totalTasks++;
      stats.activeTasks++; // Chỉ đếm những task có người trực

      const selectedDay = cellValue.toString().trim();

      // Tìm ngày tương ứng
      for (const [dayName, dayIndex] of Object.entries(DAY_MAPPING)) {
        if (selectedDay.includes(dayName)) {
          const fullDayName = DAY_NAMES[dayIndex];
          if (stats.dutyByDay[fullDayName] !== undefined) {
            stats.dutyByDay[fullDayName]++;
          }
          break;
        }
      }
    }
  });

  console.log("📊 Thống kê nhiệm vụ:", stats);
  return stats;
}
