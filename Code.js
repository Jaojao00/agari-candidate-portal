// =================================================================
// CẤU HÌNH DOANH NGHIỆP & CƠ SỞ DỮ LIỆU CỦA BẠN
// =================================================================
const COMPANY_NAME = "CÔNG TY TNHH AGARI";
const HR_EMAIL = "tainguyenhr.dev@gmail.com";
const SPREADSHEET_ID = "1Y1yxepri5X6CTUFbgERo8fuACwhbd7nsA68MaNOASvs"; // File Sheet của bạn
const TARGET_SHEET_NAME = "HỒ SƠ ỨNG VIÊN (ONLINE)"; // Tên Tab tự động tạo trong file
const UPLOAD_FOLDER_NAME = "AGARI_Ho_So_Ung_Vien";   // Thư mục lưu ảnh trên Google Drive
const MAX_EDIT_COUNT = 5;                            // Giới hạn số lần chỉnh sửa tối đa cho mỗi CCCD
const EDIT_COOLDOWN_SECONDS = 60;                    // Thời gian chờ giữa mỗi lần chỉnh sửa (giây)

const SHEET_HEADERS = [
  "Thời gian nộp", "Mã nhân viên", "ID HRM (CCCD)", "Họ tên VN - có dấu",
  "Họ tên EN - không dấu", "Giới tính", "Ngày sinh", "Tháng sinh", "Năm sinh",
  "Ngày tháng năm sinh", "Quốc tịch", "Dân tộc", "Điện thoại (Thuê bao chính chủ)",
  "Số CCCD", "Ngày cấp CCCD", "Nơi cấp CCCD", "Địa chỉ thường trú ( theo địa sát nhập mới )",
  "Email", "Link Ảnh CCCD Mặt trước", "Link Ảnh CCCD Mặt sau",
  "Link Ảnh SMS xác minh thuê bao chính chủ", "Ảnh VneID Định danh mức 2",
  "Ảnh Chủ hộ VneID", "Ảnh VneID thể hiện mối quan hệ",
  "Số tài khoản", "Chủ tài khoản EN - không dấu", "Tên ngân hàng",
  "Địa chỉ thường trú ghi đúng như trên căn cước",
  "Số lần chỉnh sửa"
];

/**
 * 1. HÀM TẠO SẴN TAB TRÊN GOOGLE SHEET
 */
function initSheet() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  ensureSheetReady(ss);
  Logger.log("Tab " + TARGET_SHEET_NAME + " đã sẵn sàng!");
}

/**
 * Đảm bảo Tab tồn tại và đủ 29 cột tiêu đề (A -> AC)
 */
function ensureSheetReady(ss) {
  let sheet = ss.getSheetByName(TARGET_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(TARGET_SHEET_NAME, 0);
    setupSheetHeader(sheet);
  } else if (sheet.getLastRow() === 0) {
    setupSheetHeader(sheet);
  } else {
    if (sheet.getRange(1, 28).getValue() === "") {
      sheet.getRange(1, 28).setValue("Địa chỉ thường trú ghi đúng như trên căn cước")
        .setFontWeight("bold").setBackground("#0f766e").setFontColor("#ffffff");
    }
    if (sheet.getRange(1, 29).getValue() === "") {
      sheet.getRange(1, 29).setValue("Số lần chỉnh sửa")
        .setFontWeight("bold").setBackground("#0f766e").setFontColor("#ffffff");
    }
    if (sheet.getRange(1, 17).getValue() === "Địa chỉ thường trú (theo CCCD) Mới") {
      sheet.getRange(1, 17).setValue("Địa chỉ thường trú ( theo địa sát nhập mới )");
    }
  }
  return sheet;
}

/**
 * 2. HIỂN THỊ GIAO DIỆN WEB CHO NGƯỜI LAO ĐỘNG
 */
function doGet() {
  return HtmlService.createTemplateFromFile("Index")
    .evaluate()
    .setTitle("CÔNG TY TNHH AGARI - Hồ Sơ Nhân Sự")
    .addMetaTag("viewport", "width=device-width, initial-scale=1")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * TIẾP NHẬN DỮ LIỆU POST TỪ VERCEL WEB APP
 * Hỗ trợ action: "create" (mặc định), "lookup", "upload_image", "update"
 */
function doPost(e) {
  try {
    let formData;
    if (e.postData && e.postData.contents) {
      formData = JSON.parse(e.postData.contents);
    } else {
      formData = e.parameter || {};
    }

    const action = (formData.action || "create").toString().trim().toLowerCase();
    let result;
    if (action === "lookup") {
      result = lookupCandidateByCccd(formData.cccd);
    } else if (action === "upload_image") {
      result = uploadSingleCandidateImage(formData);
    } else if (action === "update") {
      result = updateCandidateForm(formData);
    } else {
      result = submitCandidateForm(formData);
    }

    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ success: false, message: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * TẢI LÊN 1 ẢNH ĐƠN LẺ LÊN GOOGLE DRIVE (TỐI ƯU CHO MẠNG YẾU / ZALO / IPHONE)
 */
function uploadSingleCandidateImage(formData) {
  try {
    if (!formData || !formData.fileData || !formData.fileData.base64) {
      return {
        success: false,
        message: "Thiếu dữ liệu ảnh để tải lên."
      };
    }

    const safePrefix = String(formData.prefix || "IMG").replace(/[^a-zA-Z0-9_]/g, "");
    const cccdNorm = normalizeInputCccd(formData.cccd) || "TEMP";
    const tsTag = Utilities.formatDate(new Date(), "GMT+7", "yyyyMMdd_HHmmss");
    const fileName = formData.isUpdate
      ? `${safePrefix}_${cccdNorm}_CapNhat_${tsTag}`
      : `${safePrefix}_${cccdNorm}`;

    const folder = getOrCreateFolder(UPLOAD_FOLDER_NAME);
    const fileUrl = saveBase64File(formData.fileData, fileName, folder);

    if (typeof fileUrl === "string" && /^https:\/\//i.test(fileUrl)) {
      return { success: true, url: fileUrl };
    }
    return {
      success: false,
      message: fileUrl || "Không thể lưu ảnh lên Google Drive."
    };
  } catch (error) {
    return {
      success: false,
      message: "Lỗi khi tải ảnh lên Drive: " + error.toString()
    };
  }
}

// =================================================================
// CÁC HÀM TIỆN ÍCH CHUẨN HÓA & TÌM KIẾM CCCD
// =================================================================
function normalizeInputCccd(val) {
  return String(val || "").replace(/^'/, "").replace(/\D/g, "").trim();
}

function normalizeSheetCccd(rawVal, displayVal) {
  let s = String(displayVal || rawVal || "").replace(/^'/, "").replace(/\D/g, "").trim();
  if (s.length >= 9 && s.length < 12) {
    // Khôi phục số 0 ở đầu nếu Google Sheets lỡ lưu dạng số
    s = s.padStart(12, "0");
  }
  return s;
}

function cleanDisplayText(displayVal, rawVal) {
  const s = (displayVal !== undefined && displayVal !== null && displayVal !== "")
    ? String(displayVal)
    : String(rawVal || "");
  return s.replace(/^'/, "").trim();
}

function formatDateForInput(rawVal, displayVal) {
  if (rawVal instanceof Date && !isNaN(rawVal.getTime())) {
    return Utilities.formatDate(rawVal, "GMT+7", "yyyy-MM-dd");
  }
  const s = cleanDisplayText(displayVal, rawVal);
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) {
    return s;
  }
  const dmy = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (dmy) {
    return dmy[3] + "-" + dmy[2].padStart(2, "0") + "-" + dmy[1].padStart(2, "0");
  }
  return s;
}

function formatSubmitTime(rawVal, displayVal) {
  if (rawVal instanceof Date && !isNaN(rawVal.getTime())) {
    return Utilities.formatDate(rawVal, "GMT+7", "dd/MM/yyyy HH:mm:ss");
  }
  return cleanDisplayText(displayVal, rawVal);
}

function splitDobParts(dobStr) {
  let day = "", month = "", year = "";
  if (dobStr) {
    const parts = String(dobStr).split("-");
    if (parts.length === 3) {
      year = parts[0];
      month = parts[1];
      day = parts[2];
    }
  }
  return { day: day, month: month, year: year };
}

/**
 * Tìm dòng ứng viên theo Số CCCD (ưu tiên bản mới nhất nếu trước đây từng có dòng trùng)
 */
function findCandidateRowByCccd(sheet, targetCccd) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2 || !targetCccd) return null;

  const numRows = lastRow - 1;
  const numCols = Math.max(sheet.getLastColumn(), SHEET_HEADERS.length);
  const dataRange = sheet.getRange(2, 1, numRows, numCols);
  const rawValues = dataRange.getValues();
  const displayValues = dataRange.getDisplayValues();

  // Quét từ dòng mới nhất lên trên
  for (let i = rawValues.length - 1; i >= 0; i--) {
    const cccdCol = normalizeSheetCccd(rawValues[i][13], displayValues[i][13]); // Cột N (index 13)
    const idHrmCol = normalizeSheetCccd(rawValues[i][2], displayValues[i][2]);  // Cột C (index 2)
    if (cccdCol === targetCccd || idHrmCol === targetCccd) {
      return {
        rowIndex: i + 2,
        rawRow: rawValues[i],
        displayRow: displayValues[i]
      };
    }
  }
  return null;
}

function getEditMetaForCccd(rawRow, cccdNorm) {
  const parsedCount = parseInt(rawRow[28], 10);
  const editCount = (!isNaN(parsedCount) && parsedCount > 0) ? parsedCount : 0;
  const remainingEdits = Math.max(0, MAX_EDIT_COUNT - editCount);

  const props = PropertiesService.getScriptProperties();
  const lastEditMs = parseInt(props.getProperty("LAST_EDIT_MS_" + cccdNorm) || "0", 10) || 0;
  let cooldownRemaining = 0;

  if (editCount > 0 && remainingEdits > 0 && lastEditMs > 0) {
    const elapsedMs = Date.now() - lastEditMs;
    const cooldownMs = EDIT_COOLDOWN_SECONDS * 1000;
    if (elapsedMs < cooldownMs) {
      cooldownRemaining = Math.ceil((cooldownMs - elapsedMs) / 1000);
    }
  }

  return {
    editCount: editCount,
    maxEdits: MAX_EDIT_COUNT,
    remainingEdits: remainingEdits,
    cooldownSeconds: EDIT_COOLDOWN_SECONDS,
    cooldownRemaining: cooldownRemaining
  };
}

function buildRowArray(formData, submitTime, links, editCount) {
  const dobParts = splitDobParts(formData.dob);
  const cccdNorm = normalizeInputCccd(formData.cccd);
  const idHrmNorm = String(formData.idHrm || cccdNorm).replace(/^'/, "").trim();

  return [
    submitTime,
    formData.maNv || "",
    "'" + idHrmNorm,
    formData.hoTenVn || "",
    formData.hoTenEn || "",
    formData.gioiTinh || "",
    dobParts.day,
    dobParts.month,
    dobParts.year,
    formData.dob || "",
    formData.quocTich || "Việt Nam",
    formData.danToc || "",
    "'" + String(formData.dienThoai || "").replace(/^'/, "").trim(),
    "'" + cccdNorm,
    formData.ngayCapCccd || "",
    formData.noiCapCccd || "",
    formData.diaChiThuongTru || "",
    formData.email || "",
    links.front,
    links.back,
    links.sms,
    links.vneid,
    links.chuHo,
    links.quanHe,
    "'" + String(formData.soTaiKhoan || "").replace(/^'/, "").trim(),
    formData.chuTaiKhoan || "",
    formData.tenNganHang || "",
    formData.diaChiThuongTruNganHang || "",
    editCount || 0
  ];
}

// =================================================================
// 3. TRA CỨU HỒ SƠ THEO SỐ CCCD
// =================================================================
function lookupCandidateByCccd(cccdInput) {
  try {
    const targetCccd = normalizeInputCccd(cccdInput);
    if (!/^\d{12}$/.test(targetCccd)) {
      return {
        success: false,
        message: "Vui lòng nhập đúng 12 chữ số CCCD để tra cứu."
      };
    }

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ensureSheetReady(ss);
    const found = findCandidateRowByCccd(sheet, targetCccd);

    if (!found) {
      return {
        success: true,
        found: false,
        message: `Không tìm thấy hồ sơ nào với số CCCD ${targetCccd}. Vui lòng kiểm tra lại hoặc chọn "Nộp hồ sơ mới".`
      };
    }

    const raw = found.rawRow;
    const disp = found.displayRow;
    const cccdValue = normalizeSheetCccd(raw[13], disp[13]) || targetCccd;
    const idHrmValue = normalizeSheetCccd(raw[2], disp[2]) || cleanDisplayText(disp[2], raw[2]) || cccdValue;

    return {
      success: true,
      found: true,
      rowIndex: found.rowIndex,
      editMeta: getEditMetaForCccd(raw, cccdValue),
      data: {
        submitTime: formatSubmitTime(raw[0], disp[0]),
        maNv: cleanDisplayText(disp[1], raw[1]),
        idHrm: idHrmValue,
        hoTenVn: cleanDisplayText(disp[3], raw[3]),
        hoTenEn: cleanDisplayText(disp[4], raw[4]),
        gioiTinh: cleanDisplayText(disp[5], raw[5]),
        dob: formatDateForInput(raw[9], disp[9]),
        quocTich: cleanDisplayText(disp[10], raw[10]) || "Việt Nam",
        danToc: cleanDisplayText(disp[11], raw[11]),
        dienThoai: cleanDisplayText(disp[12], raw[12]),
        cccd: cccdValue,
        ngayCapCccd: formatDateForInput(raw[14], disp[14]),
        noiCapCccd: cleanDisplayText(disp[15], raw[15]),
        diaChiThuongTru: cleanDisplayText(disp[16], raw[16]),
        email: cleanDisplayText(disp[17], raw[17]),
        cccdFrontLink: cleanDisplayText(disp[18], raw[18]),
        cccdBackLink: cleanDisplayText(disp[19], raw[19]),
        smsLink: cleanDisplayText(disp[20], raw[20]),
        vneidLink: cleanDisplayText(disp[21], raw[21]),
        vneidChuHoLink: cleanDisplayText(disp[22], raw[22]),
        vneidQuanHeLink: cleanDisplayText(disp[23], raw[23]),
        soTaiKhoan: cleanDisplayText(disp[24], raw[24]),
        chuTaiKhoan: cleanDisplayText(disp[25], raw[25]),
        tenNganHang: cleanDisplayText(disp[26], raw[26]),
        diaChiThuongTruNganHang: cleanDisplayText(disp[27], raw[27])
      }
    };
  } catch (error) {
    return {
      success: false,
      message: "Lỗi khi tra cứu hồ sơ: " + error.toString()
    };
  }
}

// =================================================================
// 4. NỘP HỒ SƠ MỚI (NGĂN CHẶN TRÙNG SỐ CCCD)
// =================================================================
function submitCandidateForm(formData) {
  const lock = LockService.getScriptLock();
  try {
    lock.tryLock(25000);

    const cccdNorm = normalizeInputCccd(formData.cccd);
    if (!/^\d{12}$/.test(cccdNorm)) {
      return {
        success: false,
        message: "Số CCCD không hợp lệ. Vui lòng nhập đúng 12 chữ số CCCD."
      };
    }

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ensureSheetReady(ss);

    // Kiểm tra trùng CCCD trước khi tải ảnh & ghi Sheet
    const existing = findCandidateRowByCccd(sheet, cccdNorm);
    if (existing) {
      return {
        success: false,
        duplicate: true,
        cccd: cccdNorm,
        message: `Số CCCD ${cccdNorm} đã nộp hồ sơ trước đó! Mỗi số CCCD chỉ được đăng ký 1 lần. Vui lòng chọn mục "Cập nhật / Thay thế thông tin" để xem và chỉnh sửa lại hồ sơ của bạn.`
      };
    }

    const folder = getOrCreateFolder(UPLOAD_FOLDER_NAME);

    function resolveCreateLink(preUrl, fileObj, prefix) {
      if (typeof preUrl === "string" && /^https:\/\//i.test(preUrl.trim())) {
        return preUrl.trim();
      }
      return saveBase64File(fileObj, `${prefix}_${cccdNorm}`, folder);
    }

    const links = {
      front: resolveCreateLink(formData.cccdFrontLink, formData.fileCccdFront, "CCCD_Truoc"),
      back: resolveCreateLink(formData.cccdBackLink, formData.fileCccdBack, "CCCD_Sau"),
      sms: resolveCreateLink(formData.smsLink, formData.fileSms, "SMS"),
      vneid: resolveCreateLink(formData.vneidLink, formData.fileVneid, "VNeID_DinhDanh2"),
      chuHo: resolveCreateLink(formData.vneidChuHoLink, formData.fileVneidChuHo, "VNeID_ChuHo"),
      quanHe: resolveCreateLink(formData.vneidQuanHeLink, formData.fileVneidQuanHe, "VNeID_QuanHe")
    };

    const submitTime = Utilities.formatDate(new Date(), "GMT+7", "dd/MM/yyyy HH:mm:ss");
    const rowData = buildRowArray(formData, submitTime, links, 0);

    sheet.appendRow(rowData);

    try {
      sendNotificationEmail(formData, submitTime, links, false);
    } catch (eMail) {
      Logger.log("Lỗi gửi mail: " + eMail);
    }

    return {
      success: true,
      message: "Hồ sơ đã được gửi thành công đến Cty TNHH AGARI! Bộ phận nhân sự sẽ kiểm tra và phản hồi sớm."
    };
  } catch (error) {
    return { success: false, message: "Lỗi trong quá trình gửi: " + error.toString() };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

// =================================================================
// 5. CẬP NHẬT / THAY THẾ THÔNG TIN HỒ SƠ ĐÃ NỘP (GHI ĐÈ ĐÚNG DÒNG)
// =================================================================
function updateCandidateForm(formData) {
  const lock = LockService.getScriptLock();
  try {
    lock.tryLock(25000);

    const cccdNorm = normalizeInputCccd(formData.cccd);
    if (!/^\d{12}$/.test(cccdNorm)) {
      return {
        success: false,
        message: "Số CCCD không hợp lệ. Vui lòng nhập đúng 12 chữ số CCCD."
      };
    }

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ensureSheetReady(ss);
    const existing = findCandidateRowByCccd(sheet, cccdNorm);

    if (!existing) {
      return {
        success: false,
        message: `Không tìm thấy hồ sơ gốc của số CCCD ${cccdNorm} để cập nhật. Vui lòng chuyển sang mục "Nộp hồ sơ mới".`
      };
    }

    const raw = existing.rawRow;
    const disp = existing.displayRow;
    const editMeta = getEditMetaForCccd(raw, cccdNorm);

    if (editMeta.editCount >= MAX_EDIT_COUNT) {
      return {
        success: false,
        limitReached: true,
        editMeta: editMeta,
        message: `Hồ sơ của bạn đã đạt giới hạn tối đa ${MAX_EDIT_COUNT} lần chỉnh sửa. Vui lòng liên hệ bộ phận Nhân sự để được hỗ trợ thêm.`
      };
    }

    if (editMeta.cooldownRemaining > 0) {
      return {
        success: false,
        cooldownActive: true,
        editMeta: editMeta,
        message: `Mỗi lần chỉnh sửa cần chờ 1 phút. Vui lòng chờ ${editMeta.cooldownRemaining} giây nữa rồi thử lại!`
      };
    }

    const folder = getOrCreateFolder(UPLOAD_FOLDER_NAME);
    const tsTag = Utilities.formatDate(new Date(), "GMT+7", "yyyyMMdd_HHmmss");

    function resolveImageLink(preUrl, fileObj, prefix, existingColIdx) {
      if (typeof preUrl === "string" && /^https:\/\//i.test(preUrl.trim())) {
        return preUrl.trim();
      }
      if (fileObj && fileObj.base64) {
        return saveBase64File(fileObj, `${prefix}_${cccdNorm}_CapNhat_${tsTag}`, folder);
      }
      return cleanDisplayText(disp[existingColIdx], raw[existingColIdx]);
    }

    const links = {
      front: resolveImageLink(formData.cccdFrontLink, formData.fileCccdFront, "CCCD_Truoc", 18),
      back: resolveImageLink(formData.cccdBackLink, formData.fileCccdBack, "CCCD_Sau", 19),
      sms: resolveImageLink(formData.smsLink, formData.fileSms, "SMS", 20),
      vneid: resolveImageLink(formData.vneidLink, formData.fileVneid, "VNeID_DinhDanh2", 21),
      chuHo: resolveImageLink(formData.vneidChuHoLink, formData.fileVneidChuHo, "VNeID_ChuHo", 22),
      quanHe: resolveImageLink(formData.vneidQuanHeLink, formData.fileVneidQuanHe, "VNeID_QuanHe", 23)
    };

    const newEditCount = editMeta.editCount + 1;
    const submitTime = Utilities.formatDate(new Date(), "GMT+7", "dd/MM/yyyy HH:mm:ss") + ` (Cập nhật #${newEditCount})`;
    const updatedRow = buildRowArray(formData, submitTime, links, newEditCount);

    sheet.getRange(existing.rowIndex, 1, 1, SHEET_HEADERS.length).setValues([updatedRow]);
    PropertiesService.getScriptProperties().setProperty("LAST_EDIT_MS_" + cccdNorm, String(Date.now()));

    const newEditMeta = {
      editCount: newEditCount,
      maxEdits: MAX_EDIT_COUNT,
      remainingEdits: Math.max(0, MAX_EDIT_COUNT - newEditCount),
      cooldownSeconds: EDIT_COOLDOWN_SECONDS,
      cooldownRemaining: newEditCount < MAX_EDIT_COUNT ? EDIT_COOLDOWN_SECONDS : 0
    };

    try {
      sendNotificationEmail(formData, submitTime, links, true);
    } catch (eMail) {
      Logger.log("Lỗi gửi mail cập nhật: " + eMail);
    }

    return {
      success: true,
      editMeta: newEditMeta,
      message: `Đã cập nhật và lưu thông tin mới thành công! (Lần chỉnh sửa thứ ${newEditCount}/${MAX_EDIT_COUNT}).`
    };
  } catch (error) {
    return { success: false, message: "Lỗi khi cập nhật hồ sơ: " + error.toString() };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * 6. GỬI EMAIL THÔNG BÁO CHO QUẢN LÝ
 */
function sendNotificationEmail(data, submitTime, links, isUpdate) {
  const tag = isUpdate ? "[CẬP NHẬT HỒ SƠ AGARI]" : "[HỒ SƠ MỚI AGARI]";
  const subtitle = isUpdate ? "Thông báo: Ứng viên vừa cập nhật / thay thế thông tin hồ sơ" : "Thông báo: Tiếp nhận hồ sơ nhân viên mới";
  const subject = `${tag} - ${data.hoTenVn} - CCCD: ${data.cccd}`;
  const htmlBody = `
    <div style="font-family: Arial, sans-serif; color: #333; max-width: 650px; border: 1px solid #0f766e; border-radius: 8px; overflow: hidden;">
      <div style="background-color: ${isUpdate ? '#b45309' : '#0f766e'}; color: white; padding: 15px 20px;">
        <h2 style="margin: 0; font-size: 20px;">CÔNG TY TNHH AGARI</h2>
        <p style="margin: 5px 0 0; font-size: 13px;">${subtitle}</p>
      </div>
      <div style="padding: 20px;">
        <p><strong>Thời gian:</strong> ${submitTime}</p>
        <table style="width: 100%; border-collapse: collapse; margin: 15px 0;">
          <tr style="background: #f0fdfa;"><td style="padding: 8px; border: 1px solid #ddd; width: 40%;"><strong>Họ tên (VN):</strong></td><td style="padding: 8px; border: 1px solid #ddd;">${data.hoTenVn}</td></tr>
          <tr><td style="padding: 8px; border: 1px solid #ddd;"><strong>Họ tên (EN):</strong></td><td style="padding: 8px; border: 1px solid #ddd;">${data.hoTenEn}</td></tr>
          <tr style="background: #f0fdfa;"><td style="padding: 8px; border: 1px solid #ddd;"><strong>Số CCCD:</strong></td><td style="padding: 8px; border: 1px solid #ddd;">${data.cccd}</td></tr>
          <tr><td style="padding: 8px; border: 1px solid #ddd;"><strong>Số điện thoại:</strong></td><td style="padding: 8px; border: 1px solid #ddd;">${data.dienThoai}</td></tr>
          <tr style="background: #f0fdfa;"><td style="padding: 8px; border: 1px solid #ddd;"><strong>Email:</strong></td><td style="padding: 8px; border: 1px solid #ddd;">${data.email}</td></tr>
          <tr style="background: #f0fdfa;"><td style="padding: 8px; border: 1px solid #ddd;"><strong>Địa chỉ thường trú (sáp nhập mới):</strong></td><td style="padding: 8px; border: 1px solid #ddd;">${data.diaChiThuongTru || ""}</td></tr>
          <tr><td style="padding: 8px; border: 1px solid #ddd;"><strong>Địa chỉ thường trú (theo CCCD gốc):</strong></td><td style="padding: 8px; border: 1px solid #ddd;">${data.diaChiThuongTruNganHang || ""}</td></tr>
          <tr style="background: #f0fdfa;"><td style="padding: 8px; border: 1px solid #ddd;"><strong>Tài khoản ngân hàng:</strong></td><td style="padding: 8px; border: 1px solid #ddd;">${data.soTaiKhoan} (${data.tenNganHang}) - ${data.chuTaiKhoan}</td></tr>
        </table>

        <h4 style="color: #0f766e; margin-bottom: 8px;">Hình ảnh xác thực hồ sơ:</h4>
        <ul style="line-height: 1.8;">
          <li><a href="${links.front}" target="_blank">Ảnh CCCD Mặt trước</a></li>
          <li><a href="${links.back}" target="_blank">Ảnh CCCD Mặt sau</a></li>
          <li><a href="${links.sms}" target="_blank">Ảnh SMS xác minh thuê bao chính chủ</a></li>
          <li><a href="${links.vneid}" target="_blank">Ảnh VNeID Định danh mức 2</a></li>
          <li><a href="${links.chuHo}" target="_blank">Ảnh Chủ hộ VNeID</a></li>
          <li><a href="${links.quanHe}" target="_blank">Ảnh VNeID thể hiện mối quan hệ</a></li>
        </ul>
      </div>
    </div>
  `;

  MailApp.sendEmail({
    to: HR_EMAIL,
    subject: subject,
    htmlBody: htmlBody
  });
}

function saveBase64File(fileData, prefixName, folder) {
  if (!fileData || !fileData.base64) return "";
  try {
    const contentType = fileData.type || "image/jpeg";
    const extension = fileData.name ? fileData.name.split('.').pop() : "jpg";
    const decoded = Utilities.base64Decode(fileData.base64);
    const blob = Utilities.newBlob(decoded, contentType, `${prefixName}.${extension}`);
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return file.getUrl();
  } catch (e) {
    return "Lỗi tải ảnh: " + e.toString();
  }
}

function getOrCreateFolder(folderName) {
  const folders = DriveApp.getFoldersByName(folderName);
  if (folders.hasNext()) {
    return folders.next();
  } else {
    return DriveApp.createFolder(folderName);
  }
}

function setupSheetHeader(sheet) {
  sheet.appendRow(SHEET_HEADERS);
  sheet.getRange(1, 1, 1, SHEET_HEADERS.length).setFontWeight("bold").setBackground("#0f766e").setFontColor("#ffffff");
  sheet.setFrozenRows(1);
}
