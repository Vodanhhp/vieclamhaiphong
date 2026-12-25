/** @OnlyCurrentDoc */

/* =====================================================================
   TRÍCH ĐOẠN NGẮN
   Chỉ lưu tóm tắt ngắn kèm link về tin gốc, không chép toàn bộ
   mô tả và yêu cầu để hạn chế rủi ro bản quyền và điều khoản.
   ===================================================================== */
const DO_DAI_TRICH_DOAN = 350;

function taoTrichDoan_(text, maxLen) {
  const limit = maxLen || DO_DAI_TRICH_DOAN;
  const clean = String(text || "")
    .replace(/\s+/g, " ")
    .trim();

  if (!clean) return "";
  if (clean.length <= limit) return clean;

  let cut = clean.substring(0, limit);
  const lastSpace = cut.lastIndexOf(" ");
  if (lastSpace > limit * 0.6) cut = cut.substring(0, lastSpace);

  return cut.replace(/[\s,.;:–-]+$/, "") + "…";
}

/**
 * Rút gọn các dòng đã có trong Sheet về trích đoạn ngắn.
 * Chạy hàm này 1 lần trong Apps Script sau khi dán code mới.
 */
function rutGonTinCu() {
  const lock = LockService.getScriptLock();

  if (!lock.tryLock(30000)) {
    Logger.log("Đang có tiến trình khác chạy. Bỏ qua lần này.");
    return;
  }

  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet()
      .getSheetByName("ViecLam");

    if (!sheet) throw new Error("Không tìm thấy sheet ViecLam");

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    const range = sheet.getRange(2, 1, lastRow - 1, 12);
    const values = range.getValues();
    let changed = 0;

    for (let i = 0; i < values.length; i++) {
      const moTa = String(values[i][5] || "");
      const yeuCau = String(values[i][6] || "");

      if (!moTa && !yeuCau) continue;

      const goc = (moTa || yeuCau).trim();
      const moi = taoTrichDoan_(goc, DO_DAI_TRICH_DOAN);

      if (moTa !== moi || yeuCau !== "") {
        values[i][5] = moi;
        values[i][6] = "";
        changed++;
      }
    }

    if (changed > 0) {
      sheet.getRange(2, 6, values.length, 2).setValues(
        values.map(function(row) {
          return [row[5], row[6]];
        })
      );
    }

    Logger.log("Đã rút gọn số tin: " + changed);

  } finally {
    lock.releaseLock();
  }
}


function doGet(e) {
  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName("ViecLam");

  if (!sheet) {
    throw new Error('Không tìm thấy sheet "ViecLam"');
  }

  const data = sheet.getDataRange().getDisplayValues();

  if (data.length <= 1) {
    return ContentService
      .createTextOutput(JSON.stringify(data))
      .setMimeType(ContentService.MimeType.JSON);
  }

  const today = Utilities.formatDate(
    new Date(),
    Session.getScriptTimeZone(),
    "yyyyMMdd"
  );

  // KIỂM TRA VÀ CẬP NHẬT TRẠNG THÁI
  let statusChanged = false;
  const oldStatuses = data.slice(1).map(row => String(row[10] || ""));

  for (let i = 1; i < data.length; i++) {
    const row = data[i];

    const maTin = row[0];
    const viTri = row[1];
    const congTy = row[2];
    const moTa = row[5];
    const yeuCau = row[6];
    const khuVuc = row[3];
    const hanNop = row[7];
    const linkGoc = row[8];
    const trangThai = row[10];

    if (!maTin) continue;

    // Tin đã tuyển: giữ nguyên trạng thái
    if (String(trangThai || "").trim() === "Đã tuyển") continue;

    const dateParts = hanNop.split("/");

    if (dateParts.length === 3) {
      const deadline = new Date(
        Number(dateParts[2]),
        Number(dateParts[1]) - 1,
        Number(dateParts[0])
      );

      const deadlineText = Utilities.formatDate(
        deadline,
        Session.getScriptTimeZone(),
        "yyyyMMdd"
      );

      if (deadlineText < today) {
        if (row[10] !== "Đã hết hạn") {
          row[10] = "Đã hết hạn";
        }
        continue;
      }
    }

    if (
      trangThai !== "" &&
      trangThai !== "Mới - chưa kiểm tra" &&
      trangThai !== "Chờ kiểm tra"
    ) {
      continue;
    }

    const description = (moTa + " " + yeuCau).toLowerCase();

    const suspiciousTerms = [
      "nạp tiền để nhận việc",
      "đóng phí tuyển dụng",
      "chuyển khoản trước",
      "thu nhập khủng",
      "việc nhẹ lương cao",
      "không cần làm vẫn có lương"
    ];

    if (suspiciousTerms.some(term => description.includes(term))) {
      row[10] = "Cần kiểm tra nội dung";
      continue;
    }

    if (
      !viTri ||
      !congTy ||
      !khuVuc ||
      !hanNop ||
      !linkGoc ||
      !moTa ||
      !/^https?:\/\//i.test(linkGoc)
    ) {
      row[10] = "Cần kiểm tra thủ công";
      continue;
    }

    // KHÔNG gọi mạng trong doGet để web tải nhanh.
    // Việc kiểm tra link do capNhatTrangThaiLink() chạy nền đảm nhiệm.
    row[10] = "Chờ kiểm tra";
  }

  // GHI CẬP NHẬT TRẠNG THÁI VÀO CỘT K (chỉ ghi khi có thay đổi)
  const statuses = data.slice(1).map(row => [row[10]]);
  for (let i = 0; i < statuses.length; i++) {
    if (String(statuses[i][0] || "") !== oldStatuses[i]) {
      statusChanged = true;
      break;
    }
  }

  if (statusChanged) {
    sheet.getRange(2, 11, statuses.length, 1).setValues(statuses);
  }

  // SẮP XẾP TIN MỚI NHẤT
  function getDateValue(value) {
    const parts = String(value || "").trim().split("/");

    if (parts.length === 3) {
      return new Date(
        Number(parts[2]),
        Number(parts[1]) - 1,
        Number(parts[0])
      ).getTime() || 0;
    }

    const time = new Date(value).getTime();
    return isNaN(time) ? 0 : time;
  }

  const mode = e && e.parameter ? e.parameter.mode : "";

  // Chỉ lấy tin có nội dung và chưa được đánh dấu đã tuyển
  const jobs = data.slice(1).filter(row =>
    row[0] &&
    row[1] &&
    String(row[10] || "").trim() !== "Đã tuyển"
  );

  jobs.sort((a, b) =>
    getDateValue(b[9]) - getDateValue(a[9])
  );

  // Mặc định: chỉ trả về 10 tin mới nhất
  // mode=all: trả về toàn bộ tin
  const result = mode === "all"
    ? [data[0], ...jobs]
    : [data[0], ...jobs.slice(0, 10)];

  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}


/* =====================================================================
   KIỂM TRA LINK TIN ĐĂNG (chạy nền, không nằm trong doGet)
   Mỗi lần xử lý tối đa MAX_ROWS tin để không quá thời gian chạy.
   ===================================================================== */
function capNhatTrangThaiLink() {
  const lock = LockService.getScriptLock();

  if (!lock.tryLock(30000)) {
    Logger.log("Đang có tiến trình khác chạy. Bỏ qua lần này.");
    return;
  }

  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet()
      .getSheetByName("ViecLam");

    if (!sheet) throw new Error("Không tìm thấy sheet ViecLam");

    const MAX_ROWS = 60;
    const data = sheet.getDataRange().getDisplayValues();
    let checked = 0;

    for (let i = 1; i < data.length && checked < MAX_ROWS; i++) {
      const row = data[i];
      const status = String(row[10] || "").trim();

      if (status !== "Mới - chưa kiểm tra" && status !== "Chờ kiểm tra") {
        continue;
      }

      const viTri = row[1];
      const congTy = row[2];
      const khuVuc = row[3];
      const moTa = row[5];
      const yeuCau = row[6];
      const hanNop = row[7];
      const linkGoc = String(row[8] || "").trim();

      let newStatus;

      if (
        !viTri || !congTy || !khuVuc || !hanNop ||
        !linkGoc || !moTa ||
        !/^https?:\/\//i.test(linkGoc)
      ) {
        newStatus = "Cần kiểm tra thủ công";
      } else {
        try {
          const response = UrlFetchApp.fetch(linkGoc, {
            muteHttpExceptions: true,
            followRedirects: true,
            timeoutSeconds: 10,
            headers: { "User-Agent": "Mozilla/5.0" }
          });

          const code = response.getResponseCode();
          newStatus = code >= 200 && code < 400
            ? "Đã kiểm tra thông tin cơ bản"
            : "Cần kiểm tra thủ công";
        } catch (error) {
          newStatus = "Cần kiểm tra thủ công";
        }
      }

      sheet.getRange(i + 1, 11).setValue(newStatus);
      checked++;
      Utilities.sleep(150);
    }

    Logger.log("Đã kiểm tra link: " + checked + " tin");

  } finally {
    lock.releaseLock();
  }
}

/**
 * Tạo trigger kiểm tra link mỗi 10 phút.
 * Chạy hàm này 1 lần trong Apps Script là xong.
 */
function caiDatTriggerKiemTra() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === "capNhatTrangThaiLink") {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger("capNhatTrangThaiLink")
    .timeBased()
    .everyMinutes(10)
    .create();

  Logger.log("Đã tạo trigger kiểm tra link mỗi 10 phút.");
}


function nhap15TinViecLam() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName("ViecLam");

  if (!sheet) throw new Error("Không tìm thấy sheet ViecLam.");

  const lastRow = sheet.getLastRow();
  const existingLinks = lastRow >= 2
    ? sheet.getRange(2, 9, lastRow - 1, 1).getDisplayValues().flat()
    : [];

  const linkSet = new Set(existingLinks.map(x => x.trim()));
  const rows = [];
  let duplicateCount = 0;
  let invalidCount = 0;

  function getText(block, regex) {
    const m = block.match(regex);
    return m ? m[1].replace(/<[^>]*>/g, "")
      .replace(/&nbsp;/g, " ")
      .replace(/&amp;/g, "&")
      .replace(/&#39;/g, "'")
      .replace(/&quot;/g, '"')
      .trim() : "";
  }

  for (let page = 1; page <= 5; page++) {
    const url = "https://vieclamhaiphong.net/viec-lam-trang-" +
      page + ".html?per-page=15&sort=desc";

    const response = UrlFetchApp.fetch(url);

    if (response.getResponseCode() !== 200) {
      Logger.log("Không truy cập được trang " + page);
      continue;
    }

    const html = response.getContentText();
    const blocks = html.split('<div class="job-ad-item">').slice(1);

    Logger.log("Trang " + page + ": tìm thấy " + blocks.length + " tin");

    blocks.forEach(function(block) {
      const linkMatch = block.match(
        /<a title="[^"]*" href="([^"]+)" class="title"/i
      );

      if (!linkMatch) {
        invalidCount++;
        return;
      }

      const link = linkMatch[1].startsWith("http")
        ? linkMatch[1]
        : "https://vieclamhaiphong.net" + linkMatch[1];

      if (linkSet.has(link)) {
        duplicateCount++;
        return;
      }

      const title = getText(block,
        /<a title="[^"]*" href="[^"]+" class="title">([\s\S]*?)<\/a>/i);

      const company = getText(block,
        /<i style="[^"]*">([\s\S]*?)<\/i>/i);

      const location = getText(block,
        /<li title="Địa điểm làm việc:[^"]*"[^>]*>[\s\S]*?<a[^>]*>([\s\S]*?)<\/a>/i);

      const salary = getText(block,
        /<li title="Mức lương"[^>]*>[\s\S]*?<a[^>]*>([\s\S]*?)<\/a>/i);

      const deadline = getText(block,
        /<li title="Thời hạn kết thúc tuyển dụng"[^>]*>[\s\S]*?<a[^>]*>([\s\S]*?)<\/a>/i);

      if (!location.includes("Hải Phòng")) {
        invalidCount++;
        return;
      }

      const idMatch = link.match(/-(\d+)\.html$/);
      const maTin = idMatch ? idMatch[1] : link;

      rows.push([
        maTin, title, company, location, salary,
        "", "", deadline, link, new Date(), "Mới - chưa kiểm tra"
      ]);

      linkSet.add(link);
    });
  }

  if (rows.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 11)
      .setValues(rows);
  }

  Logger.log("Số tin mới được thêm: " + rows.length);
  Logger.log("Số tin trùng: " + duplicateCount);
  Logger.log("Số tin không hợp lệ hoặc ngoài Hải Phòng: " + invalidCount);
}


function capNhatMoTaYeuCau() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName("ViecLam");

  const lastRow = sheet.getLastRow();
  let updated = 0;

  for (let row = 2; row <= lastRow; row++) {
    const link = sheet.getRange(row, 9).getDisplayValue();
    const moTaCu = sheet.getRange(row, 6).getDisplayValue();
    const yeuCauCu = sheet.getRange(row, 7).getDisplayValue();

    // Chỉ xử lý tin từ nguồn Trung tâm DVVL Hải Phòng
    if (!link.includes("vieclamhaiphong.net")) continue;

    // Không ghi đè nội dung đã có
    if (moTaCu && yeuCauCu) continue;

    try {
      const html = UrlFetchApp.fetch(link, {
        muteHttpExceptions: true
      }).getContentText();

      const scripts = html.match(
        /<script[^>]*type=["']application\/ld\+json["'][^>]*>[\s\S]*?<\/script>/gi
      );

      if (!scripts) continue;

      let job = null;

      for (const script of scripts) {
        try {
          const json = script.replace(/^[\s\S]*?>/, "")
            .replace(/<\/script>$/i, "").trim();

          const data = JSON.parse(json);

          if (data["@type"] === "JobPosting") {
            job = data;
            break;
          }
        } catch (e) {}
      }

      if (!job || !job.description) continue;

      const content = job.description;
      const moTaIndex = content.indexOf("Mô tả công việc");
      const yeuCauIndex = content.indexOf("Yêu cầu công việc");
      const quyenLoiIndex = content.indexOf("Quyền lợi được hưởng");

      let moTa = "";
      let yeuCau = "";

      if (moTaIndex >= 0 && yeuCauIndex > moTaIndex) {
        moTa = content.substring(moTaIndex + 18, yeuCauIndex).trim();
      }

      if (yeuCauIndex >= 0) {
        const endIndex = quyenLoiIndex > yeuCauIndex
          ? quyenLoiIndex
          : content.length;

        yeuCau = content.substring(
          yeuCauIndex + 17, endIndex
        ).trim();
      }

      const nguonTomTat = moTa || yeuCau;

      if (!moTaCu && nguonTomTat) {
        sheet.getRange(row, 6).setValue(
          taoTrichDoan_(nguonTomTat, DO_DAI_TRICH_DOAN)
        );
        updated++;
      }

      Utilities.sleep(300);

    } catch (e) {
      Logger.log("Lỗi dòng " + row + ": " + e.message);
    }
  }

  Logger.log("Số tin đã cập nhật mô tả/yêu cầu: " + updated);
}

function tuDongCapNhatViecLam() {
  nhap15TinViecLam();
  capNhatMoTaYeuCau();
  nhapNguonViecLam2();
  nhapNguonVieclamTV();
  nhapNguonCareerViet();
  nhapNguonDEEPCHP();
  // Mỗi nguồn nặng nên có thể chạy riêng bằng trigger:
  // nhapNguonVietnamWorks(); -> dùng caiDatTriggerVietnamWorks()
}


function nhapNguonViecLam2() {
  const urls = [
    "https://vieclamhaiphong.com.vn/viec-lam",
    "https://vieclamhaiphong.com.vn/tim-kiem/viec-lam?order=1&page=2",
    "https://vieclamhaiphong.com.vn/tim-kiem/viec-lam?order=1&page=3"
  ];

  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName("ViecLam");

  if (!sheet) throw new Error("Không tìm thấy sheet ViecLam.");

  const lastRow = sheet.getLastRow();
  const existingLinks = lastRow >= 2
    ? sheet.getRange(2, 9, lastRow - 1, 1).getDisplayValues().flat()
    : [];

  const linkSet = new Set(existingLinks.map(x => x.trim()));

  function getText(block, regex) {
    const m = block.match(regex);
    return m ? m[1]
      .replace(/<[^>]*>/g, " ")
      .replace(/&nbsp;/g, " ")
      .replace(/&amp;/g, "&")
      .replace(/&#39;/g, "'")
      .replace(/&quot;/g, '"')
      .replace(/\s+/g, " ")
      .trim() : "";
  }

  function layNoiDung(htmlChiTiet, tenMuc) {
    const regex = new RegExp(
      '<h2 class="_text">\\s*' + tenMuc +
      '\\s*</h2>\\s*</div>\\s*' +
      '<div class="entry-content mb-4">([\\s\\S]*?)</div>',
      "i"
    );

    const match = htmlChiTiet.match(regex);
    if (!match) return "";

    return match[1]
      .replace(/<li[^>]*>/gi, "• ")
      .replace(/<\/li>/gi, "\n")
      .replace(/<br\s*\/?>/gi, "\n")
      .replace(/<\/p>/gi, "\n")
      .replace(/<[^>]*>/g, "")
      .replace(/&nbsp;/g, " ")
      .replace(/&amp;/g, "&")
      .replace(/&#39;/g, "'")
      .replace(/&quot;/g, '"')
      .replace(/[ \t]+\n/g, "\n")
      .trim();
  }

  const rows = [];
  let loi = 0;
  let trung = 0;
  let khongHopLe = 0;

  urls.forEach(function(url, index) {
    try {
      const response = UrlFetchApp.fetch(url, {
        muteHttpExceptions: true,
        followRedirects: true
      });

      if (response.getResponseCode() !== 200) {
        Logger.log("Trang " + (index + 1) + " không truy cập được.");
        return;
      }

      const html = response.getContentText();
      const blocks = html.split(
        /<div class="ev-jh(?:\s[^"]*)?">/i
      ).slice(1);

      Logger.log(
        "Trang " + (index + 1) + ": tìm thấy " +
        blocks.length + " tin"
      );

      blocks.forEach(function(block) {
        const linkMatch = block.match(
          /<p class="ev-jh-title">[\s\S]*?<a href="([^"]+)"[^>]*>([\s\S]*?)<\/a>/i
        );

        if (!linkMatch) {
          khongHopLe++;
          return;
        }

        const link = linkMatch[1].startsWith("http")
          ? linkMatch[1]
          : "https://vieclamhaiphong.com.vn" + linkMatch[1];

        if (linkSet.has(link)) {
          trung++;
          return;
        }

        const viTri = linkMatch[2]
          .replace(/<[^>]*>/g, "")
          .trim();

        const congTy = getText(block,
          /<a class="ev-jh-co"[^>]*>([\s\S]*?)<\/a>/i);

        const mucLuong = getText(block,
          /<span class="ev-jh-chip is-salary"[^>]*>([\s\S]*?)<\/span>/i);

        const khuVuc = getText(block,
          /<span class="ev-jh-chip is-loc"[^>]*>([\s\S]*?)<\/span>/i);

        const hanNop = getText(block,
          /Hạn nộp:\s*<b>([\s\S]*?)<\/b>/i);

        let moTa = "";
        let yeuCau = "";

        try {
          const detailResponse = UrlFetchApp.fetch(link, {
            muteHttpExceptions: true,
            followRedirects: true
          });

          if (detailResponse.getResponseCode() === 200) {
            const detailHtml = detailResponse.getContentText();
            moTa = layNoiDung(detailHtml, "Mô tả công việc");
            yeuCau = layNoiDung(detailHtml, "Yêu cầu công việc");
          } else {
            loi++;
          }
        } catch (e) {
          loi++;
          Logger.log("Lỗi lấy chi tiết: " + link);
        }

        const idMatch = link.match(/(\d+)\/?$/);
        const maTin = idMatch ? idMatch[1] : link;

        rows.push([
          maTin, viTri, congTy, khuVuc, mucLuong,
          taoTrichDoan_(moTa || yeuCau), "", hanNop, link, new Date(),
          "Mới - chưa kiểm tra"
        ]);

        linkSet.add(link);
        Utilities.sleep(200);
      });

    } catch (e) {
      Logger.log("Lỗi tại trang " + (index + 1) + ": " + e.message);
    }
  });

  if (rows.length > 0) {
    sheet.getRange(
      sheet.getLastRow() + 1, 1, rows.length, 11
    ).setValues(rows);
  }

  Logger.log("Số tin mới đã thêm: " + rows.length);
  Logger.log("Số tin trùng: " + trung);
  Logger.log("Số tin không hợp lệ: " + khongHopLe);
  Logger.log("Số tin lỗi khi lấy chi tiết: " + loi);
}

function tuDongCapNhatCaHaiNguon() {
  Logger.log("=== BẮT ĐẦU CẬP NHẬT CẢ 2 NGUỒN ===");
  Logger.log("Thời gian: " + new Date());

  // ===== Nguồn 1: vieclamhaiphong.net =====
  try {
    Logger.log("--- Đang chạy nguồn 1: vieclamhaiphong.net ---");
    nhap15TinViecLam();
    capNhatMoTaYeuCau();
    Logger.log("→ Nguồn 1 hoàn thành");
  } catch (e) {
    Logger.log("❌ Lỗi nguồn 1: " + e.message);
  }

  // ===== Nguồn 2: vieclamhaiphong.com.vn =====
  try {
    Logger.log("--- Đang chạy nguồn 2: vieclamhaiphong.com.vn ---");
    nhapNguonViecLam2();
    Logger.log("→ Nguồn 2 hoàn thành");
  } catch (e) {
    Logger.log("❌ Lỗi nguồn 2: " + e.message);
  }

  Logger.log("=== HOÀN THÀNH CẬP NHẬT CẢ 2 NGUỒN ===");
}


function nhapNguonVieclamTV() {
  const trangChu = "https://vieclam.tv";
  const urlDanhSach = trangChu + "/haiphong/";
  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName("ViecLam");

  if (!sheet) {
    throw new Error("Không tìm thấy sheet ViecLam.");
  }

  // Đọc các đường dẫn đã có để tránh nhập trùng
  const lastRow = sheet.getLastRow();
  const existingLinks = lastRow >= 2
    ? sheet.getRange(2, 9, lastRow - 1, 1)
        .getDisplayValues().flat()
    : [];

  function chuanHoaLink(link) {
    return link.trim().replace(/\/+$/, "");
  }

  const linkSet = new Set(
    existingLinks.map(chuanHoaLink)
  );

  function lamSach(text) {
    return text
      .replace(/<br\s*\/?>/gi, "\n")
      .replace(/<\/p>/gi, "\n")
      .replace(/<li[^>]*>/gi, "• ")
      .replace(/<\/li>/gi, "\n")
      .replace(/<[^>]*>/g, " ")
      .replace(/&nbsp;/gi, " ")
      .replace(/&amp;/gi, "&")
      .replace(/&quot;/gi, '"')
      .replace(/&#39;/gi, "'")
      .replace(/&lt;/gi, "<")
      .replace(/&gt;/gi, ">")
      .replace(/[ \t]+/g, " ")
      .replace(/ *\n */g, "\n")
      .trim();
  }

  function layTruong(html, nhan) {
    const ten = nhan.replace(
      /[.*+?^${}()|[\]\\]/g, "\\$&"
    );

    const regex = new RegExp(
      "<td[^>]*>\\s*<b[^>]*>\\s*" + ten +
      "\\s*</b>\\s*</td>\\s*<td[^>]*>([\\s\\S]*?)</td>",
      "i"
    );

    const match = html.match(regex);
    return match ? lamSach(match[1]) : "";
  }

  // Tìm các trang danh sách
  const response = UrlFetchApp.fetch(urlDanhSach, {
    muteHttpExceptions: true,
    followRedirects: true
  });

  if (response.getResponseCode() !== 200) {
    throw new Error("Không truy cập được Vieclam.tv.");
  }

  const htmlTrangDau = response.getContentText();

  let soTrang = 1;
  const regexTrang = /\/haiphong\/page(\d+)/gi;
  let matchTrang;

  while ((matchTrang = regexTrang.exec(htmlTrangDau)) !== null) {
    soTrang = Math.max(soTrang, Number(matchTrang[1]));
  }

  // Giới hạn tối đa 5 trang mỗi lần cập nhật
  soTrang = Math.min(soTrang, 5);

  const danhSachLink = new Set();

  for (let trang = 1; trang <= soTrang; trang++) {
    const urlTrang = trang === 1
      ? urlDanhSach
      : urlDanhSach + "page" + trang;

    let html;

    if (trang === 1) {
      html = htmlTrangDau;
    } else {
      const res = UrlFetchApp.fetch(urlTrang, {
        muteHttpExceptions: true,
        followRedirects: true
      });

      if (res.getResponseCode() !== 200) continue;
      html = res.getContentText();
    }

    const regexLink =
      /<a\b[^>]*href=["']([^"']+)["'][^>]*>([\s\S]*?)<\/a>/gi;

    let m;

    while ((m = regexLink.exec(html)) !== null) {
      let link = m[1].trim();

      // Chỉ lấy tin tuyển dụng thuộc Hải Phòng
      if (!/^\/[^/]+\/haiphong\/[a-z0-9]+\/?$/i.test(link)) {
        continue;
      }

      link = chuanHoaLink(trangChu + link);

      danhSachLink.add(link);
    }
  }

  const rows = [];
  let soTinTrung = 0;
  let soTinLoi = 0;

  danhSachLink.forEach(function(link) {
    if (linkSet.has(chuanHoaLink(link))) {
      soTinTrung++;
      return;
    }

    try {
      const detailResponse = UrlFetchApp.fetch(link, {
        muteHttpExceptions: true,
        followRedirects: true
      });

      if (detailResponse.getResponseCode() !== 200) {
        soTinLoi++;
        return;
      }

      const detailHtml = detailResponse.getContentText();

      const viTri = layTruong(
        detailHtml, "Vị trí tuyển dụng:"
      );

      const congTyMatch = detailHtml.match(
        /<b>\s*Tên công ty:\s*<\/b>[\s\S]*?<a[^>]*>([\s\S]*?)<\/a>/i
      );

      const congTy = congTyMatch
        ? lamSach(congTyMatch[1])
        : "";

      const khuVuc = layTruong(
        detailHtml, "Địa điểm làm việc:"
      );

      const mucLuong = layTruong(
        detailHtml, "Mức lương:"
      );

      const moTa = layTruong(
        detailHtml, "Mô tả công việc:"
      );

      const kinhNghiem = layTruong(
        detailHtml, "Kinh nghiệm tối thiểu:"
      );

      const bangCap = layTruong(
        detailHtml, "Bằng cấp tối thiểu:"
      );

      const gioiTinh = layTruong(
        detailHtml, "Yêu cầu giới tính:"
      );

      const doTuoi = layTruong(
        detailHtml, "Yêu cầu độ tuổi:"
      );

      const yeuCauKhac = layTruong(
        detailHtml, "Yêu cầu khác:"
      );

      const yeuCau = [
        kinhNghiem ? "Kinh nghiệm: " + kinhNghiem : "",
        bangCap ? "Bằng cấp: " + bangCap : "",
        gioiTinh ? "Giới tính: " + gioiTinh : "",
        doTuoi ? "Độ tuổi: " + doTuoi : "",
        yeuCauKhac ? "Yêu cầu khác: " + yeuCauKhac : ""
      ].filter(Boolean).join("\n");

      const hanNop = layTruong(
        detailHtml, "Hạn nộp HS:"
      );

      const idMatch = link.match(/\/([^/]+)$/);
      const maTin = idMatch ? idMatch[1] : link;

      // Bỏ qua trang không lấy được vị trí tuyển dụng
      if (!viTri) {
        soTinLoi++;
        return;
      }

      rows.push([
        maTin,
        viTri,
        congTy,
        khuVuc,
        mucLuong,
        taoTrichDoan_(moTa || yeuCau),
        "",
        hanNop,
        link,
        new Date(),
        "Mới - chưa kiểm tra"
      ]);

      linkSet.add(chuanHoaLink(link));

      Utilities.sleep(200);

    } catch (e) {
      soTinLoi++;
      Logger.log("Lỗi tin: " + link + " | " + e.message);
    }
  });

  // Chỉ ghi thêm vào cuối bảng, không sửa dữ liệu cũ
  if (rows.length > 0) {
    sheet.getRange(
      sheet.getLastRow() + 1,
      1,
      rows.length,
      11
    ).setValues(rows);
  }

  Logger.log("Tổng tin tuyển dụng tìm thấy: " + danhSachLink.size);
  Logger.log("Số tin mới đã thêm: " + rows.length);
  Logger.log("Số tin trùng đã bỏ qua: " + soTinTrung);
  Logger.log("Số tin gặp lỗi: " + soTinLoi);
}


function nhapNguonCareerViet() {
  // Dùng sheet đang mở (thống nhất với các nguồn khác)
  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName("ViecLam");

  if (!sheet) throw new Error("Không tìm thấy Sheet ViecLam");

  const baseUrl = "https://careerviet.vn/viec-lam/hai-phong-k-vi.html";

  const html = UrlFetchApp.fetch(baseUrl, {
    headers: { "User-Agent": "Mozilla/5.0" },
    muteHttpExceptions: true
  }).getContentText();

  const matches = [...html.matchAll(
    /href=["']([^"']*\/vi\/tim-viec-lam\/[^"']+)["']/gi
  )];

  const urls = [...new Set(matches.map(function(x) {
    return x[1].startsWith("/")
      ? "https://careerviet.vn" + x[1]
      : x[1];
  }))];

  const lastRow = sheet.getLastRow();
  const existingLinks = new Set();

  if (lastRow >= 2) {
    sheet.getRange(2, 9, lastRow - 1, 1)
      .getValues()
      .forEach(function(row) {
        if (row[0]) existingLinks.add(String(row[0]).trim());
      });
  }

  function timJobPosting(detailHtml) {
    const scripts = detailHtml.match(
      /<script[^>]*type=["']application\/ld\+json["'][^>]*>[\s\S]*?<\/script>/gi
    ) || [];

    for (const script of scripts) {
      const content = script
        .replace(/^<script[^>]*>/i, "")
        .replace(/<\/script>$/i, "")
        .trim();

      try {
        const data = JSON.parse(content);

        function timTrong(obj) {
          if (!obj) return null;

          if (Array.isArray(obj)) {
            for (const item of obj) {
              const found = timTrong(item);
              if (found) return found;
            }
            return null;
          }

          if (typeof obj !== "object") return null;

          const type = obj["@type"];

          if (
            type === "JobPosting" ||
            (Array.isArray(type) && type.includes("JobPosting"))
          ) {
            return obj;
          }

          if (obj["@graph"]) return timTrong(obj["@graph"]);

          return null;
        }

        const job = timTrong(data);
        if (job) return job;

      } catch (e) {}
    }

    return null;
  }

  function htmlToText(value) {
    return String(value || "")
      .replace(/<br\s*\/?>/gi, "\n")
      .replace(/<\/p>|<\/li>|<\/div>/gi, "\n")
      .replace(/<[^>]*>/g, " ")
      .replace(/&nbsp;|&#x20;/gi, " ")
      .replace(/&amp;/gi, "&")
      .replace(/&quot;/gi, '"')
      .replace(/&#39;|&#x27;/gi, "'")
      .replace(/&lt;/gi, "<")
      .replace(/&gt;/gi, ">")
      .replace(/\s*\n\s*/g, "\n")
      .replace(/[ \t]+/g, " ")
      .trim();
  }

  function layDiaDiem(location) {
    const places = Array.isArray(location) ? location : [location];
    const result = [];

    places.forEach(function(place) {
      if (!place) return;

      const address = place.address || place;
      const parts = [
        address.streetAddress,
        address.addressLocality,
        address.addressRegion
      ].filter(Boolean);

      parts.forEach(function(part) {
        if (!result.includes(part)) result.push(part);
      });
    });

    return result.join("; ");
  }

  function dinhDangLuong(job) {
    const salary = job.baseSalary;
    if (!salary || !salary.value) return "Thỏa thuận";

    const value = salary.value;

    if (typeof value === "string") return value;

    const min = Number(value.minValue || 0);
    const max = Number(value.maxValue || 0);

    if (min && max) {
      if (min === max) return (min / 1000000) + " triệu";
      return (min / 1000000) + " - " +
        (max / 1000000) + " triệu";
    }

    if (min) return "Từ " + (min / 1000000) + " triệu";
    if (max) return "Đến " + (max / 1000000) + " triệu";

    return "Thỏa thuận";
  }

  function dinhDangNgay(isoDate) {
    if (!isoDate) return "";

    const datePart = String(isoDate).substring(0, 10);
    const parts = datePart.split("-");

    if (parts.length !== 3) return "";

    return parts[2] + "/" + parts[1] + "/" + parts[0];
  }

  const newRows = [];
  let trungLap = 0;
  let khongPhaiHP = 0;
  let khongCoDuLieu = 0;
  let loi = 0;

  urls.forEach(function(url) {
    if (existingLinks.has(url)) {
      trungLap++;
      return;
    }

    try {
      const response = UrlFetchApp.fetch(url, {
        headers: { "User-Agent": "Mozilla/5.0" },
        muteHttpExceptions: true
      });

      if (response.getResponseCode() !== 200) {
        loi++;
        return;
      }

      const job = timJobPosting(response.getContentText());

      if (!job) {
        khongCoDuLieu++;
        return;
      }

      const locationText = layDiaDiem(job.jobLocation);

      if (!/Hải Phòng|Hai Phong/i.test(
        JSON.stringify(job.jobLocation || "")
      )) {
        khongPhaiHP++;
        return;
      }

      const description = htmlToText(job.description);

      const requirementPattern =
        /Yêu Cầu Công Việc|Yêu cầu tuyển dụng|Necessary Skill\s*\/\s*Experience|Requirements|Required Skills/i;

      const requirementMatch = requirementPattern.exec(description);

      let moTa = description;
      let yeuCau = "";

      if (requirementMatch) {
        moTa = description.substring(0, requirementMatch.index).trim();
        yeuCau = description.substring(
          requirementMatch.index + requirementMatch[0].length
        ).trim();
      }

      const link = job.url || url;

      if (existingLinks.has(link)) {
        trungLap++;
        return;
      }

      const idMatch = link.match(/\.([A-Z0-9]+)\.html/i);
      const maTin = "CV-" + (idMatch ? idMatch[1] : newRows.length + 1);

      const hanNop = dinhDangNgay(job.validThrough);

      // Dùng chung trạng thái với các nguồn khác để web hiển thị đúng
      newRows.push([
        maTin,
        job.title || "",
        job.hiringOrganization
          ? job.hiringOrganization.name || ""
          : "",
        locationText,
        dinhDangLuong(job),
        taoTrichDoan_(moTa || yeuCau),
        "",
        hanNop,
        link,
        dinhDangNgay(job.datePosted) || dinhDangNgay(new Date().toISOString()),
        "Mới - chưa kiểm tra"
      ]);

      existingLinks.add(link);

      Logger.log("ĐÃ ĐỌC: " + (job.title || ""));

    } catch (e) {
      loi++;
      Logger.log("LỖI: " + url + " - " + e.message);
    }
  });

  if (newRows.length > 0) {
    sheet.getRange(
      sheet.getLastRow() + 1,
      1,
      newRows.length,
      11
    ).setValues(newRows);
  }

  Logger.log("========== KẾT QUẢ CAREERVIET ==========");
  Logger.log("Tổng link: " + urls.length);
  Logger.log("Tin mới nhập: " + newRows.length);
  Logger.log("Tin trùng bỏ qua: " + trungLap);
  Logger.log("Không phải Hải Phòng: " + khongPhaiHP);
  Logger.log("Không có JobPosting: " + khongCoDuLieu);
  Logger.log("Lỗi tải: " + loi);
}


/**
 * MODULE LẤY TIN TUYỂN DỤNG DEEP C HẢI PHÒNG
 * Giữ nguyên cấu trúc 11 cột của Sheet ViecLam.
 * Trích xuất dữ liệu; hàm nhập liệu chịu trách nhiệm ghi vào Sheet.
 */

function layDuLieuDEEPCHP_(url) {
  var response = UrlFetchApp.fetch(url, {
    muteHttpExceptions: true,
    followRedirects: true,
    headers: { "User-Agent": "Mozilla/5.0" }
  });

  if (response.getResponseCode() !== 200) {
    throw new Error("HTTP " + response.getResponseCode());
  }

  var html = response.getContentText("UTF-8");

  function decodeHtml(s) {
    return s
      .replace(/&nbsp;/gi, " ")
      .replace(/&amp;/gi, "&")
      .replace(/&ndash;/gi, "–")
      .replace(/&mdash;/gi, "—")
      .replace(/&quot;/gi, '"')
      .replace(/&#039;|&apos;/gi, "'")
      .replace(/&gt;/gi, ">")
      .replace(/&lt;/gi, "<")
      .replace(/&#(\d+);/g, function(m, n) {
        return String.fromCodePoint(Number(n));
      })
      .replace(/&#x([0-9a-f]+);/gi, function(m, n) {
        return String.fromCodePoint(parseInt(n, 16));
      });
  }

  var titleMatch = html.match(/<h1[^>]*>([\s\S]*?)<\/h1>/i);
  var title = titleMatch
    ? decodeHtml(titleMatch[1].replace(/<[^>]*>/g, " "))
        .replace(/\s+/g, " ").trim()
    : "";

  var clean = html
    .replace(/<script[\s\S]*?<\/script>/gi, " ")
    .replace(/<style[\s\S]*?<\/style>/gi, " ")
    .replace(/<form[\s\S]*?<\/form>/gi, " ")
    .replace(/<svg[\s\S]*?<\/svg>/gi, " ")
    .replace(/<[^>]*>/g, " ");

  clean = decodeHtml(clean).replace(/\s+/g, " ").trim();

  var start = clean.indexOf("Trang chủ | Tuyển dụng |");
  if (start >= 0) clean = clean.substring(start);

  var parkMatch = clean.match(/DEEP C Hải Phòng\s*[12]/i);
  if (!parkMatch) {
    throw new Error("Không xác định được khu công nghiệp Hải Phòng");
  }

  var khuCongNghiep = parkMatch[0];
  var afterPark = clean.substring(
    parkMatch.index + parkMatch[0].length
  );

  var company = afterPark.split(
    /Vị trí tuyển dụng:|Các vị trí tuyển dụng:|Quay lại/i
  )[0].trim();

  var bodyStart = afterPark.search(
    /Vị trí tuyển dụng:|Các vị trí tuyển dụng:/i
  );

  var body = "";
  if (bodyStart >= 0) {
    body = afterPark.substring(bodyStart);
    var end = body.search(/Quay lại/i);
    if (end >= 0) body = body.substring(0, end);
  }

  var dateMatch = clean.match(
    /\b(\d{1,2})\s+(January|February|March|April|May|June|July|August|September|October|November|December)\s+(\d{4})\b/i
  );

  var ngayDang = "";
  if (dateMatch) {
    var months = {
      january: 0, february: 1, march: 2, april: 3,
      may: 4, june: 5, july: 6, august: 7,
      september: 8, october: 9, november: 10, december: 11
    };

    var d = new Date(
      Number(dateMatch[3]),
      months[dateMatch[2].toLowerCase()],
      Number(dateMatch[1])
    );

    ngayDang = Utilities.formatDate(
      d, Session.getScriptTimeZone(), "dd/MM/yyyy"
    );
  }

  var salaryMatch = clean.match(
    /\b(?:\d[\d.,]*\s*[-–]\s*\d[\d.,]*\s*triệu|Tùy vị trí|Thỏa thuận)\b/i
  );

  var salary = salaryMatch ? salaryMatch[0] : "";

  var addressMatch = body.match(/Địa chỉ:\s*([\s\S]*?)(?=Liên hệ:|Quay lại|$)/i);
  var address = addressMatch ? addressMatch[1].trim() : "";

  var requirements = [];
  var reqRegex = /Yêu cầu:\s*([\s\S]*?)(?=Mức lương và\/hoặc|Các chế độ đãi ngộ|Địa chỉ:|Liên hệ:|$)/gi;
  var reqMatch;

  while ((reqMatch = reqRegex.exec(body)) !== null) {
    if (reqMatch[1].trim()) requirements.push(reqMatch[1].trim());
  }

  return {
    maTin: "DEEPC-" + url.replace(/\/+$/, "").split("/").pop(),
    viTri: title,
    congTy: company,
    khuVuc: khuCongNghiep + ", Hải Phòng",
    mucLuong: salary,
    moTa: body,
    yeuCau: requirements.join("\n\n"),
    hanNop: "",
    linkGoc: url,
    ngayCapNhat: ngayDang,
    trangThai: "Đã kiểm tra thông tin cơ bản",
    diaChi: address
  };
}


function nhapNguonDEEPCHP() {
  var lock = LockService.getScriptLock();

  if (!lock.tryLock(30000)) {
    throw new Error("Đang có tiến trình khác chạy. Hãy thử lại sau.");
  }

  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("ViecLam");

    if (!sheet) {
      throw new Error("Không tìm thấy Sheet ViecLam");
    }

    // Đọc danh sách tuyển dụng hiện hành
    var url = "https://deepc.vn/vi/tuyen-dung/";

    var response = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true,
      followRedirects: true,
      headers: { "User-Agent": "Mozilla/5.0" }
    });

    if (response.getResponseCode() !== 200) {
      throw new Error("Không đọc được trang tuyển dụng DEEP C");
    }

    var html = response.getContentText("UTF-8");
    var regex = /href=["']([^"']*\/(?:vi\/)?career\/[^"']+)["']/gi;
    var match;
    var seenUrls = {};
    var urls = [];

    while ((match = regex.exec(html)) !== null) {
      var link = match[1]
        .replace(/&amp;/g, "&")
        .split("#")[0];

      if (link.indexOf("http") !== 0) {
        link = "https://deepc.vn" +
          (link.charAt(0) === "/" ? "" : "/") + link;
      }

      link = link.split("?")[0].replace(/\/+$/, "") + "/";

      if (!/^https:\/\/deepc\.vn\/vi\/career\/[^/]+\/$/i.test(link)) {
        continue;
      }

      if (!seenUrls[link]) {
        seenUrls[link] = true;
        urls.push(link);
      }
    }

    Logger.log("Số tin trên trang DEEP C: " + urls.length);

    // Đọc dữ liệu cũ để chống trùng
    var lastRow = sheet.getLastRow();
    var existingIds = {};
    var existingLinks = {};

    if (lastRow >= 2) {
      var oldData = sheet.getRange(2, 1, lastRow - 1, 11)
        .getDisplayValues();

      oldData.forEach(function(row) {
        var id = String(row[0] || "").trim();
        var oldLink = String(row[8] || "")
          .trim()
          .split("?")[0]
          .replace(/\/+$/, "")
          .toLowerCase();

        if (id) existingIds[id] = true;
        if (oldLink) existingLinks[oldLink] = true;
      });
    }

    var rowsToAdd = [];
    var skipped = 0;
    var errors = 0;

    urls.forEach(function(link, index) {
      try {
        var data = layDuLieuDEEPCHP_(link);

        var id = String(data.maTin || "").trim();
        var company = String(data.congTy || "").trim();
        var position = String(data.viTri || "").trim();
        var area = String(data.khuVuc || "").trim();
        var description = String(data.moTa || "").trim();
        var requirements = String(data.yeuCau || "").trim();

        var normalizedLink = link
          .replace(/\/+$/, "")
          .toLowerCase();

        // Kiểm tra dữ liệu cơ bản
        if (
          !id ||
          !company ||
          !position ||
          !/DEEP C Hải Phòng\s*[123]/i.test(area) ||
          /Quảng Ninh/i.test(area) ||
          description.length + requirements.length < 150 ||
          /Tìm kiếm|XEM VIỆC LÀM|No items found|Hệ sinh thái/i.test(company)
        ) {
          Logger.log("Bỏ qua dữ liệu không hợp lệ: " + link);
          skipped++;
          return;
        }

        // Chống trùng
        if (
          existingIds[id] ||
          existingLinks[normalizedLink]
        ) {
          Logger.log("Đã tồn tại, bỏ qua: " + id);
          skipped++;
          return;
        }

        rowsToAdd.push([
          id,
          position,
          company,
          area,
          data.mucLuong || "",
          taoTrichDoan_(description || requirements),
          "",
          data.hanNop || "",
          link,
          data.ngayCapNhat || "",
          "Đã kiểm tra thông tin cơ bản"
        ]);

        // Chống trùng ngay trong cùng lần chạy
        existingIds[id] = true;
        existingLinks[normalizedLink] = true;

        Logger.log("Đã lấy: " + position + " | " + company);

      } catch (e) {
        errors++;
        Logger.log("Lỗi tin " + link + ": " + e.message);
      }

      Utilities.sleep(300);
    });

    // Ghi một lần, không sửa dữ liệu cũ
    if (rowsToAdd.length > 0) {
      var startRow = sheet.getLastRow() + 1;

      sheet.getRange(
        startRow,
        1,
        rowsToAdd.length,
        11
      ).setValues(rowsToAdd);
    }

    Logger.log("========== KẾT QUẢ DEEP C ==========");
    Logger.log("Tin mới đã nhập: " + rowsToAdd.length);
    Logger.log("Tin trùng/không hợp lệ: " + skipped);
    Logger.log("Tin gặp lỗi: " + errors);
    Logger.log("Không sửa hoặc xóa tin cũ.");

  } finally {
    lock.releaseLock();
  }
}


/* =====================================================================
   NGUỒN MỚI: VIETNAMWORKS (API JSON công khai)
   - Lọc theo thành phố Hải Phòng (cityId = 28).
   - Ghi đủ 11 cột như các nguồn cũ + cột 12 là tên nguồn.
   - Bỏ trùng theo link và theo "chức danh + công ty".
   ===================================================================== */

function chuanHoaKhoaTrung_(text) {
  return String(text || "")
    .toLowerCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/đ/g, "d")
    .replace(/[^a-z0-9]+/g, " ")
    .trim();
}

function htmlVietnamWorksSangText_(html) {
  return String(html || "")
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/(p|li|div|h\d)>/gi, "\n")
    .replace(/<li[^>]*>/gi, "• ")
    .replace(/<[^>]+>/g, " ")
    .replace(/&nbsp;/gi, " ")
    .replace(/&amp;/gi, "&")
    .replace(/&lt;/gi, "<")
    .replace(/&gt;/gi, ">")
    .replace(/&quot;/gi, '"')
    .replace(/&#39;|&apos;/gi, "'")
    .replace(/[ \t]+/g, " ")
    .replace(/ *\n */g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

function dinhDangNgayVietnamWorks_(isoDate) {
  if (!isoDate) return "";
  const d = new Date(isoDate);
  if (isNaN(d.getTime())) return "";
  return Utilities.formatDate(d, "Asia/Ho_Chi_Minh", "dd/MM/yyyy");
}

function layLuongVietnamWorks_(job) {
  if (!job || !job.isSalaryVisible) return "Thỏa thuận";

  const pretty = String(job.prettySalary || "").trim();
  const min = Number(job.salaryMin || 0);
  const max = Number(job.salaryMax || 0);

  // Dùng chuỗi lương gọn của VietnamWorks nếu có số để bộ lọc lương đọc được
  if (pretty && /\d/.test(pretty)) return pretty;

  const toTrieu = v => Math.round((v / 1000000) * 10) / 10;
  if (min && max) {
    return min === max
      ? toTrieu(min) + " triệu"
      : toTrieu(min) + " - " + toTrieu(max) + " triệu";
  }
  if (min) return "Từ " + toTrieu(min) + " triệu";
  if (max) return "Đến " + toTrieu(max) + " triệu";
  return "Thỏa thuận";
}

function nhapNguonVietnamWorks() {
  const lock = LockService.getScriptLock();

  if (!lock.tryLock(30000)) {
    throw new Error("Đang có tiến trình khác chạy. Hãy thử lại sau.");
  }

  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet()
      .getSheetByName("ViecLam");

    if (!sheet) throw new Error("Không tìm thấy sheet ViecLam");

    const API_URL = "https://ms.vietnamworks.com/job-search/v1.0/search";
    const HAIPHONG_CITY_ID = "28";
    const HITS_PER_PAGE = 50;
    const MAX_PAGES = 7; // tối đa 350 tin mỗi lần chạy (đủ 337 tin Hải Phòng)

    const lastRow = sheet.getLastRow();
    const existingLinks = new Set();
    const existingKeys = new Set();

    if (lastRow >= 2) {
      const oldRows = sheet.getRange(2, 1, lastRow - 1, 11)
        .getDisplayValues();

      oldRows.forEach(function(row) {
        const oldLink = String(row[8] || "").trim()
          .split("?")[0].replace(/\/+$/, "").toLowerCase();
        if (oldLink) existingLinks.add(oldLink);

        const key = chuanHoaKhoaTrung_(row[1]) + "|" + chuanHoaKhoaTrung_(row[2]);
        if (key !== "|") existingKeys.add(key);
      });
    }

    const rowsToAdd = [];
    let soTrungLink = 0;
    let soTrungNoiDung = 0;
    let soLoi = 0;

    let page = 0;
    let soTrangTong = 1;

    while (page < soTrangTong && page < MAX_PAGES) {
      let data;
      try {
        const response = UrlFetchApp.fetch(API_URL, {
          method: "post",
          contentType: "application/json",
          headers: {
            "Accept": "application/json",
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/127.0.0.0 Safari/537.36"
          },
          payload: JSON.stringify({
            query: "",
            filter: [{ field: "workingLocations.cityId", value: HAIPHONG_CITY_ID }],
            ranges: [],
            order: [],
            hitsPerPage: HITS_PER_PAGE,
            page: page
          }),
          muteHttpExceptions: true,
          followRedirects: true,
          timeoutSeconds: 25
        });

        const code = response.getResponseCode();
        if (code !== 200) {
          Logger.log("VietnamWorks trang " + page + ": HTTP " + code);
          soLoi++;
          break;
        }

        data = JSON.parse(response.getContentText());
      } catch (e) {
        Logger.log("Lỗi gọi API VietnamWorks trang " + page + ": " + e.message);
        soLoi++;
        break;
      }

      const meta = data.meta || {};
      const jobs = Array.isArray(data.data) ? data.data : [];

      if (page === 0) {
        soTrangTong = Number(meta.nbPages || 1);
        Logger.log("VietnamWorks: tổng tin Hải Phòng = " + (meta.nbHits || 0));
      }

      if (jobs.length === 0) break;

      jobs.forEach(function(job) {
        try {
          const link = String(job.jobUrl || "").trim();
          const title = String(job.jobTitle || "").trim();
          const company = String(job.companyName || "").trim();

          if (!link || !title || !company) return;

          const normalizedLink = link
            .split("?")[0].replace(/\/+$/, "").toLowerCase();

          if (existingLinks.has(normalizedLink)) {
            soTrungLink++;
            return;
          }

          const key = chuanHoaKhoaTrung_(title) + "|" + chuanHoaKhoaTrung_(company);
          if (existingKeys.has(key)) {
            soTrungNoiDung++;
            return;
          }

          const locations = [...new Set(
            (job.workingLocations || [])
              .map(w => w.cityNameVI || w.cityName)
              .filter(Boolean)
          )];
          const khuVuc = locations.join(", ") || "Hải Phòng";

          const tomTat = htmlVietnamWorksSangText_(job.jobDescription) ||
            htmlVietnamWorksSangText_(job.jobRequirement);

          rowsToAdd.push([
            "VNW-" + job.jobId,
            title,
            company,
            khuVuc,
            layLuongVietnamWorks_(job),
            taoTrichDoan_(tomTat),
            "",
            dinhDangNgayVietnamWorks_(job.expiredOn),
            link,
            dinhDangNgayVietnamWorks_(job.approvedOn) ||
              dinhDangNgayVietnamWorks_(new Date().toISOString()),
            "Mới - chưa kiểm tra",
            "VietnamWorks"
          ]);

          existingLinks.add(normalizedLink);
          existingKeys.add(key);
        } catch (e) {
          soLoi++;
          Logger.log("Lỗi tin VietnamWorks: " + e.message);
        }
      });

      page++;
      if (page < soTrangTong && page < MAX_PAGES) Utilities.sleep(300);
    }

    if (rowsToAdd.length > 0) {
      sheet.getRange(
        sheet.getLastRow() + 1,
        1,
        rowsToAdd.length,
        12
      ).setValues(rowsToAdd);
    }

    Logger.log("========== KẾT QUẢ VIETNAMWORKS ==========");
    Logger.log("Tin mới đã nhập: " + rowsToAdd.length);
    Logger.log("Trùng link: " + soTrungLink);
    Logger.log("Trùng chức danh + công ty: " + soTrungNoiDung);
    Logger.log("Lỗi: " + soLoi);

  } finally {
    lock.releaseLock();
  }
}

/* =====================================================================
   NGUỒN MỚI: CVWORK.VN (robots.txt cho phép toàn bộ)
   - Trang 1 có JSON-LD JobPosting; trang 2 trở đi đọc trang chi tiết.
   - Chỉ lưu trích đoạn ngắn + link về nguồn, không lưu lương ước tính.
   - Bỏ trùng theo link và theo "chức danh + công ty".
   ===================================================================== */

function layDanhSachJobTuJsonLdCVWork_(html) {
  const scripts = html.match(
    /<script[^>]*application\/ld\+json[^>]*>[\s\S]*?<\/script>/gi
  ) || [];

  const jobs = [];

  scripts.forEach(function(script) {
    const content = script
      .replace(/^<script[^>]*>/i, "")
      .replace(/<\/script>$/i, "")
      .trim();

    try {
      const data = JSON.parse(content);
      const arr = Array.isArray(data) ? data : [data];

      arr.forEach(function(obj) {
        if (!obj || obj["@type"] !== "ItemList") return;

        (obj.itemListElement || []).forEach(function(el) {
          const job = el && el.item;
          if (job && job["@type"] === "JobPosting") jobs.push(job);
        });
      });
    } catch (e) {}
  });

  return jobs;
}

function htmlCVWorkSangText_(html) {
  return String(html || "")
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/(p|li|div|h\d)>/gi, "\n")
    .replace(/<li[^>]*>/gi, "• ")
    .replace(/<[^>]+>/g, " ")
    .replace(/&nbsp;/gi, " ")
    .replace(/&amp;/gi, "&")
    .replace(/&lt;/gi, "<")
    .replace(/&gt;/gi, ">")
    .replace(/&quot;/gi, '"')
    .replace(/&#39;|&apos;/gi, "'")
    .replace(/[ \t]+/g, " ")
    .replace(/ *\n */g, "\n")
    .trim();
}

function layDiaDiemCVWork_(job) {
  const loc = job && job.jobLocation;
  const places = Array.isArray(loc) ? loc : [loc];
  const names = [];

  places.forEach(function(place) {
    const addr = place && place.address ? place.address : place;
    if (!addr) return;
    const name = addr.addressLocality || addr.addressRegion || "";
    if (name && !names.includes(name)) names.push(name);
  });

  return names.join(", ") || "Hải Phòng";
}

function layChiTietCVWork_(url) {
  const response = UrlFetchApp.fetch(url, {
    muteHttpExceptions: true,
    followRedirects: true,
    timeoutSeconds: 15,
    headers: {
      "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/127.0.0.0 Safari/537.36",
      "Accept-Language": "vi"
    }
  });

  if (response.getResponseCode() !== 200) return null;

  const html = response.getContentText("UTF-8");

  let title = (html.match(/<h1[^>]*>([\s\S]*?)<\/h1>/i) || [])[1] || "";
  title = htmlCVWorkSangText_(title)
    .replace(/^Tuyển dụng\s+/i, "")
    .replace(/\s*-\s*Hải Phòng\s*$/i, "")
    .trim();

  const meta = (html.match(/<meta\s+name=["']description["']\s+content=["']([^"']+)["']/i) || [])[1] || "";
  const companyMatch = meta.match(/^Công ty\s+(.+?)\s+tuyển dụng việc làm/i);
  const company = companyMatch ? companyMatch[1].trim() : "";

  const pmeta = (html.match(/<span class="pmeta">([\s\S]*?)<\/span>\s*(?:<a|<\/div>)/i) || [])[1] || "";
  const locationMatch = pmeta.match(/<a[^>]*>([\s\S]*?)<\/a>/i);
  const location = locationMatch ? htmlCVWorkSangText_(locationMatch[1]) : "";

  const deadlineMatch = html.match(/class="jddl"[^>]*title="Hạn nộp\s+(\d{2}\/\d{2}\/\d{4})/i);
  const deadline = deadlineMatch ? deadlineMatch[1] : "";

  const descStart = html.indexOf('class="jdesc"');
  let moTa = "";
  if (descStart >= 0) {
    const descHtml = html.slice(descStart).replace(/^class="jdesc"\s*>\s*/i, "");
    const descEnd = descHtml.indexOf("</div>");
    moTa = htmlCVWorkSangText_(
      descEnd >= 0 ? descHtml.slice(0, descEnd) : descHtml.slice(0, 2000)
    );
  }

  return {
    title: title,
    company: company,
    location: location,
    deadline: deadline,
    moTa: moTa
  };
}

function nhapNguonCVWork() {
  const lock = LockService.getScriptLock();

  if (!lock.tryLock(30000)) {
    Logger.log("Đang có tiến trình khác chạy. Bỏ qua lần này.");
    return;
  }

  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet()
      .getSheetByName("ViecLam");

    if (!sheet) throw new Error("Không tìm thấy sheet ViecLam");

    const BASE = "https://cvwork.vn/viec-lam/tinh/hai-phong";
    const MAX_PAGES = 12; // quét tới trang 12; tin đã có sẽ bỏ qua nhanh
    const MAX_DETAIL_FETCH = 150;

    const lastRow = sheet.getLastRow();
    const existingLinks = new Set();
    const existingKeys = new Set();

    if (lastRow >= 2) {
      const oldRows = sheet.getRange(2, 1, lastRow - 1, 11)
        .getDisplayValues();

      oldRows.forEach(function(row) {
        const oldLink = String(row[8] || "").trim()
          .split("?")[0].replace(/\/+$/, "").toLowerCase();
        if (oldLink) existingLinks.add(oldLink);

        const key = chuanHoaKhoaTrung_(row[1]) + "|" + chuanHoaKhoaTrung_(row[2]);
        if (key !== "|") existingKeys.add(key);
      });
    }

    const rowsToAdd = [];
    let soTrung = 0;
    let soLoi = 0;
    let soDaTaiChiTiet = 0;

    function themTin_(maTin, title, company, khuVuc, luong, tomTat, hanNop, link, ngay) {
      if (!maTin || !title || !company || !link) return;

      const normLink = link.split("?")[0].replace(/\/+$/, "").toLowerCase();
      if (existingLinks.has(normLink)) { soTrung++; return; }

      const key = chuanHoaKhoaTrung_(title) + "|" + chuanHoaKhoaTrung_(company);
      if (existingKeys.has(key)) { soTrung++; return; }

      rowsToAdd.push([
        maTin,
        title,
        company,
        khuVuc || "Hải Phòng",
        luong || "Thỏa thuận",
        taoTrichDoan_(tomTat),
        "",
        hanNop || "",
        link,
        ngay || "",
        "Mới - chưa kiểm tra",
        "CV Work"
      ]);

      existingLinks.add(normLink);
      existingKeys.add(key);
    }

    // Trang 1: có JSON-LD JobPosting đầy đủ
    try {
      const res = UrlFetchApp.fetch(BASE, {
        muteHttpExceptions: true,
        followRedirects: true,
        timeoutSeconds: 20,
        headers: {
          "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/127.0.0.0 Safari/537.36",
          "Accept-Language": "vi"
        }
      });

      if (res.getResponseCode() === 200) {
        const jobs = layDanhSachJobTuJsonLdCVWork_(res.getContentText("UTF-8"));
        Logger.log("CV Work trang 1: " + jobs.length + " tin JSON-LD");

        jobs.forEach(function(job) {
          try {
            const id = job.identifier && job.identifier.value ? String(job.identifier.value) : "";
            const link = String(job.url || "").trim();
            const title = String(job.title || "").trim();
            const company = job.hiringOrganization
              ? String(job.hiringOrganization.name || "").trim()
              : "";
            const khuVuc = layDiaDiemCVWork_(job);
            const hanNop = job.validThrough
              ? dinhDangNgayVietnamWorks_(String(job.validThrough).substring(0, 10) + "T00:00:00+07:00")
              : "";
            const ngay = dinhDangNgayVietnamWorks_(
              job.datePosted ? String(job.datePosted).substring(0, 10) + "T00:00:00+07:00" : ""
            );

            themTin_(
              "CVW-" + id,
              title,
              company,
              khuVuc,
              "Thỏa thuận",
              String(job.description || ""),
              hanNop,
              link,
              ngay
            );
          } catch (e) {
            soLoi++;
          }
        });
      } else {
        Logger.log("CV Work trang 1: HTTP " + res.getResponseCode());
        soLoi++;
      }
    } catch (e) {
      Logger.log("Lỗi trang 1 CV Work: " + e.message);
      soLoi++;
    }

    // Trang 2 trở đi: đọc link tin rồi tải trang chi tiết
    for (let page = 2; page <= MAX_PAGES; page++) {
      if (soDaTaiChiTiet >= MAX_DETAIL_FETCH) break;

      preTrang:
      {
        const pageUrl = BASE + "/trang-" + page;
        let pageHtml;

        try {
          const res = UrlFetchApp.fetch(pageUrl, {
            muteHttpExceptions: true,
            followRedirects: true,
            timeoutSeconds: 20,
            headers: {
              "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/127.0.0.0 Safari/537.36",
              "Accept-Language": "vi"
            }
          });

          if (res.getResponseCode() !== 200) continue;
          pageHtml = res.getContentText("UTF-8");
        } catch (e) {
          soLoi++;
          continue;
        }

        const links = [...new Set(
          (pageHtml.match(/https:\/\/cvwork\.vn\/viec-lam\/viec\/[a-z0-9-]+-\d+/gi) || [])
            .map(function(x) { return x.toLowerCase(); })
        )];

        Logger.log("CV Work trang " + page + ": " + links.length + " link tin");

        for (let i = 0; i < links.length; i++) {
          if (soDaTaiChiTiet >= MAX_DETAIL_FETCH) break;

          const link = links[i];
          const normLink = link.replace(/\/+$/, "");

          if (existingLinks.has(normLink)) { soTrung++; continue; }

          const idMatch = link.match(/-(\d+)$/);
          if (!idMatch) continue;

          try {
            const chiTiet = layChiTietCVWork_(link);
            soDaTaiChiTiet++;
            Utilities.sleep(150);

            if (!chiTiet || !chiTiet.title || !chiTiet.company) {
              soLoi++;
              continue;
            }

            themTin_(
              "CVW-" + idMatch[1],
              chiTiet.title,
              chiTiet.company,
              chiTiet.location,
              "Thỏa thuận",
              chiTiet.moTa,
              chiTiet.deadline,
              link,
              dinhDangNgayVietnamWorks_(new Date().toISOString())
            );
          } catch (e) {
            soLoi++;
          }
        }
      }
    }

    if (rowsToAdd.length > 0) {
      sheet.getRange(
        sheet.getLastRow() + 1,
        1,
        rowsToAdd.length,
        12
      ).setValues(rowsToAdd);
    }

    Logger.log("========== KẾT QUẢ CV WORK ==========");
    Logger.log("Tin mới đã nhập: " + rowsToAdd.length);
    Logger.log("Tin trùng bỏ qua: " + soTrung);
    Logger.log("Đã tải trang chi tiết: " + soDaTaiChiTiet);
    Logger.log("Lỗi: " + soLoi);

  } finally {
    lock.releaseLock();
  }
}

/**
 * Tạo trigger chạy riêng nguồn CV Work mỗi 60 phút.
 * Chạy hàm này 1 lần trong Apps Script là xong.
 */
function caiDatTriggerCVWork() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === "nhapNguonCVWork") {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger("nhapNguonCVWork")
    .timeBased()
    .everyHours(1)
    .create();

  Logger.log("Đã tạo trigger CV Work mỗi 60 phút.");
}

/**
 * Tạo trigger chạy riêng nguồn VietnamWorks mỗi 30 phút.
 * Chạy hàm này 1 lần trong Apps Script là xong.
 */
function caiDatTriggerVietnamWorks() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(t) {
    if (t.getHandlerFunction() === "nhapNguonVietnamWorks") {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger("nhapNguonVietnamWorks")
    .timeBased()
    .everyMinutes(30)
    .create();

  Logger.log("Đã tạo trigger VietnamWorks mỗi 30 phút.");
}
