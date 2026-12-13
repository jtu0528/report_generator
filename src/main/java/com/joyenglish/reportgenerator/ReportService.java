package com.joyenglish.reportgenerator;

import com.openhtmltopdf.pdfboxout.PdfRendererBuilder;
import org.apache.poi.ss.usermodel.*;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.stereotype.Service;
import org.springframework.web.multipart.MultipartFile;
import org.thymeleaf.TemplateEngine;
import org.thymeleaf.context.Context;

import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.InputStream;
import java.text.DecimalFormat;
import java.util.*;

@Service
public class ReportService {

    @Autowired
    private TemplateEngine templateEngine;

    public byte[] generateReportPdf(String targetYear, String targetMonth, List<ProjectReportRequest> projects,
                                    MultipartFile excelMain, MultipartFile excelEnrollment,
                                    MultipartFile excelHistory) throws Exception {

        Map<String, Object> dataModel = new HashMap<>();
        dataModel.put("branchName", "新昌隆");

        // 0. 過濾專案報告：剔除未填寫、空字串或僅填寫「無」的項目
        List<ProjectReportRequest> validProjects = new ArrayList<>();
        if (projects != null) {
            for (ProjectReportRequest proj : projects) {
                if (proj != null && proj.getName() != null && !proj.getName().trim().isEmpty()) {
                    List<String> validItems = new ArrayList<>();
                    if (proj.getItems() != null) {
                        for (String item : proj.getItems()) {
                            if (item != null && !item.trim().isEmpty() && !"無".equals(item.trim())) {
                                validItems.add(item.trim());
                            }
                        }
                    }
                    if (!validItems.isEmpty()) {
                        proj.setItems(validItems);
                        validProjects.add(proj);
                    }
                }
            }
        }
        dataModel.put("projects", validProjects);

        // 學生人數報告指標（步驟 1 建立，步驟 2 再補上國高中/小六人數）
        Map<String, String> studentStats = new HashMap<>();

        // 1. 解析【綜合統計明細檔】(學生人數報告 + 流失原因明細)
        int year;
        try (InputStream is = excelMain.getInputStream()) {
            Workbook wb = WorkbookFactory.create(is);

            // 決定報告年度：使用者輸入的年度 vs. 統計明細檔內的年度，不一致就報錯
            year = resolveReportYear(targetYear, targetMonth, excelMain.getOriginalFilename(), wb);
            dataModel.put("reportYear", year);
            dataModel.put("reportTitle", "龍安/榮富/新昌隆 校務部工作月報告 " + year + " 年 " + targetMonth);

            // 流失名冊 (自動過濾標題列與空白列)
            String churnSheetName = targetMonth + "學生流失原因";
            Sheet churnSheet = wb.getSheet(churnSheetName);
            if (churnSheet == null) {
                throw new RuntimeException("匯出失敗：在統計檔中找不到「" + churnSheetName + "」工作表！");
            }
            List<Map<String, String>> churnList = readChurnList(churnSheet);
            dataModel.put("churnList", churnList);

            // 學生人數報告指標 (自動動態計算 TJ, MJ, ERE, BM)
            studentStats = readStudentStatsDynamically(wb, targetMonth, churnList.size());
        }

        // 2. 解析【招生人數 + 各年級統計】(100% 動態欄位架構，支援未來班級代號變更)
        try (InputStream is = excelEnrollment.getInputStream()) {
            Workbook wb = WorkbookFactory.create(is);

            // 2-1. 各年級統計：國高中人數、國小生人數、小六人數
            studentStats.putAll(readGradeStats(wb, targetMonth));

            // 2-2. 每月招生人數
            Map<String, Object> enrollmentData = readMonthlyEnrollmentDynamic(wb);
            dataModel.put("enrollmentHeaders", enrollmentData.get("headers"));
            dataModel.put("monthlyEnrollmentRows", enrollmentData.get("rows"));
            dataModel.put("enrollmentTotalRow", enrollmentData.get("totalRow"));
        }

        dataModel.put("studentStats", studentStats);

        // 3. 解析【歷年統計】(報告年度往前共 5 年，例如 115 → 111~115)
        try (InputStream is = excelHistory.getInputStream()) {
            Workbook wb = WorkbookFactory.create(is);
            Map<String, Object> historyData = readHistoricalStatsComplete(wb, year);
            dataModel.put("historicalStats", historyData.get("list"));
            dataModel.put("historicalAvg", historyData.get("avg"));
            dataModel.put("historyYears", historyData.get("years"));
        }

        // 4. Thymeleaf 渲染 HTML
        Context context = new Context();
        context.setVariables(dataModel);
        String htmlContent = templateEngine.process("report_template", context);

        // 5. OpenHTMLToPDF 轉存 PDF
        ByteArrayOutputStream os = new ByteArrayOutputStream();
        PdfRendererBuilder builder = new PdfRendererBuilder();
        builder.useFastMode();

        File fontFile = new File("C:/Windows/Fonts/msjh.ttc");
        if (fontFile.exists()) {
            builder.useFont(fontFile, "msjh");
        }

        builder.withHtmlContent(htmlContent, "/");
        builder.toStream(os);
        builder.run();

        return os.toByteArray();
    }

    // =========================================================================
    // 0. 決定報告年度（民國年）
    //    來源：使用者輸入的 targetYear、統計明細檔檔名（例「115年學生人數統計明細.xls」）、
    //          月報工作表內的日期標題（例「115年10月1日~10月31日」）
    //    - 有輸入年度：檔案內找得到年份但不一致 → 報錯，避免傳錯年度的檔案
    //    - 沒輸入年度：直接採用檔案內的年份；都找不到 → 報錯請使用者輸入
    // =========================================================================
    private static final java.util.regex.Pattern ROC_YEAR =
            java.util.regex.Pattern.compile("(1\\d{2})\\s*年");

    private int resolveReportYear(String targetYear, String targetMonth, String fileName, Workbook wb) {
        Integer input = null;
        if (targetYear != null && !targetYear.trim().isEmpty() && !"null".equals(targetYear.trim())) {
            String digits = targetYear.replaceAll("[^0-9]", "");
            if (digits.isEmpty()) throw new RuntimeException("年度格式錯誤：「" + targetYear + "」，請輸入民國年，例如 115");
            input = Integer.parseInt(digits);
            if (input > 1911) input -= 1911;   // 輸入西元年也接受
        }

        Integer fromFileName = findRocYear(fileName);
        Integer fromSheet = null;
        Sheet monthSheet = wb.getSheet(targetMonth + "學生流動月報");
        if (monthSheet != null) {
            for (int r = 0; r <= Math.min(10, monthSheet.getLastRowNum()) && fromSheet == null; r++) {
                Row row = monthSheet.getRow(r);
                if (row == null) continue;
                for (int c = 0; c < row.getLastCellNum() && fromSheet == null; c++) {
                    fromSheet = findRocYear(ExcelHelper.getCellValue(row.getCell(c)));
                }
            }
        }

        if (input != null) {
            if (fromFileName != null && !fromFileName.equals(input)) {
                throw new RuntimeException("年度不一致：您選擇的是 " + input + " 年，但上傳的統計明細檔是「" + fileName + "」（"
                        + fromFileName + " 年）。請確認檔案或年度。");
            }
            if (fromSheet != null && !fromSheet.equals(input)) {
                throw new RuntimeException("年度不一致：您選擇的是 " + input + " 年，但統計明細檔「" + targetMonth
                        + "學生流動月報」內的日期是 " + fromSheet + " 年。請確認檔案或年度。");
            }
            return input;
        }
        if (fromSheet != null) return fromSheet;
        if (fromFileName != null) return fromFileName;
        throw new RuntimeException("無法判斷報告年度：請在畫面上輸入年度（例如 115）。");
    }

    private Integer findRocYear(String text) {
        if (text == null) return null;
        java.util.regex.Matcher m = ROC_YEAR.matcher(text);
        return m.find() ? Integer.valueOf(m.group(1)) : null;
    }

    // =========================================================================
    // 1. 動態讀取學生人數報告
    // =========================================================================
    private Map<String, String> readStudentStatsDynamically(Workbook wb, String targetMonth, int actualChurnCount) {
        Map<String, String> stats = new HashMap<>();
        stats.put("month", targetMonth);
        stats.put("totalStudents", "0");
        stats.put("avgStudents", "0");
        stats.put("classCount", "0");
        stats.put("TJ", "0");
        stats.put("MJ", "0");
        stats.put("ERE", "0");
        stats.put("BM", "0");
        stats.put("juniorSeniorHigh", "");
        stats.put("gradeJuniorHigh", "");
        stats.put("gradePrimary", "");
        stats.put("churnCount", String.valueOf(actualChurnCount));
        stats.put("churnRate", "0.00%");

        // A. 讀取月報合計
        Sheet monthSheet = wb.getSheet(targetMonth + "學生流動月報");
        double lastMonthTotal = 0;
        if (monthSheet != null) {
            // 依表頭找「上月人數」「本月人數」欄位（有些月份少了「本月招生」等欄，位置會往前移）
            int lastMonthCol = 5, thisMonthCol = 11;
            for (int r = 0; r <= Math.min(10, monthSheet.getLastRowNum()); r++) {
                Row row = monthSheet.getRow(r);
                if (row == null) continue;
                boolean found = false;
                for (int c = 0; c < row.getLastCellNum(); c++) {
                    String h = normalizeHeader(ExcelHelper.getCellValue(row.getCell(c)));
                    if (h.equals("上月人數")) { lastMonthCol = c; found = true; }
                    else if (h.equals("本月人數")) { thisMonthCol = c; found = true; }
                }
                if (found) break;
            }

            for (int r = 0; r <= monthSheet.getLastRowNum(); r++) {
                Row row = monthSheet.getRow(r);
                if (row == null) continue;

                String c0 = ExcelHelper.getCellValue(row.getCell(0));
                String c4 = ExcelHelper.getCellValue(row.getCell(4));

                if (c4.contains("合") && c4.contains("計")) {
                    try {
                        lastMonthTotal = Double.parseDouble(ExcelHelper.getCellValue(row.getCell(lastMonthCol)));
                    } catch (Exception ignored) {}
                    stats.put("totalStudents", ExcelHelper.getCellValue(row.getCell(thisMonthCol)));
                }

                if (c0.contains("班級數")) {
                    stats.put("classCount", ExcelHelper.getCellValue(row.getCell(2)));
                } else if (c0.contains("平均人數")) {
                    try {
                        double avg = Double.parseDouble(ExcelHelper.getCellValue(row.getCell(2)));
                        stats.put("avgStudents", new DecimalFormat("#.0").format(avg));
                    } catch (Exception e) {
                        stats.put("avgStudents", ExcelHelper.getCellValue(row.getCell(2)));
                    }
                }
            }
        }

        // B. 計算流失率
        if (lastMonthTotal > 0 && actualChurnCount > 0) {
            double rate = (actualChurnCount / lastMonthTotal) * 100.0;
            stats.put("churnRate", new DecimalFormat("0.00").format(rate) + "%");
        }

        // C. 加總明細班型（動態掃描前 5 列以精準定位 TJ/MJ/菁英/BM 欄位）
        Sheet detailSheet = wb.getSheet(targetMonth + "學生流動明細");
        if (detailSheet != null) {
            int headerRowIdx = -1;
            int tjCol = -1, mjCol = -1, ereCol = -1, bmCol = -1;

            for (int r = 0; r <= Math.min(5, detailSheet.getLastRowNum()); r++) {
                Row row = detailSheet.getRow(r);
                if (row == null) continue;
                for (int c = 0; c < row.getLastCellNum(); c++) {
                    String h = ExcelHelper.getCellValue(row.getCell(c));
                    if ("TJ".equalsIgnoreCase(h)) tjCol = c;
                    else if ("MJ".equalsIgnoreCase(h)) mjCol = c;
                    else if ("菁英".equalsIgnoreCase(h) || h.contains("菁英")) ereCol = c;
                    else if ("BM".equalsIgnoreCase(h)) bmCol = c;
                }
                if (tjCol != -1) {
                    headerRowIdx = r;
                    break;
                }
            }

            if (headerRowIdx != -1) {
                int tjSum = 0, mjSum = 0, ereSum = 0, bmSum = 0;
                // 標籤欄位範圍：TJ/MJ/菁英/BM 中最左邊那欄之前的欄位（班別、老師等文字欄）
                int firstDataCol = tjCol;
                for (int c : new int[]{mjCol, ereCol, bmCol}) {
                    if (c >= 0 && c < firstDataCol) firstDataCol = c;
                }
                Set<String> seenClasses = new HashSet<>();

                for (int r = headerRowIdx + 1; r <= detailSheet.getLastRowNum(); r++) {
                    Row row = detailSheet.getRow(r);
                    if (row == null) continue;

                    // 再次出現 TJ 表頭 = 下方還有第二張表（例如上月/本月並列），到此為止
                    if ("TJ".equalsIgnoreCase(ExcelHelper.getCellValue(row.getCell(tjCol)))) break;

                    // 把標籤欄位的文字串起來判斷是否為合計/總計/小計列
                    StringBuilder label = new StringBuilder();
                    for (int c = 0; c < firstDataCol; c++) {
                        label.append(ExcelHelper.getCellValue(row.getCell(c)));
                    }
                    String labelText = normalizeHeader(label.toString());
                    if (labelText.contains("合計") || labelText.contains("總計") || labelText.contains("總和")) break;
                    if (labelText.contains("計")) continue;   // 小計等

                    String className = ExcelHelper.getCellValue(row.getCell(2));
                    if (className.isEmpty() || className.contains("班別") || className.contains("合")) continue;

                    // 班別代號一定含英文字母（Y5L、RY12N、A1D…）。
                    // 明細表下方有一列沒標「合計」的加總列，班別欄是公式算出的 0，必須排除，否則人數會變兩倍
                    if (!className.matches(".*[A-Za-z].*")) continue;

                    // 同一個班別只算一次，避免名冊重複列造成加倍
                    if (!seenClasses.add(normalizeHeader(className))) continue;

                    tjSum += parseCellInt(row, tjCol);
                    mjSum += parseCellInt(row, mjCol);
                    ereSum += parseCellInt(row, ereCol);
                    bmSum += parseCellInt(row, bmCol);
                }

                stats.put("TJ", String.valueOf(tjSum));
                stats.put("MJ", String.valueOf(mjSum));
                stats.put("ERE", String.valueOf(ereSum));
                stats.put("BM", String.valueOf(bmSum));
            }
        }

        return stats;
    }

    private int parseCellInt(Row row, int colIdx) {
        if (colIdx < 0) return 0;
        try {
            String val = ExcelHelper.getCellValue(row.getCell(colIdx));
            if (val.isEmpty()) return 0;
            return (int) Double.parseDouble(val);
        } catch (Exception e) {
            return 0;
        }
    }

    // =========================================================================
    // 2. 智慧讀取每月招生人數（完全動態表頭與欄位，不受未來班級更名影響）
    // =========================================================================
    private Map<String, Object> readMonthlyEnrollmentDynamic(Workbook wb) {
        Map<String, Object> result = new HashMap<>();
        List<String> headers = new ArrayList<>();
        List<List<String>> rows = new ArrayList<>();
        List<String> totalRow = null;

        // 新版工作表名稱為「招生人數」，舊版為「學生人數目標及成果」，都找不到就用第一個工作表
        Sheet sheet = wb.getSheet("招生人數");
        if (sheet == null) sheet = wb.getSheet("學生人數目標及成果");
        if (sheet == null) sheet = wb.getSheetAt(0);

        int startRow = -1;
        int monthCol = -1;

        for (int r = 0; r <= sheet.getLastRowNum(); r++) {
            Row row = sheet.getRow(r);
            if (row == null) continue;
            for (int c = 0; c < row.getLastCellNum(); c++) {
                String val = ExcelHelper.getCellValue(row.getCell(c));
                if ("招生人數".equals(val) || val.contains("招生人數")) {
                    startRow = r;
                    monthCol = c;
                    break;
                }
            }
            if (startRow != -1) break;
        }

        if (startRow != -1 && monthCol != -1) {
            Row headerRow = sheet.getRow(startRow);
            int colCount = 0;

            for (int c = monthCol; c < headerRow.getLastCellNum(); c++) {
                String h = ExcelHelper.getCellValue(headerRow.getCell(c));
                if (h.isEmpty()) {
                    if (c > monthCol) break;
                }
                headers.add(h);
                colCount++;
                if (c > monthCol && (h.contains("總") || h.contains("計"))) {
                    break;
                }
            }

            for (int r = startRow + 1; r <= sheet.getLastRowNum(); r++) {
                Row row = sheet.getRow(r);
                if (row == null) continue;

                String monthVal = ExcelHelper.getCellValue(row.getCell(monthCol));
                if (monthVal.isEmpty()) continue;

                List<String> rowData = new ArrayList<>();
                for (int i = 0; i < colCount; i++) {
                    rowData.add(ExcelHelper.getCellValue(row.getCell(monthCol + i)));
                }

                if (monthVal.contains("總計") || monthVal.contains("合計")) {
                    totalRow = rowData;
                    break;
                } else {
                    rows.add(rowData);
                }
            }
        }

        result.put("headers", headers);
        result.put("rows", rows);
        result.put("totalRow", totalRow);
        return result;
    }

    // =========================================================================
    // 2-1. 讀取「各年級統計」：國高中人數、國小生人數、小六人數
    //      表頭與欄位位置皆動態尋找，月份列以 A 欄等於 targetMonth（例如「10月」）比對
    // =========================================================================
    private Map<String, String> readGradeStats(Workbook wb, String targetMonth) {
        Map<String, String> result = new HashMap<>();
        result.put("juniorSeniorHigh", "");   // 國、高中人數
        result.put("gradePrimary", "");       // 國小/小六生人數，格式：289/61
        result.put("primaryTotal", "");       // 國小生人數
        result.put("gradeSix", "");           // 小六人數

        // A. 找工作表：優先用名稱，找不到就掃描哪個工作表有「國高中人數」表頭
        Sheet sheet = wb.getSheet("各年級統計");
        if (sheet == null) {
            for (int i = 0; i < wb.getNumberOfSheets(); i++) {
                if (findHeaderRow(wb.getSheetAt(i)) != -1) {
                    sheet = wb.getSheetAt(i);
                    break;
                }
            }
        }
        if (sheet == null) return result;

        int headerRowIdx = findHeaderRow(sheet);
        if (headerRowIdx == -1) return result;

        // B. 動態定位欄位
        int highCol = -1, primaryCol = -1, sixCol = -1;
        Row headerRow = sheet.getRow(headerRowIdx);
        for (int c = 0; c < headerRow.getLastCellNum(); c++) {
            String h = normalizeHeader(ExcelHelper.getCellValue(headerRow.getCell(c)));
            if (h.equals("國高中人數")) highCol = c;
            else if (h.equals("國小生人數")) primaryCol = c;
            else if (h.equals("小六")) sixCol = c;
        }

        // C. 找到目標月份那一列
        String month = targetMonth == null ? "" : targetMonth.trim();
        for (int r = headerRowIdx + 1; r <= sheet.getLastRowNum(); r++) {
            Row row = sheet.getRow(r);
            if (row == null) continue;
            if (!month.equals(ExcelHelper.getCellValue(row.getCell(0)).trim())) continue;

            String high = toIntString(row, highCol);
            String primary = toIntString(row, primaryCol);
            String six = toIntString(row, sixCol);

            result.put("juniorSeniorHigh", high);
            result.put("primaryTotal", primary);
            result.put("gradeSix", six);
            result.put("gradePrimary", six);
            break;
        }
        return result;
    }

    // 在前 5 列內找含有「國高中人數」的表頭列，找不到回傳 -1
    private int findHeaderRow(Sheet sheet) {
        if (sheet == null) return -1;
        for (int r = 0; r <= Math.min(5, sheet.getLastRowNum()); r++) {
            Row row = sheet.getRow(r);
            if (row == null) continue;
            for (int c = 0; c < row.getLastCellNum(); c++) {
                if (normalizeHeader(ExcelHelper.getCellValue(row.getCell(c))).equals("國高中人數")) {
                    return r;
                }
            }
        }
        return -1;
    }

    // 去除空白、換行與頓號，避免「國、高中 人數」這類寫法比對失敗
    private String normalizeHeader(String s) {
        return s == null ? "" : s.replaceAll("[\\s、，,]", "");
    }

    // 讀整數字串；空白或 0 一律回傳空字串（月份尚無資料時不顯示 0）
    private String toIntString(Row row, int colIdx) {
        if (colIdx < 0) return "";
        try {
            String val = ExcelHelper.getCellValue(row.getCell(colIdx));
            if (val == null || val.trim().isEmpty()) return "";
            long n = Math.round(Double.parseDouble(val.trim()));
            return n == 0 ? "" : String.valueOf(n);
        } catch (Exception e) {
            return "";
        }
    }

    // =========================================================================
    // 3. 讀取歷年月底人數（動態：自動找所有「XXX~YYY年」工作表，取報告年度往前 HISTORY_YEARS 年）
    //    - 年份從「年月」那一列讀出，不依賴固定欄位編號
    //    - 「總人數 / 班級數 / 班平均人數」依上方群組標題定位欄位
    //    - 名稱年份較新的工作表優先（同一年份出現在多張表時以新表為準）
    //    - 結束年份 = 報告年度（例如 115 → 111~115），與 Excel 已填到哪一年無關
    // =========================================================================
    private static final int HISTORY_YEARS = 5;
    private static final java.util.regex.Pattern RANGE_SHEET =
            java.util.regex.Pattern.compile("(\\d+)\\s*[~～\\-－]\\s*(\\d+)");

    private Map<String, Object> readHistoricalStatsComplete(Workbook wb, int endYear) {
        // year -> (month 1~12，0 代表「平均」列) -> {總人數, 班級數, 班平均}
        Map<Integer, Map<Integer, String[]>> byYear = new HashMap<>();

        // 依工作表名稱的結束年份排序：沒有年份的先處理，新的後處理（後者覆蓋前者）
        List<Sheet> sheets = new ArrayList<>();
        for (int i = 0; i < wb.getNumberOfSheets(); i++) sheets.add(wb.getSheetAt(i));
        sheets.sort(Comparator.comparingInt(this::sheetEndYear));
        for (Sheet s : sheets) parseTrendSheet(s, byYear);

        // 歷年統計檔必須有報告年度的欄位，否則代表傳錯檔案（或還沒新增該年度工作表）
        if (!byYear.containsKey(endYear)) {
            List<Integer> found = new ArrayList<>(byYear.keySet());
            Collections.sort(found);
            String range = found.isEmpty() ? "無" : found.get(0) + "~" + found.get(found.size() - 1);
            throw new RuntimeException("歷年統計檔中找不到 " + endYear + " 年的欄位（檔案內的年份範圍：" + range
                    + "）。請確認上傳的是正確的「學生人數趨勢分析」檔。");
        }
        int latestYear = endYear;

        List<String> years = new ArrayList<>();
        List<Map<String, Object>> list = new ArrayList<>();
        Map<String, Object> avgRow = new HashMap<>();

        if (latestYear > 0) {
            List<Integer> yearNums = new ArrayList<>();
            for (int y = latestYear - HISTORY_YEARS + 1; y <= latestYear; y++) {
                yearNums.add(y);
                years.add(String.valueOf(y));
            }
            for (int m = 1; m <= 12; m++) {
                list.add(buildHistoryRow(m + "月", m, yearNums, byYear));
            }
            avgRow = buildHistoryRow("平均", 0, yearNums, byYear);
        }

        Map<String, Object> result = new HashMap<>();
        result.put("years", years);   // 表頭年份，例如 [111,112,113,114,115]
        result.put("list", list);
        result.put("avg", avgRow);
        return result;
    }

    // 每一列同時提供 cells（依年份順序的 List，給 th:each 用）以及 y111、y112... 鍵值
    private Map<String, Object> buildHistoryRow(String label, int monthKey, List<Integer> years,
                                                Map<Integer, Map<Integer, String[]>> byYear) {
        Map<String, Object> row = new HashMap<>();
        List<String> cells = new ArrayList<>();
        row.put("month", label);
        for (int y : years) {
            String[] v = byYear.getOrDefault(y, Collections.emptyMap()).get(monthKey);
            String text = (v == null) ? "" : formatHistory(v[0], v[1], v[2]);
            cells.add(text);
            row.put("y" + y, text);
        }
        row.put("cells", cells);
        return row;
    }

    // 解析單一趨勢分析工作表，結果寫入 byYear（已存在的年份會被覆蓋）
    private void parseTrendSheet(Sheet sheet, Map<Integer, Map<Integer, String[]>> byYear) {
        if (sheet == null) return;

        // A. 找「年月」那一列（年份列）
        int yearRowIdx = -1;
        for (int r = 0; r <= Math.min(10, sheet.getLastRowNum()); r++) {
            Row row = sheet.getRow(r);
            if (row != null && normalizeHeader(ExcelHelper.getCellValue(row.getCell(0))).equals("年月")) {
                yearRowIdx = r;
                break;
            }
        }
        if (yearRowIdx < 1) return;

        Row yearRow = sheet.getRow(yearRowIdx);
        Row groupRow = sheet.getRow(yearRowIdx - 1);   // 「總人數」「班級數」等群組標題（合併儲存格，值在第一欄）
        if (groupRow == null) return;

        // B. 依群組標題 + 年份定位欄位
        Map<Integer, Integer> totalCol = new HashMap<>(), classCol = new HashMap<>(), avgCol = new HashMap<>();
        String group = "";
        for (int c = 1; c < yearRow.getLastCellNum(); c++) {
            String g = normalizeHeader(ExcelHelper.getCellValue(groupRow.getCell(c)));
            if (!g.isEmpty()) group = g;

            int year = parseYear(ExcelHelper.getCellValue(yearRow.getCell(c)));
            if (year <= 0) continue;

            if (group.contains("總人數") || group.contains("月底人數")) totalCol.put(year, c);
            else if (group.contains("班級數")) classCol.put(year, c);
            else if (group.contains("班平均") || group.contains("班平數")) avgCol.put(year, c);
        }
        if (totalCol.isEmpty()) return;

        // C. 逐列讀取 1~12 月與「平均」列
        for (int r = yearRowIdx + 1; r <= sheet.getLastRowNum(); r++) {
            Row row = sheet.getRow(r);
            if (row == null) continue;
            String first = normalizeHeader(ExcelHelper.getCellValue(row.getCell(0)));

            int monthKey;
            if (first.equals("平均")) {
                monthKey = 0;
            } else {
                int m = parseYear(first.replace("月", ""));
                if (m < 1 || m > 12) continue;
                monthKey = m;
            }

            for (Map.Entry<Integer, Integer> e : totalCol.entrySet()) {
                int y = e.getKey();
                String[] v = {
                    ExcelHelper.getCellValue(row.getCell(e.getValue())),
                    classCol.containsKey(y) ? ExcelHelper.getCellValue(row.getCell(classCol.get(y))) : "",
                    avgCol.containsKey(y) ? ExcelHelper.getCellValue(row.getCell(avgCol.get(y))) : ""
                };
                byYear.computeIfAbsent(y, k -> new HashMap<>()).put(monthKey, v);
            }
            if (monthKey == 0) break;   // 平均列之後是其他區塊，不再讀
        }
    }

    // 從工作表名稱取結束年份，例如「111~115年」→ 115；沒有年份回傳 -1
    private int sheetEndYear(Sheet sheet) {
        java.util.regex.Matcher m = RANGE_SHEET.matcher(sheet.getSheetName());
        return m.find() ? Integer.parseInt(m.group(2)) : -1;
    }

    private int parseYear(String s) {
        try {
            if (s == null || s.trim().isEmpty()) return -1;
            double d = Double.parseDouble(s.trim());
            return (d == Math.floor(d)) ? (int) d : -1;
        } catch (Exception e) {
            return -1;
        }
    }

    // 核心修復：嚴謹處理缺漏欄位，不再產生 352()/ 這種破圖格式
    private String formatHistory(String totalStr, String classStr, String avgStr) {
        totalStr = totalStr == null ? "" : totalStr.trim();
        classStr = classStr == null ? "" : classStr.trim();
        avgStr = avgStr == null ? "" : avgStr.trim();

        if (totalStr.isEmpty() || totalStr.equals("0")) return "";

        try {
            double tot = Double.parseDouble(totalStr);
            if (tot <= 0) return "";
            long totRound = Math.round(tot);

            // 若班級數有值
            if (!classStr.isEmpty()) {
                double cls = Double.parseDouble(classStr);
                long clsRound = Math.round(cls);

                // 若班平均也有值，直接採用
                if (!avgStr.isEmpty()) {
                    double avg = Double.parseDouble(avgStr);
                    String avgFmt = (avg == Math.floor(avg)) ? String.valueOf((long) avg) : new DecimalFormat("#.0").format(avg);
                    return totRound + "(" + clsRound + ")/" + avgFmt;
                } else if (clsRound > 0) {
                    // 若班平均為空或公式報錯，由程式自動除法補算
                    double autoAvg = tot / (double) clsRound;
                    return totRound + "(" + clsRound + ")/" + new DecimalFormat("#.0").format(autoAvg);
                }
                return totRound + "(" + clsRound + ")";
            }

            // 若完全沒填班級數，僅回傳總人數，不帶括號與斜線
            return String.valueOf(totRound);

        } catch (Exception e) {
            // 例外防呆：只在兩者皆存在時才拼裝，絕不輸出空括號
            if (!classStr.isEmpty() && !avgStr.isEmpty()) {
                return totalStr + "(" + classStr + ")/" + avgStr;
            } else if (!classStr.isEmpty()) {
                return totalStr + "(" + classStr + ")";
            }
            return totalStr;
        }
    }

    // =========================================================================
    // 4. 讀取流失名冊（過濾標題列與空白列，依真實名冊動態增減列數）
    // =========================================================================
    private List<Map<String, String>> readChurnList(Sheet sheet) {
        List<Map<String, String>> list = new ArrayList<>();
        if (sheet == null) return list;

        int serialNo = 1;
        for (int i = 0; i <= sheet.getLastRowNum(); i++) {
            Row row = sheet.getRow(i);
            if (row == null) continue;

            String studentName = ExcelHelper.getCellValue(row.getCell(4));
            if (studentName.isEmpty() || "學生姓名".equals(studentName) || studentName.contains("姓名")) {
                continue;
            }

            Map<String, String> data = new HashMap<>();
            data.put("no", String.valueOf(serialNo++));
            data.put("date", ExcelHelper.getCellValue(row.getCell(1)));
            data.put("teacher", ExcelHelper.getCellValue(row.getCell(2)));
            data.put("classType", ExcelHelper.getCellValue(row.getCell(3)));
            data.put("studentName", studentName);
            data.put("reason", ExcelHelper.getCellValue(row.getCell(7)));
            list.add(data);
        }
        return list;
    }
}