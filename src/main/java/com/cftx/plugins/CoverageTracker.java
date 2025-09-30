package com.cftx.plugins;

/**
 * 基于Java的代码覆盖率追踪系统
 * 可以获取JaCoCo覆盖率报告数据并按开发者生成Excel报告
 */


import lombok.extern.slf4j.Slf4j;
import org.apache.commons.io.FileUtils;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.NodeList;

import javax.xml.parsers.DocumentBuilder;
import javax.xml.parsers.DocumentBuilderFactory;
import java.io.*;
import java.nio.file.FileSystems;
import java.nio.file.Files;
import java.nio.file.PathMatcher;
import java.nio.file.Paths;
import java.text.MessageFormat;
import java.text.SimpleDateFormat;
import java.util.*;
import java.util.concurrent.ConcurrentHashMap;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;
import java.util.concurrent.TimeUnit;

@Slf4j
public class CoverageTracker {

    // 配置参数
    String PROJECT_BASE ;
    String sonarCoverageExclusions;
    static String PROJECT_ROOT = "{0}/{1}";
    static String JACOCO_REPORT_PATH = "{0}/target/site/jacoco/jacoco.xml";
    static String OUTPUT_DIRECTORY = "{0}/coverage-reports";

    List<String> modules;

    static List<PathMatcher> matchers = new ArrayList<>();
    private static final int THREAD_POOL_SIZE = Runtime.getRuntime().availableProcessors();

    // 数据模型
    static class CoverageData {
        String filePath;
        int lineNumber;
        boolean covered;
        String author;
        String commitHash;
        Date commitDate;

        public CoverageData(String filePath, int lineNumber, boolean covered) {
            this.filePath = filePath;
            this.lineNumber = lineNumber;
            this.covered = covered;
        }
    }

    static class DeveloperCoverage {
        String author;
        int totalLines = 0;
        int coveredLines = 0;
        Map<String, FileMetrics> fileMetrics = new HashMap<>();

        static class FileMetrics {
            String filePath;
            int totalLines = 0;
            int coveredLines = 0;

            public FileMetrics(String filePath) {
                this.filePath = filePath;
            }

            public double getCoveragePercentage() {
                return totalLines > 0 ? (coveredLines * 100.0) / totalLines : 0.0;
            }
        }

        public DeveloperCoverage(String author) {
            this.author = author;
        }

        public void addLine(String filePath, boolean covered) {
            totalLines++;
            if (covered) {
                coveredLines++;
            }

            FileMetrics metrics = fileMetrics.computeIfAbsent(filePath, FileMetrics::new);
            metrics.totalLines++;
            if (covered) {
                metrics.coveredLines++;
            }
        }

        public double getCoveragePercentage() {
            return totalLines > 0 ? (coveredLines * 100.0) / totalLines : 0.0;
        }
    }

    public CoverageTracker(String basePath,List<String> modules,String sonarCoverageExclusions) {
        this.PROJECT_BASE = basePath;
        this.modules = modules;
        this.sonarCoverageExclusions = sonarCoverageExclusions;
    }

    public void coverageCount() {
        try {
            log.info("Starting coverage analysis...");
            if(this.modules != null && this.modules.size() > 0) {
                log.info("Modules: " + this.modules);
            }else{
                return;
            }
            log.info("basePath: {}" , this.PROJECT_BASE);
            log.info("modules: {}" , modules);
            for(String module : modules) {
                //this.PROJECT_ROOT = MessageFormat.format(this.PROJECT_ROOT,PROJECT_BASE,module);
                //log.info("basePath: {}" , this.PROJECT_ROOT);
                // 确保输出目录存在
                String outputDirectory = MessageFormat.format(PROJECT_ROOT, PROJECT_BASE,module);
                log.info("modules outputDirectory: {}" , outputDirectory);
                FileUtils.deleteQuietly(new File(MessageFormat.format(OUTPUT_DIRECTORY,outputDirectory)));
                Files.createDirectories(Paths.get(MessageFormat.format(OUTPUT_DIRECTORY,outputDirectory)));
                // 解析JaCoCo报告
                List<CoverageData> coverageDataList = parseJacocoReport(outputDirectory);
                log.info("Found " + coverageDataList.size() + " code lines in coverage report.");

                // 添加作者信息
                addAuthorInfo(coverageDataList,outputDirectory);

                // 按开发者汇总数据
                Map<String, DeveloperCoverage> developerCoverageMap = aggregateByDeveloper(coverageDataList);

                // 生成Excel报告
                generateExcelReport(developerCoverageMap,outputDirectory);

                log.info("Analysis completed. Excel report generated in " + MessageFormat.format(OUTPUT_DIRECTORY,module));

            }
        } catch (Exception e) {
            log.error("Error in coverage analysis: " + e.getMessage());
            e.printStackTrace();
        }
    }


    /**
     * 解析JaCoCo XML报告
     */
    private static List<CoverageData> parseJacocoReport(String outputDirectory) throws Exception {
        List<CoverageData> result = new ArrayList<>();
        File reportFile = new File(MessageFormat.format(JACOCO_REPORT_PATH,outputDirectory));
        if (reportFile.exists()) {
            //log.error("JaCoCo report not found at: " + MessageFormat.format(JACOCO_REPORT_PATH, outputDirectory));
            //throw new FileNotFoundException("JaCoCo report not found at: " + MessageFormat.format(JACOCO_REPORT_PATH,outputDirectory));

            DocumentBuilderFactory factory = DocumentBuilderFactory.newInstance();
            // 禁用DTD验证和外部实体解析，这样就不需要找到report.dtd文件
            factory.setValidating(false);
            factory.setFeature("http://apache.org/xml/features/nonvalidating/load-external-dtd", false);
            factory.setFeature("http://xml.org/sax/features/external-general-entities", false);
            factory.setFeature("http://xml.org/sax/features/external-parameter-entities", false);
            DocumentBuilder builder = factory.newDocumentBuilder();
            Document document = builder.parse(reportFile);

            // 获取所有包
            NodeList packageNodes = document.getElementsByTagName("package");
            for (int i = 0; i < packageNodes.getLength(); i++) {
                Element packageElement = (Element) packageNodes.item(i);
                String packageName = packageElement.getAttribute("name");
                // 处理每个源文件
                NodeList sourceFileNodes = packageElement.getElementsByTagName("sourcefile");
                for (int j = 0; j < sourceFileNodes.getLength(); j++) {
                    Element sourceFileElement = (Element) sourceFileNodes.item(j);
                    String fileName = sourceFileElement.getAttribute("name");
                    if(isExcluded(packageName+"/"+fileName)){
                        log.info("exclude package: {}", packageName+"/"+fileName);
                        continue;
                    }
                    String filePath = packageName.replace(".", "/") + "/" + fileName;

                    // 处理每一行
                    NodeList lineNodes = sourceFileElement.getElementsByTagName("line");
                    for (int k = 0; k < lineNodes.getLength(); k++) {
                        Element lineElement = (Element) lineNodes.item(k);
                        int lineNumber = Integer.parseInt(lineElement.getAttribute("nr"));
                        int instructionCovered = Integer.parseInt(lineElement.getAttribute("ci"));

                        // 如果指令覆盖数大于0，则认为该行被覆盖
                        boolean covered = instructionCovered > 0;

                        result.add(new CoverageData(filePath, lineNumber, covered));
                    }
                }
            }
        }
        return result;
    }

    /**
     * 添加代码作者信息
     */
    private static void addAuthorInfo(List<CoverageData> coverageDataList,String outputDirectory) throws Exception {
        log.info("Adding author information to coverage data...");

        // 使用线程池并行处理
        ExecutorService executor = Executors.newFixedThreadPool(THREAD_POOL_SIZE);

        for (CoverageData data : coverageDataList) {
            executor.submit(() -> {
                try {
                    // 使用git blame命令获取作者信息
                    String fullPath = outputDirectory + "/src/main/java/" + data.filePath;
                    if (!new File(fullPath).exists()) {
                        return;
                    }

                    ProcessBuilder pb = new ProcessBuilder(
                            "git", "blame", "-L", data.lineNumber + "," + data.lineNumber,
                            "--porcelain", fullPath);
                    pb.directory(new File(outputDirectory));
                    Process process = pb.start();

                    try (BufferedReader reader = new BufferedReader(
                            new InputStreamReader(process.getInputStream()))) {

                        String line;
                        while ((line = reader.readLine()) != null) {
                            if (line.startsWith("author ")) {
                                data.author = line.substring("author ".length());
                            } else if (line.startsWith("author-time ")) {
                                long timestamp = Long.parseLong(line.substring("author-time ".length())) * 1000L;
                                data.commitDate = new Date(timestamp);
                            } else if (data.commitHash == null && line.matches("[a-f0-9]{40}.*")) {
                                data.commitHash = line.substring(0, 40);
                            }
                        }
                    }

                    // 确保进程完成
                    process.waitFor();

                    if (data.author == null) {
                        data.author = "Unknown";
                    }

                } catch (Exception e) {
                    log.error("Error processing git blame for " + data.filePath + ":" + data.lineNumber);
                    data.author = "Error";
                }
            });
        }

        // 等待所有任务完成
        executor.shutdown();
        executor.awaitTermination(30, TimeUnit.MINUTES);

        log.info("Author information added.");
    }

    /**
     * 按开发者汇总数据
     */
    private static Map<String, DeveloperCoverage> aggregateByDeveloper(List<CoverageData> coverageDataList) {
        log.info("Aggregating coverage data by developer...");

        Map<String, DeveloperCoverage> developerCoverageMap = new ConcurrentHashMap<>();

        for (CoverageData data : coverageDataList) {
            if (data.author == null) continue;

            DeveloperCoverage coverage = developerCoverageMap.computeIfAbsent(
                    data.author, DeveloperCoverage::new);
            coverage.addLine(data.filePath, data.covered);
        }

        log.info("Found data for " + developerCoverageMap.size() + " developers.");
        return developerCoverageMap;
    }

    /**
     * 生成Excel报告
     */
    private static void generateExcelReport(Map<String, DeveloperCoverage> developerCoverageMap,String outputDirectory ) throws Exception {
        log.info("Generating Excel report...");

        SimpleDateFormat sdf = new SimpleDateFormat("yyyyMMdd_HHmmss");
        String timestamp = sdf.format(new Date());
        String excelFilePath = MessageFormat.format(OUTPUT_DIRECTORY,outputDirectory) + "/coverage_report_" + timestamp + ".xlsx";

        try (Workbook workbook = new XSSFWorkbook()) {
            // 创建开发者汇总表
            Sheet summarySheet = workbook.createSheet("Developer Summary");
            createSummarySheet(workbook, summarySheet, developerCoverageMap);

            // 为每个开发者创建详细表
            for (DeveloperCoverage coverage : developerCoverageMap.values()) {
                String sheetName = coverage.author;
                if (sheetName.length() > 31) {
                    // Excel限制工作表名称长度为31个字符
                    sheetName = sheetName.substring(0, 28) + "...";
                }
                Sheet developerSheet = workbook.createSheet(sheetName);
                createDeveloperDetailSheet(workbook, developerSheet, coverage);
            }

            // 写入文件
            try (FileOutputStream fileOut = new FileOutputStream(excelFilePath)) {
                workbook.write(fileOut);
            }
        }

        log.info("Excel report created: " + excelFilePath);
    }

    /**
     * 创建汇总工作表
     */
    private static void createSummarySheet(Workbook workbook, Sheet sheet,
                                           Map<String, DeveloperCoverage> developerCoverageMap) {
        // 设置列宽
        sheet.setColumnWidth(0, 20 * 256);
        sheet.setColumnWidth(1, 15 * 256);
        sheet.setColumnWidth(2, 15 * 256);
        sheet.setColumnWidth(3, 15 * 256);

        // 创建标题行样式
        CellStyle headerStyle = workbook.createCellStyle();
        Font headerFont = workbook.createFont();
        headerFont.setBold(true);
        headerStyle.setFont(headerFont);
        headerStyle.setFillForegroundColor(IndexedColors.LIGHT_CORNFLOWER_BLUE.getIndex());
        headerStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);

        // 创建百分比样式
        CellStyle percentStyle = workbook.createCellStyle();
        percentStyle.setDataFormat(workbook.createDataFormat().getFormat("0.00%"));

        // 创建标题行
        Row headerRow = sheet.createRow(0);
        String[] headers = {"Developer", "Total Lines", "Covered Lines", "Coverage %"};
        for (int i = 0; i < headers.length; i++) {
            Cell cell = headerRow.createCell(i);
            cell.setCellValue(headers[i]);
            cell.setCellStyle(headerStyle);
        }

        // 添加数据行
        int rowNum = 1;
        List<DeveloperCoverage> sortedList = new ArrayList<>(developerCoverageMap.values());
        sortedList.sort((a, b) -> Double.compare(b.getCoveragePercentage(), a.getCoveragePercentage()));

        for (DeveloperCoverage coverage : sortedList) {
            Row row = sheet.createRow(rowNum++);

            row.createCell(0).setCellValue(coverage.author);
            row.createCell(1).setCellValue(coverage.totalLines);
            row.createCell(2).setCellValue(coverage.coveredLines);

            Cell coverageCell = row.createCell(3);
            coverageCell.setCellValue(coverage.getCoveragePercentage() / 100);
            coverageCell.setCellStyle(percentStyle);
        }

        // 自动调整列宽
        for (int i = 0; i < headers.length; i++) {
            sheet.autoSizeColumn(i);
        }
    }

    /**
     * 创建开发者详情工作表
     */
    private static void createDeveloperDetailSheet(Workbook workbook, Sheet sheet,
                                                   DeveloperCoverage coverage) {

        // 创建标题行样式
        CellStyle headerStyle = workbook.createCellStyle();
        Font headerFont = workbook.createFont();
        headerFont.setBold(true);
        headerStyle.setFont(headerFont);
        headerStyle.setFillForegroundColor(IndexedColors.LIGHT_CORNFLOWER_BLUE.getIndex());
        headerStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);

        // 创建百分比样式
        CellStyle percentStyle = workbook.createCellStyle();
        percentStyle.setDataFormat(workbook.createDataFormat().getFormat("0.00%"));

        // 创建开发者信息行
        Row infoRow = sheet.createRow(0);
        infoRow.createCell(0).setCellValue("Developer:");
        infoRow.createCell(1).setCellValue(coverage.author);

        Row totalRow = sheet.createRow(1);
        totalRow.createCell(0).setCellValue("Total Lines:");
        totalRow.createCell(1).setCellValue(coverage.totalLines);

        Row coveredRow = sheet.createRow(2);
        coveredRow.createCell(0).setCellValue("Covered Lines:");
        coveredRow.createCell(1).setCellValue(coverage.coveredLines);

        Row percentRow = sheet.createRow(3);
        percentRow.createCell(0).setCellValue("Coverage %:");
        Cell percentCell = percentRow.createCell(1);
        percentCell.setCellValue(coverage.getCoveragePercentage() / 100);
        percentCell.setCellStyle(percentStyle);

        // 空行
        sheet.createRow(4);

        // 创建文件详情表头
        Row headerRow = sheet.createRow(5);
        String[] headers = {"File Path", "Total Lines", "Covered Lines", "Coverage %"};
        for (int i = 0; i < headers.length; i++) {
            Cell cell = headerRow.createCell(i);
            cell.setCellValue(headers[i]);
            cell.setCellStyle(headerStyle);
        }

        // 添加文件数据行
        int rowNum = 6;
        List<DeveloperCoverage.FileMetrics> sortedFileList =
                new ArrayList<>(coverage.fileMetrics.values());
        sortedFileList.sort((a, b) -> Double.compare(b.getCoveragePercentage(), a.getCoveragePercentage()));

        for (DeveloperCoverage.FileMetrics metrics : sortedFileList) {
            Row row = sheet.createRow(rowNum++);

            row.createCell(0).setCellValue(metrics.filePath);
            row.createCell(1).setCellValue(metrics.totalLines);
            row.createCell(2).setCellValue(metrics.coveredLines);

            Cell coverageCell = row.createCell(3);
            coverageCell.setCellValue(metrics.getCoveragePercentage() / 100);
            coverageCell.setCellStyle(percentStyle);
        }

        // 自动调整列宽
        for (int i = 0; i < headers.length; i++) {
            sheet.autoSizeColumn(i);
        }
    }

    public static boolean isExcluded(String filePath) {
        for (PathMatcher matcher : matchers) {
            if (matcher.matches(Paths.get(filePath.replace("\\", "/")))) {
                return true;
            }
        }
        return false;
    }
    public void buildExclusionMatchers(String exclusions) {
        //List<PathMatcher> matchers = new ArrayList<>();
        if (exclusions != null && !exclusions.isEmpty()) {
            String[] patterns = exclusions.split("\\s*,\\s*");
            for (String pattern : patterns) {
                String normalizedPattern = pattern.replace("**", "**").replace("*", "*"); // 可以根据需要调整
                log.info("normalizedPattern={}", normalizedPattern);
                matchers.add(FileSystems.getDefault().getPathMatcher("glob:" + normalizedPattern));
            }
        }
        log.info("matchers={}",matchers);
        //return matchers;
    }
}
