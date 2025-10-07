package com.example.pptreport.service;

import com.example.pptreport.dto.PowerPointGenerationRequest;
import org.apache.poi.xddf.usermodel.chart.*;
import org.apache.poi.xslf.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTAreaChart;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTBarChart;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTBarSer;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTCatAx;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTChart;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTLineChart;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTLineSer;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTNumData;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTNumFmt;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTNumVal;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTPieChart;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTPieSer;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTPlotArea;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTStrData;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTStrVal;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTValAx;
import org.openxmlformats.schemas.drawingml.x2006.main.CTNonVisualDrawingProps;
import org.openxmlformats.schemas.presentationml.x2006.main.CTGraphicalObjectFrame;
import org.openxmlformats.schemas.presentationml.x2006.main.CTGraphicalObjectFrameNonVisual;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.stereotype.Service;

import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.util.ArrayList;
import java.util.List;
import java.util.Map;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

@Service
public class PowerPointGenerationService {

    private static final Logger logger = LoggerFactory.getLogger(PowerPointGenerationService.class);
    
    // Pattern to match placeholders like {{placeholder}} or ${placeholder}
    private static final Pattern PLACEHOLDER_PATTERN = Pattern.compile("\\{\\{([^}]+)\\}\\}|\\$\\{([^}]+)\\}");

    /**
     * Generate PowerPoint without chart cache refresh (workbook-only update)
     * Charts will require manual "Edit Data" click to display updated values
     */
    public byte[] generatePowerPoint(InputStream templateStream, PowerPointGenerationRequest request) throws IOException {
        return generatePowerPoint(templateStream, request, false);
    }

    /**
     * Generate PowerPoint with optional chart cache refresh
     * @param templateStream The PowerPoint template input stream
     * @param request The generation request with data to populate
     * @param refreshChartCache If true, updates chart cache for immediate display (uses XDDF with fixes)
     *                          If false, only updates workbook (requires manual "Edit Data")
     * @return Generated PowerPoint file as byte array
     */
    public byte[] generatePowerPoint(InputStream templateStream, PowerPointGenerationRequest request,
                                      boolean refreshChartCache) throws IOException {
        return generatePowerPoint(templateStream, request, refreshChartCache, false);
    }

    /**
     * Generate PowerPoint with optional chart cache refresh and approach selection
     * @param templateStream The PowerPoint template input stream
     * @param request The generation request with data to populate
     * @param refreshChartCache If true, updates chart cache for immediate display
     *                          If false, only updates workbook (requires manual "Edit Data")
     * @param useCTApproach If true, uses CT* low-level XML approach for cache update
     *                      If false, uses XDDF approach with fixes
     * @return Generated PowerPoint file as byte array
     */
    public byte[] generatePowerPoint(InputStream templateStream, PowerPointGenerationRequest request,
                                      boolean refreshChartCache, boolean useCTApproach) throws IOException {
        XMLSlideShow ppt = new XMLSlideShow(templateStream);

        // Replace placeholders
        if (request.getPlaceholderData() != null) {
            replacePlaceholders(ppt, request.getPlaceholderData());
        }

        // Update charts
        if (request.getChartData() != null) {
            updateCharts(ppt, request.getChartData(), refreshChartCache, useCTApproach);
        }

        // Update tables
        if (request.getTableData() != null) {
            updateTables(ppt, request.getTableData());
        }

        ByteArrayOutputStream outputStream = new ByteArrayOutputStream();
        ppt.write(outputStream);
        ppt.close();

        String approach = refreshChartCache ? (useCTApproach ? "CT* XML" : "XDDF") : "workbook-only";
        logger.info("PowerPoint generation completed successfully (approach: {})", approach);
        return outputStream.toByteArray();
    }

    private void replacePlaceholders(XMLSlideShow ppt, Map<String, String> placeholderData) {
        for (XSLFSlide slide : ppt.getSlides()) {
            replacePlaceholdersInSlide(slide, placeholderData);
        }
    }

    private void replacePlaceholdersInSlide(XSLFSlide slide, Map<String, String> placeholderData) {
        for (XSLFShape shape : slide.getShapes()) {
            replacePlaceholdersInShape(shape, placeholderData);
        }
    }

    private void replacePlaceholdersInShape(XSLFShape shape, Map<String, String> placeholderData) {
        if (shape instanceof XSLFTextShape) {
            XSLFTextShape textShape = (XSLFTextShape) shape;
            replacePlaceholdersInTextShape(textShape, placeholderData);
        } else if (shape instanceof XSLFGroupShape) {
            XSLFGroupShape groupShape = (XSLFGroupShape) shape;
            for (XSLFShape childShape : groupShape.getShapes()) {
                replacePlaceholdersInShape(childShape, placeholderData);
            }
        }
    }

    private void replacePlaceholdersInTextShape(XSLFTextShape textShape, Map<String, String> placeholderData) {
        for (XSLFTextParagraph paragraph : textShape.getTextParagraphs()) {
            List<XSLFTextRun> textRuns = paragraph.getTextRuns();
            for (int i = 0; i < textRuns.size(); i++) {
                XSLFTextRun run = textRuns.get(i);
                String text = run.getRawText();
                if (text != null) {
                    String newText = replacePlaceholdersInText(text, placeholderData);
                    if (!text.equals(newText)) {
                        run.setText(newText);
                    }
                }
            }
        }
    }

    private String replacePlaceholdersInText(String text, Map<String, String> placeholderData) {
        StringBuffer result = new StringBuffer();
        Matcher matcher = PLACEHOLDER_PATTERN.matcher(text);
        
        while (matcher.find()) {
            String placeholder = matcher.group(1) != null ? matcher.group(1) : matcher.group(2);
            String replacement = placeholderData.getOrDefault(placeholder.trim(), matcher.group(0));
            matcher.appendReplacement(result, Matcher.quoteReplacement(replacement));
        }
        matcher.appendTail(result);
        
        return result.toString();
    }

    private void updateCharts(XMLSlideShow ppt, List<PowerPointGenerationRequest.ChartData> chartDataList,
                              boolean refreshChartCache) {
        updateCharts(ppt, chartDataList, refreshChartCache, false);
    }

    private void updateCharts(XMLSlideShow ppt, List<PowerPointGenerationRequest.ChartData> chartDataList,
                              boolean refreshChartCache, boolean useCTApproach) {
        int slideIndex = 0;
        int chartIndex = 0;

        for (XSLFSlide slide : ppt.getSlides()) {
            for (XSLFShape shape : slide.getShapes()) {
                if (shape instanceof XSLFGraphicFrame) {
                    XSLFGraphicFrame graphicFrame = (XSLFGraphicFrame) shape;
                    if (graphicFrame.hasChart()) {
                        String currentChartId = String.format("chart_%d_%d", slideIndex, chartIndex);
                        String altText = getShapeAltText(graphicFrame);

                        // Find matching chart data by ID or alt text
                        PowerPointGenerationRequest.ChartData matchingData = findChartData(
                            chartDataList, currentChartId, altText);

                        if (matchingData != null) {
                            updateChart(graphicFrame, matchingData, refreshChartCache, useCTApproach);
                            logger.debug("Updated chart: {} (alt text: {})", currentChartId, altText);
                        } else {
                            logger.warn("No matching data for chart: {} (alt text: {})", currentChartId, altText);
                        }
                        chartIndex++;
                    }
                }
            }
            slideIndex++;
            chartIndex = 0;
        }
    }

    /**
     * Extracts alt text (description) from a shape's XML properties
     */
    private String getShapeAltText(XSLFGraphicFrame graphicFrame) {
        try {
            CTGraphicalObjectFrame xmlObject = (CTGraphicalObjectFrame) graphicFrame.getXmlObject();
            if (xmlObject != null && xmlObject.getNvGraphicFramePr() != null) {
                CTNonVisualDrawingProps cNvPr = xmlObject.getNvGraphicFramePr().getCNvPr();
                if (cNvPr != null && cNvPr.isSetDescr()) {
                    return cNvPr.getDescr();
                }
                // Also try the name property as fallback
                if (cNvPr != null && cNvPr.getName() != null && !cNvPr.getName().isEmpty()) {
                    return cNvPr.getName();
                }
            }
        } catch (Exception e) {
            logger.warn("Failed to extract alt text from chart: {}", e.getMessage());
        }
        return null;
    }

    /**
     * Extracts alt text (description) from a table's XML properties
     */
    private String getTableAltText(XSLFTable table) {
        try {
            // Access table's underlying XML to get description/alt text
            org.openxmlformats.schemas.presentationml.x2006.main.CTGraphicalObjectFrame xmlTable =
                (org.openxmlformats.schemas.presentationml.x2006.main.CTGraphicalObjectFrame) table.getXmlObject();

            if (xmlTable != null && xmlTable.getNvGraphicFramePr() != null) {
                CTNonVisualDrawingProps cNvPr = xmlTable.getNvGraphicFramePr().getCNvPr();
                if (cNvPr != null) {
                    // First try description (alt text)
                    if (cNvPr.isSetDescr() && cNvPr.getDescr() != null && !cNvPr.getDescr().isEmpty()) {
                        logger.debug("Found table alt text from descr: {}", cNvPr.getDescr());
                        return cNvPr.getDescr();
                    }
                    // Fallback to name
                    if (cNvPr.getName() != null && !cNvPr.getName().isEmpty()) {
                        logger.debug("Found table alt text from name: {}", cNvPr.getName());
                        return cNvPr.getName();
                    }
                }
            }
        } catch (Exception e) {
            logger.warn("Failed to extract alt text from table: {}", e.getMessage());
        }
        return null;
    }

    /**
     * Finds chart data matching by alt text (preferred) or auto-generated ID
     * Priority: 1. Alt text match, 2. Generated ID match
     */
    private PowerPointGenerationRequest.ChartData findChartData(
            List<PowerPointGenerationRequest.ChartData> chartDataList,
            String chartId, String altText) {

        // First try to match by alt text (preferred)
        if (altText != null && !altText.isEmpty()) {
            PowerPointGenerationRequest.ChartData match = chartDataList.stream()
                .filter(data -> altText.equals(data.getChartId()))
                .findFirst()
                .orElse(null);

            if (match != null) {
                logger.debug("Found chart data by alt text: {}", altText);
                return match;
            }
        }

        // Fallback to auto-generated ID
        PowerPointGenerationRequest.ChartData match = chartDataList.stream()
            .filter(data -> chartId.equals(data.getChartId()))
            .findFirst()
            .orElse(null);

        if (match != null) {
            logger.debug("Found chart data by generated ID: {}", chartId);
        }

        return match;
    }

    private void updateChart(XSLFGraphicFrame graphicFrame, PowerPointGenerationRequest.ChartData chartData,
                             boolean refreshChartCache) {
        updateChart(graphicFrame, chartData, refreshChartCache, false);
    }

    private void updateChart(XSLFGraphicFrame graphicFrame, PowerPointGenerationRequest.ChartData chartData,
                             boolean refreshChartCache, boolean useCTApproach) {
        try {
            XSLFChart chart = graphicFrame.getChart();

            // Step 1: Update the embedded Excel workbook (source data)
            XSSFWorkbook workbook = chart.getWorkbook();
            if (workbook != null && workbook.getNumberOfSheets() > 0) {
                XSSFSheet sheet = workbook.getSheetAt(0);
                updateChartData(sheet, chartData);
                chart.setWorkbook(workbook);
                logger.debug("Chart workbook updated");
            }

            // Step 2: Optionally update chart cache
            if (refreshChartCache) {
                if (useCTApproach) {
                    // CT* low-level XML approach
                    updateChartCacheWithCT(chart, chartData);
                    logger.info("Chart updated successfully - workbook and cache refreshed (CT* approach)");
                } else {
                    // XDDF approach with fixes
                    updateChartCacheWithXDDF(chart, chartData);
                    logger.info("Chart updated successfully - workbook and cache refreshed (XDDF approach)");
                }
            } else {
                logger.info("Chart updated successfully - workbook only (cache not refreshed)");
            }
        } catch (Exception e) {
            logger.error("Error updating chart: {}", e.getMessage(), e);
        }
    }

    /**
     * Updates chart's cached data using XDDF API while preserving formatting
     * This ensures the chart displays updated data immediately when PowerPoint opens
     */
    private void updateChartCacheWithXDDF(XSLFChart chart, PowerPointGenerationRequest.ChartData chartData) {
        try {
            // Get existing chart data (preserves all formatting)
            List<XDDFChartData> chartDataList = chart.getChartSeries();

            if (chartDataList == null || chartDataList.isEmpty()) {
                logger.warn("No chart series found to update");
                return;
            }

            // Get the first chart data (most common case is one chart type per chart)
            XDDFChartData xddfChartData = chartDataList.get(0);

            // Create category data source
            String[] categoriesArray = chartData.getCategories().toArray(new String[0]);
            XDDFDataSource<String> categories = XDDFDataSourcesFactory.fromArray(categoriesArray);

            // Update each series in the existing chart
            List<XDDFChartData.Series> seriesList = xddfChartData.getSeries();

            for (int i = 0; i < seriesList.size() && i < chartData.getSeries().size(); i++) {
                PowerPointGenerationRequest.ChartData.SeriesData newSeriesData = chartData.getSeries().get(i);
                XDDFChartData.Series existingSeries = seriesList.get(i);

                // Convert values to array
                Double[] valuesArray = newSeriesData.getValues().toArray(new Double[0]);
                XDDFNumericalDataSource<Double> values = XDDFDataSourcesFactory.fromArray(valuesArray);

                // Update series title (name)
                existingSeries.setTitle(newSeriesData.getName(), null);

                // Replace data while keeping all formatting (colors, styles, etc.)
                existingSeries.replaceData(categories, values);

                logger.debug("Updated series {}: {} with {} data points",
                    i, newSeriesData.getName(), valuesArray.length);
            }

            // Re-plot the chart to refresh the cache
            // This updates the visual cache while preserving formatting
            chart.plot(xddfChartData);

            // Fix missing axis IDs and number formats for Mac/Windows PowerPoint compatibility
            fixAxisIds(chart);
            fixNumberFormats(chart);

            logger.info("Chart cache refreshed using XDDF - formatting preserved");
        } catch (Exception e) {
            logger.warn("Could not update chart cache with XDDF, chart may require manual refresh: {}",
                e.getMessage());
            // Don't throw - workbook is still updated, chart will refresh on manual edit
        }
    }

    /**
     * Fixes missing axis IDs in chart XML after chart.plot()
     * This is required for Mac and Windows PowerPoint compatibility
     * XDDF chart.plot() recreates chart XML but doesn't set axis ID references properly
     */
    private void fixAxisIds(XSLFChart chart) {
        try {
            CTChart ctChart = chart.getCTChart();
            CTPlotArea plotArea = ctChart.getPlotArea();

            // Get axis IDs from plotArea
            long catAxisId = 0;
            long valAxisId = 0;

            // Try to find category axis ID
            if (plotArea.getCatAxArray() != null && plotArea.getCatAxArray().length > 0) {
                catAxisId = plotArea.getCatAxArray(0).getAxId().getVal();
            }

            // Try to find value axis ID
            if (plotArea.getValAxArray() != null && plotArea.getValAxArray().length > 0) {
                valAxisId = plotArea.getValAxArray(0).getAxId().getVal();
            }

            if (catAxisId == 0 || valAxisId == 0) {
                logger.debug("No axes found in plotArea, skipping axis ID fix");
                return;
            }

            logger.debug("Fixing axis IDs - Category: {}, Value: {}", catAxisId, valAxisId);

            // Fix bar charts (horizontal or vertical)
            if (plotArea.getBarChartArray().length > 0) {
                for (CTBarChart barChart : plotArea.getBarChartArray()) {
                    // Clear existing axis IDs (may be missing or incorrect)
                    while (barChart.sizeOfAxIdArray() > 0) {
                        barChart.removeAxId(0);
                    }
                    // Add correct axis IDs
                    barChart.addNewAxId().setVal(catAxisId);
                    barChart.addNewAxId().setVal(valAxisId);
                    logger.debug("Fixed bar chart axis IDs");
                }
            }

            // Fix line charts
            if (plotArea.getLineChartArray().length > 0) {
                for (CTLineChart lineChart : plotArea.getLineChartArray()) {
                    while (lineChart.sizeOfAxIdArray() > 0) {
                        lineChart.removeAxId(0);
                    }
                    lineChart.addNewAxId().setVal(catAxisId);
                    lineChart.addNewAxId().setVal(valAxisId);
                    logger.debug("Fixed line chart axis IDs");
                }
            }

            // Fix area charts
            if (plotArea.getAreaChartArray().length > 0) {
                for (CTAreaChart areaChart : plotArea.getAreaChartArray()) {
                    while (areaChart.sizeOfAxIdArray() > 0) {
                        areaChart.removeAxId(0);
                    }
                    areaChart.addNewAxId().setVal(catAxisId);
                    areaChart.addNewAxId().setVal(valAxisId);
                    logger.debug("Fixed area chart axis IDs");
                }
            }

            // Note: Pie charts don't have axes, so no fix needed for them

            logger.info("Fixed axis IDs for PowerPoint compatibility");
        } catch (Exception e) {
            logger.warn("Could not fix axis IDs: {}", e.getMessage());
            // Don't throw - this is a best-effort fix
        }
    }

    /**
     * Fixes empty number format strings in chart axes
     * Mac and Windows PowerPoint reject empty formatCode=""
     * Sets proper default formats instead
     */
    private void fixNumberFormats(XSLFChart chart) {
        try {
            CTChart ctChart = chart.getCTChart();
            CTPlotArea plotArea = ctChart.getPlotArea();

            // Fix category axis number format
            if (plotArea.getCatAxArray() != null && plotArea.getCatAxArray().length > 0) {
                CTCatAx catAx = plotArea.getCatAxArray(0);
                if (catAx.isSetNumFmt()) {
                    CTNumFmt numFmt = catAx.getNumFmt();
                    if (numFmt.getFormatCode() == null || numFmt.getFormatCode().isEmpty()) {
                        numFmt.setFormatCode("General");
                        logger.debug("Fixed category axis number format: General");
                    }
                }
            }

            // Fix value axis number format
            if (plotArea.getValAxArray() != null && plotArea.getValAxArray().length > 0) {
                CTValAx valAx = plotArea.getValAxArray(0);
                if (valAx.isSetNumFmt()) {
                    CTNumFmt numFmt = valAx.getNumFmt();
                    if (numFmt.getFormatCode() == null || numFmt.getFormatCode().isEmpty()) {
                        numFmt.setFormatCode("General");
                        logger.debug("Fixed value axis number format: General");
                    }
                }
            }

            logger.info("Fixed number formats for PowerPoint compatibility");
        } catch (Exception e) {
            logger.warn("Could not fix number formats: {}", e.getMessage());
            // Don't throw - this is a best-effort fix
        }
    }

    /**
     * Updates chart cache using CT* low-level XML manipulation (Approach 1)
     * This provides more control over the cache update process
     * Directly manipulates XML structures without recreating the entire chart
     */
    private void updateChartCacheWithCT(XSLFChart chart, PowerPointGenerationRequest.ChartData chartData) {
        try {
            CTChart ctChart = chart.getCTChart();
            CTPlotArea plotArea = ctChart.getPlotArea();

            // Determine chart type and update cache accordingly
            if (plotArea.getBarChartArray().length > 0) {
                updateBarChartCache(plotArea.getBarChartArray(0), chartData);
                logger.debug("Updated bar chart cache using CT* approach");
            } else if (plotArea.getPieChartArray().length > 0) {
                updatePieChartCache(plotArea.getPieChartArray(0), chartData);
                logger.debug("Updated pie chart cache using CT* approach");
            } else if (plotArea.getLineChartArray().length > 0) {
                updateLineChartCache(plotArea.getLineChartArray(0), chartData);
                logger.debug("Updated line chart cache using CT* approach");
            } else {
                logger.warn("Unsupported chart type for CT* cache update");
                return;
            }

            logger.info("Chart cache updated using CT* low-level XML approach");
        } catch (Exception e) {
            logger.warn("Could not update chart cache with CT* approach: {}", e.getMessage());
            // Don't throw - workbook is still updated
        }
    }

    /**
     * Updates bar chart cache by directly manipulating CT* XML structures
     */
    private void updateBarChartCache(CTBarChart barChart, PowerPointGenerationRequest.ChartData chartData) {
        for (int seriesIndex = 0; seriesIndex < barChart.getSerArray().length; seriesIndex++) {
            if (seriesIndex >= chartData.getSeries().size()) break;

            CTBarSer ser = barChart.getSerArray(seriesIndex);
            PowerPointGenerationRequest.ChartData.SeriesData seriesData = chartData.getSeries().get(seriesIndex);

            // Update series name cache
            if (ser.isSetTx() && ser.getTx().isSetStrRef()) {
                CTStrData nameCache = ser.getTx().getStrRef().getStrCache();
                if (nameCache != null && nameCache.getPtArray().length > 0) {
                    nameCache.getPtArray(0).setV(seriesData.getName());
                    logger.trace("Updated series name cache: {}", seriesData.getName());
                }
            }

            // Update category axis cache
            if (ser.isSetCat() && ser.getCat().isSetStrRef()) {
                CTStrData catCache = ser.getCat().getStrRef().getStrCache();
                if (catCache != null && chartData.getCategories() != null) {
                    updateCategoryCache(catCache, chartData.getCategories());
                    logger.trace("Updated category cache with {} categories", chartData.getCategories().size());
                }
            }

            // Update values cache
            if (ser.isSetVal() && ser.getVal().isSetNumRef()) {
                CTNumData valCache = ser.getVal().getNumRef().getNumCache();
                if (valCache != null && seriesData.getValues() != null) {
                    updateNumericCache(valCache, seriesData.getValues());
                    logger.trace("Updated values cache with {} values", seriesData.getValues().size());
                }
            }
        }
    }

    /**
     * Updates pie chart cache by directly manipulating CT* XML structures
     */
    private void updatePieChartCache(CTPieChart pieChart, PowerPointGenerationRequest.ChartData chartData) {
        for (int seriesIndex = 0; seriesIndex < pieChart.getSerArray().length; seriesIndex++) {
            if (seriesIndex >= chartData.getSeries().size()) break;

            CTPieSer ser = pieChart.getSerArray(seriesIndex);
            PowerPointGenerationRequest.ChartData.SeriesData seriesData = chartData.getSeries().get(seriesIndex);

            // Update series name cache
            if (ser.isSetTx() && ser.getTx().isSetStrRef()) {
                CTStrData nameCache = ser.getTx().getStrRef().getStrCache();
                if (nameCache != null && nameCache.getPtArray().length > 0) {
                    nameCache.getPtArray(0).setV(seriesData.getName());
                }
            }

            // Update category axis cache
            if (ser.isSetCat() && ser.getCat().isSetStrRef()) {
                CTStrData catCache = ser.getCat().getStrRef().getStrCache();
                if (catCache != null && chartData.getCategories() != null) {
                    updateCategoryCache(catCache, chartData.getCategories());
                }
            }

            // Update values cache
            if (ser.isSetVal() && ser.getVal().isSetNumRef()) {
                CTNumData valCache = ser.getVal().getNumRef().getNumCache();
                if (valCache != null && seriesData.getValues() != null) {
                    updateNumericCache(valCache, seriesData.getValues());
                }
            }
        }
    }

    /**
     * Updates line chart cache by directly manipulating CT* XML structures
     */
    private void updateLineChartCache(CTLineChart lineChart, PowerPointGenerationRequest.ChartData chartData) {
        for (int seriesIndex = 0; seriesIndex < lineChart.getSerArray().length; seriesIndex++) {
            if (seriesIndex >= chartData.getSeries().size()) break;

            CTLineSer ser = lineChart.getSerArray(seriesIndex);
            PowerPointGenerationRequest.ChartData.SeriesData seriesData = chartData.getSeries().get(seriesIndex);

            // Update series name cache
            if (ser.isSetTx() && ser.getTx().isSetStrRef()) {
                CTStrData nameCache = ser.getTx().getStrRef().getStrCache();
                if (nameCache != null && nameCache.getPtArray().length > 0) {
                    nameCache.getPtArray(0).setV(seriesData.getName());
                }
            }

            // Update category axis cache
            if (ser.isSetCat() && ser.getCat().isSetStrRef()) {
                CTStrData catCache = ser.getCat().getStrRef().getStrCache();
                if (catCache != null && chartData.getCategories() != null) {
                    updateCategoryCache(catCache, chartData.getCategories());
                }
            }

            // Update values cache
            if (ser.isSetVal() && ser.getVal().isSetNumRef()) {
                CTNumData valCache = ser.getVal().getNumRef().getNumCache();
                if (valCache != null && seriesData.getValues() != null) {
                    updateNumericCache(valCache, seriesData.getValues());
                }
            }
        }
    }

    /**
     * Updates category cache with new string values
     */
    private void updateCategoryCache(CTStrData strCache, List<String> categories) {
        // Update point count
        strCache.getPtCount().setVal(categories.size());

        // Clear existing points
        for (int i = strCache.getPtArray().length - 1; i >= 0; i--) {
            strCache.removePt(i);
        }

        // Add new points
        for (int i = 0; i < categories.size(); i++) {
            CTStrVal pt = strCache.addNewPt();
            pt.setIdx(i);
            pt.setV(categories.get(i));
        }
    }

    /**
     * Updates numeric cache with new double values
     */
    private void updateNumericCache(CTNumData numCache, List<Double> values) {
        // Update point count
        numCache.getPtCount().setVal(values.size());

        // Clear existing points
        for (int i = numCache.getPtArray().length - 1; i >= 0; i--) {
            numCache.removePt(i);
        }

        // Add new points
        for (int i = 0; i < values.size(); i++) {
            CTNumVal pt = numCache.addNewPt();
            pt.setIdx(i);
            pt.setV(String.valueOf(values.get(i)));
        }
    }

    private void updateChartData(XSSFSheet sheet, PowerPointGenerationRequest.ChartData chartData) {
        logger.debug("Updating chart data - Categories: {}, Series: {}",
            chartData.getCategories() != null ? chartData.getCategories().size() : 0,
            chartData.getSeries() != null ? chartData.getSeries().size() : 0);

        /*
         * Excel chart workbook structure (transposed):
         * Row 0: [Category Header, Series1 Name, Series2 Name, ...]
         * Row 1: [Category1, Series1 Value1, Series2 Value1, ...]
         * Row 2: [Category2, Series1 Value2, Series2 Value2, ...]
         * etc.
         */

        // Update header row (Row 0)
        XSSFRow headerRow = sheet.getRow(0);
        if (headerRow == null) {
            headerRow = sheet.createRow(0);
        }

        // Cell A1: Category header (keep existing or set empty)
        XSSFCell categoryHeaderCell = headerRow.getCell(0);
        if (categoryHeaderCell == null) {
            categoryHeaderCell = headerRow.createCell(0);
        }
        // Keep existing header value if it exists
        if (categoryHeaderCell.getCellType() == org.apache.poi.ss.usermodel.CellType.BLANK) {
            categoryHeaderCell.setCellValue("");
        }

        // Cells B1, C1, D1, ...: Series names
        if (chartData.getSeries() != null) {
            for (int i = 0; i < chartData.getSeries().size(); i++) {
                XSSFCell seriesNameCell = headerRow.getCell(i + 1);
                if (seriesNameCell == null) {
                    seriesNameCell = headerRow.createCell(i + 1);
                }
                seriesNameCell.setCellValue(chartData.getSeries().get(i).getName());
                logger.trace("Set header series[{}] = {}", i, chartData.getSeries().get(i).getName());
            }
        }

        // Update data rows (starting from Row 1)
        if (chartData.getCategories() != null) {
            for (int categoryIndex = 0; categoryIndex < chartData.getCategories().size(); categoryIndex++) {
                int rowIndex = categoryIndex + 1;
                XSSFRow dataRow = sheet.getRow(rowIndex);
                if (dataRow == null) {
                    dataRow = sheet.createRow(rowIndex);
                }

                // Cell A2, A3, A4, ...: Category values
                XSSFCell categoryCell = dataRow.getCell(0);
                if (categoryCell == null) {
                    categoryCell = dataRow.createCell(0);
                }
                categoryCell.setCellValue(chartData.getCategories().get(categoryIndex));
                logger.trace("Set category row[{}] = {}", categoryIndex, chartData.getCategories().get(categoryIndex));

                // Cells B2, C2, D2, ...: Series values for this category
                if (chartData.getSeries() != null) {
                    for (int seriesIndex = 0; seriesIndex < chartData.getSeries().size(); seriesIndex++) {
                        PowerPointGenerationRequest.ChartData.SeriesData series = chartData.getSeries().get(seriesIndex);
                        if (series.getValues() != null && categoryIndex < series.getValues().size()) {
                            XSSFCell valueCell = dataRow.getCell(seriesIndex + 1);
                            if (valueCell == null) {
                                valueCell = dataRow.createCell(seriesIndex + 1);
                            }
                            valueCell.setCellValue(series.getValues().get(categoryIndex));
                            logger.trace("Set value[row={}, series={}] = {}",
                                categoryIndex, seriesIndex, series.getValues().get(categoryIndex));
                        }
                    }
                }
            }
        }

        logger.info("Chart workbook data updated - {} categories, {} series",
            chartData.getCategories() != null ? chartData.getCategories().size() : 0,
            chartData.getSeries() != null ? chartData.getSeries().size() : 0);
    }

    private void updateTables(XMLSlideShow ppt, List<PowerPointGenerationRequest.TableData> tableDataList) {
        int slideIndex = 0;
        int tableIndex = 0;

        for (XSLFSlide slide : ppt.getSlides()) {
            for (XSLFShape shape : slide.getShapes()) {
                if (shape instanceof XSLFTable) {
                    XSLFTable table = (XSLFTable) shape;
                    String currentTableId = String.format("table_%d_%d", slideIndex, tableIndex);
                    String altText = getTableAltText(table);

                    // Find matching table data by ID or alt text
                    PowerPointGenerationRequest.TableData matchingData = findTableData(
                        tableDataList, currentTableId, altText);

                    if (matchingData != null) {
                        updateTable(table, matchingData);
                        logger.debug("Updated table: {} (alt text: {})", currentTableId, altText);
                    } else {
                        logger.warn("No matching data for table: {} (alt text: {})", currentTableId, altText);
                    }
                    tableIndex++;
                }
            }
            slideIndex++;
            tableIndex = 0;
        }
    }

    /**
     * Finds table data matching by alt text (preferred) or auto-generated ID
     * Priority: 1. Alt text match, 2. Generated ID match
     */
    private PowerPointGenerationRequest.TableData findTableData(
            List<PowerPointGenerationRequest.TableData> tableDataList,
            String tableId, String altText) {

        // First try to match by alt text (preferred)
        if (altText != null && !altText.isEmpty()) {
            PowerPointGenerationRequest.TableData match = tableDataList.stream()
                .filter(data -> altText.equals(data.getTableId()))
                .findFirst()
                .orElse(null);

            if (match != null) {
                logger.debug("Found table data by alt text: {}", altText);
                return match;
            }
        }

        // Fallback to auto-generated ID
        PowerPointGenerationRequest.TableData match = tableDataList.stream()
            .filter(data -> tableId.equals(data.getTableId()))
            .findFirst()
            .orElse(null);

        if (match != null) {
            logger.debug("Found table data by generated ID: {}", tableId);
        }

        return match;
    }

    private void updateTable(XSLFTable table, PowerPointGenerationRequest.TableData tableData) {
        List<List<String>> data = tableData.getData();
        if (data == null || data.isEmpty()) {
            logger.warn("No data provided for table update");
            return;
        }

        logger.debug("Updating table - Incoming data: {} rows, Existing table: {} rows x {} cols",
            data.size(), table.getNumberOfRows(), table.getNumberOfColumns());

        // Ensure table has enough rows
        while (table.getNumberOfRows() < data.size()) {
            table.addRow();
            logger.trace("Added new row to table");
        }

        // Update table data
        for (int rowIndex = 0; rowIndex < data.size(); rowIndex++) {
            List<String> rowData = data.get(rowIndex);
            XSLFTableRow tableRow = table.getRows().get(rowIndex);

            // Ensure row has enough cells
            while (tableRow.getCells().size() < rowData.size()) {
                tableRow.addCell();
                logger.trace("Added new cell to row {}", rowIndex);
            }

            // Update cell data
            for (int colIndex = 0; colIndex < rowData.size(); colIndex++) {
                XSLFTableCell cell = tableRow.getCells().get(colIndex);
                cell.clearText();
                cell.setText(rowData.get(colIndex));
                logger.trace("Set cell[{},{}] = {}", rowIndex, colIndex, rowData.get(colIndex));
            }
        }

        logger.info("Table updated successfully - {} rows x {} columns",
            data.size(), data.isEmpty() ? 0 : data.get(0).size());
    }
}