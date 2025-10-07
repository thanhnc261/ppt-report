package com.example.pptreport.service;

import com.example.pptreport.dto.TemplateAnalysisResponse;
import org.apache.poi.xslf.usermodel.*;
import org.openxmlformats.schemas.drawingml.x2006.main.CTNonVisualDrawingProps;
import org.openxmlformats.schemas.presentationml.x2006.main.CTGraphicalObjectFrame;
import org.openxmlformats.schemas.presentationml.x2006.main.CTGraphicalObjectFrameNonVisual;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.stereotype.Service;

import java.io.IOException;
import java.io.InputStream;
import java.util.ArrayList;
import java.util.HashSet;
import java.util.List;
import java.util.Set;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

@Service
public class PowerPointAnalysisService {

    private static final Logger logger = LoggerFactory.getLogger(PowerPointAnalysisService.class);
    
    // Pattern to match placeholders like {{placeholder}} or ${placeholder}
    private static final Pattern PLACEHOLDER_PATTERN = Pattern.compile("\\{\\{([^}]+)\\}\\}|\\$\\{([^}]+)\\}");

    public TemplateAnalysisResponse analyzeTemplate(InputStream templateStream) throws IOException {
        XMLSlideShow ppt = new XMLSlideShow(templateStream);
        
        Set<String> placeholders = new HashSet<>();
        List<TemplateAnalysisResponse.ChartInfo> charts = new ArrayList<>();
        List<TemplateAnalysisResponse.TableInfo> tables = new ArrayList<>();
        
        int slideIndex = 0;
        for (XSLFSlide slide : ppt.getSlides()) {
            analyzePlaceholdersInSlide(slide, placeholders);
            analyzeChartsInSlide(slide, slideIndex, charts);
            analyzeTablesInSlide(slide, slideIndex, tables);
            slideIndex++;
        }
        
        ppt.close();
        
        logger.info("Analysis complete - Placeholders: {}, Charts: {}, Tables: {}", 
                   placeholders.size(), charts.size(), tables.size());
        
        return new TemplateAnalysisResponse(
            placeholders.size(),
            charts.size(),
            tables.size(),
            new ArrayList<>(placeholders),
            charts,
            tables
        );
    }

    private void analyzePlaceholdersInSlide(XSLFSlide slide, Set<String> placeholders) {
        for (XSLFShape shape : slide.getShapes()) {
            extractPlaceholdersFromShape(shape, placeholders);
        }
    }

    private void extractPlaceholdersFromShape(XSLFShape shape, Set<String> placeholders) {
        if (shape instanceof XSLFTextShape) {
            XSLFTextShape textShape = (XSLFTextShape) shape;
            String text = textShape.getText();
            if (text != null) {
                extractPlaceholdersFromText(text, placeholders);
            }
        } else if (shape instanceof XSLFGroupShape) {
            XSLFGroupShape groupShape = (XSLFGroupShape) shape;
            for (XSLFShape childShape : groupShape.getShapes()) {
                extractPlaceholdersFromShape(childShape, placeholders);
            }
        }
    }

    private void extractPlaceholdersFromText(String text, Set<String> placeholders) {
        Matcher matcher = PLACEHOLDER_PATTERN.matcher(text);
        while (matcher.find()) {
            String placeholder = matcher.group(1) != null ? matcher.group(1) : matcher.group(2);
            if (placeholder != null && !placeholder.trim().isEmpty()) {
                placeholders.add(placeholder.trim());
            }
        }
    }

    /**
     * Extracts alt text (description) from a chart's XML properties
     */
    private String getChartAltText(XSLFGraphicFrame graphicFrame) {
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

    private void analyzeChartsInSlide(XSLFSlide slide, int slideIndex, List<TemplateAnalysisResponse.ChartInfo> charts) {
        for (XSLFShape shape : slide.getShapes()) {
            if (shape instanceof XSLFGraphicFrame) {
                XSLFGraphicFrame graphicFrame = (XSLFGraphicFrame) shape;
                if (graphicFrame.hasChart()) {
                    String chartId = generateChartId(slideIndex, charts.size());
                    String altText = getChartAltText(graphicFrame);

                    // Provide default text if alt text is not set
                    String displayText = (altText != null && !altText.isEmpty())
                        ? altText
                        : "Chart " + (charts.size() + 1);

                    charts.add(new TemplateAnalysisResponse.ChartInfo(chartId, slideIndex, displayText));
                    logger.debug("Found chart on slide {}: chartId={}, altText={}", slideIndex, chartId, displayText);
                }
            }
        }
    }

    private void analyzeTablesInSlide(XSLFSlide slide, int slideIndex, List<TemplateAnalysisResponse.TableInfo> tables) {
        for (XSLFShape shape : slide.getShapes()) {
            if (shape instanceof XSLFTable) {
                XSLFTable table = (XSLFTable) shape;
                String tableId = generateTableId(slideIndex, tables.size());
                String altText = getTableAltText(table);
                int rowCount = table.getNumberOfRows();
                int columnCount = table.getNumberOfColumns();

                tables.add(new TemplateAnalysisResponse.TableInfo(tableId, slideIndex, rowCount, columnCount));
                logger.debug("Found table on slide {}: tableId={}, altText={}, size={}x{}",
                    slideIndex, tableId, altText, rowCount, columnCount);
            }
        }
    }

    private String generateChartId(int slideIndex, int chartIndex) {
        return String.format("chart_%d_%d", slideIndex, chartIndex);
    }

    private String generateTableId(int slideIndex, int tableIndex) {
        return String.format("table_%d_%d", slideIndex, tableIndex);
    }
}