package com.example.pptreport.dto;

import com.fasterxml.jackson.annotation.JsonProperty;

import java.util.List;

public class TemplateAnalysisResponse {
    
    @JsonProperty("placeholderCount")
    private int placeholderCount;
    
    @JsonProperty("chartCount")
    private int chartCount;
    
    @JsonProperty("tableCount")
    private int tableCount;
    
    @JsonProperty("placeholders")
    private List<String> placeholders;
    
    @JsonProperty("charts")
    private List<ChartInfo> charts;
    
    @JsonProperty("tables")
    private List<TableInfo> tables;
    
    public TemplateAnalysisResponse() {}
    
    public TemplateAnalysisResponse(int placeholderCount, int chartCount, int tableCount, 
                                  List<String> placeholders, List<ChartInfo> charts, 
                                  List<TableInfo> tables) {
        this.placeholderCount = placeholderCount;
        this.chartCount = chartCount;
        this.tableCount = tableCount;
        this.placeholders = placeholders;
        this.charts = charts;
        this.tables = tables;
    }
    
    // Getters and Setters
    public int getPlaceholderCount() { return placeholderCount; }
    public void setPlaceholderCount(int placeholderCount) { this.placeholderCount = placeholderCount; }
    
    public int getChartCount() { return chartCount; }
    public void setChartCount(int chartCount) { this.chartCount = chartCount; }
    
    public int getTableCount() { return tableCount; }
    public void setTableCount(int tableCount) { this.tableCount = tableCount; }
    
    public List<String> getPlaceholders() { return placeholders; }
    public void setPlaceholders(List<String> placeholders) { this.placeholders = placeholders; }
    
    public List<ChartInfo> getCharts() { return charts; }
    public void setCharts(List<ChartInfo> charts) { this.charts = charts; }
    
    public List<TableInfo> getTables() { return tables; }
    public void setTables(List<TableInfo> tables) { this.tables = tables; }
    
    public static class ChartInfo {
        @JsonProperty("chartId")
        private String chartId;
        
        @JsonProperty("slideIndex")
        private int slideIndex;
        
        @JsonProperty("altText")
        private String altText;
        
        public ChartInfo() {}
        
        public ChartInfo(String chartId, int slideIndex, String altText) {
            this.chartId = chartId;
            this.slideIndex = slideIndex;
            this.altText = altText;
        }
        
        // Getters and Setters
        public String getChartId() { return chartId; }
        public void setChartId(String chartId) { this.chartId = chartId; }
        
        public int getSlideIndex() { return slideIndex; }
        public void setSlideIndex(int slideIndex) { this.slideIndex = slideIndex; }
        
        public String getAltText() { return altText; }
        public void setAltText(String altText) { this.altText = altText; }
    }
    
    public static class TableInfo {
        @JsonProperty("tableId")
        private String tableId;
        
        @JsonProperty("slideIndex")
        private int slideIndex;
        
        @JsonProperty("rowCount")
        private int rowCount;
        
        @JsonProperty("columnCount")
        private int columnCount;
        
        public TableInfo() {}
        
        public TableInfo(String tableId, int slideIndex, int rowCount, int columnCount) {
            this.tableId = tableId;
            this.slideIndex = slideIndex;
            this.rowCount = rowCount;
            this.columnCount = columnCount;
        }
        
        // Getters and Setters
        public String getTableId() { return tableId; }
        public void setTableId(String tableId) { this.tableId = tableId; }
        
        public int getSlideIndex() { return slideIndex; }
        public void setSlideIndex(int slideIndex) { this.slideIndex = slideIndex; }
        
        public int getRowCount() { return rowCount; }
        public void setRowCount(int rowCount) { this.rowCount = rowCount; }
        
        public int getColumnCount() { return columnCount; }
        public void setColumnCount(int columnCount) { this.columnCount = columnCount; }
    }
}