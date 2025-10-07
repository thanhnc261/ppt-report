package com.example.pptreport.dto;

import com.fasterxml.jackson.annotation.JsonProperty;
import javax.validation.Valid;
import javax.validation.constraints.NotNull;

import java.util.List;
import java.util.Map;

public class PowerPointGenerationRequest {
    
    @JsonProperty("placeholderData")
    @Valid
    private Map<String, String> placeholderData;
    
    @JsonProperty("chartData")
    @Valid
    private List<ChartData> chartData;
    
    @JsonProperty("tableData")
    @Valid
    private List<TableData> tableData;
    
    public PowerPointGenerationRequest() {}
    
    // Getters and Setters
    public Map<String, String> getPlaceholderData() { return placeholderData; }
    public void setPlaceholderData(Map<String, String> placeholderData) { this.placeholderData = placeholderData; }
    
    public List<ChartData> getChartData() { return chartData; }
    public void setChartData(List<ChartData> chartData) { this.chartData = chartData; }
    
    public List<TableData> getTableData() { return tableData; }
    public void setTableData(List<TableData> tableData) { this.tableData = tableData; }
    
    public static class ChartData {
        @JsonProperty("chartId")
        @NotNull
        private String chartId;
        
        @JsonProperty("categories")
        private List<String> categories;
        
        @JsonProperty("series")
        @Valid
        private List<SeriesData> series;
        
        public ChartData() {}
        
        // Getters and Setters
        public String getChartId() { return chartId; }
        public void setChartId(String chartId) { this.chartId = chartId; }
        
        public List<String> getCategories() { return categories; }
        public void setCategories(List<String> categories) { this.categories = categories; }
        
        public List<SeriesData> getSeries() { return series; }
        public void setSeries(List<SeriesData> series) { this.series = series; }
        
        public static class SeriesData {
            @JsonProperty("name")
            private String name;
            
            @JsonProperty("values")
            private List<Double> values;
            
            public SeriesData() {}
            
            public SeriesData(String name, List<Double> values) {
                this.name = name;
                this.values = values;
            }
            
            // Getters and Setters
            public String getName() { return name; }
            public void setName(String name) { this.name = name; }
            
            public List<Double> getValues() { return values; }
            public void setValues(List<Double> values) { this.values = values; }
        }
    }
    
    public static class TableData {
        @JsonProperty("tableId")
        @NotNull
        private String tableId;
        
        @JsonProperty("data")
        @NotNull
        private List<List<String>> data;
        
        @JsonProperty("hasHeader")
        private boolean hasHeader = true;
        
        public TableData() {}
        
        public TableData(String tableId, List<List<String>> data, boolean hasHeader) {
            this.tableId = tableId;
            this.data = data;
            this.hasHeader = hasHeader;
        }
        
        // Getters and Setters
        public String getTableId() { return tableId; }
        public void setTableId(String tableId) { this.tableId = tableId; }
        
        public List<List<String>> getData() { return data; }
        public void setData(List<List<String>> data) { this.data = data; }
        
        public boolean isHasHeader() { return hasHeader; }
        public void setHasHeader(boolean hasHeader) { this.hasHeader = hasHeader; }
    }
}