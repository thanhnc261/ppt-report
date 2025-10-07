package com.example.pptreport.controller;

import com.example.pptreport.dto.ApiResponse;
import com.example.pptreport.dto.PowerPointGenerationRequest;
import com.example.pptreport.dto.TemplateAnalysisResponse;
import com.example.pptreport.service.PowerPointAnalysisService;
import com.example.pptreport.service.PowerPointGenerationService;
import javax.validation.Valid;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.core.io.ByteArrayResource;
import org.springframework.core.io.ClassPathResource;
import org.springframework.http.HttpHeaders;
import org.springframework.http.HttpStatus;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.*;
import org.springframework.web.multipart.MultipartFile;

import java.io.IOException;
import java.io.InputStream;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;

@RestController
@RequestMapping("/api/powerpoint")
@CrossOrigin(origins = "*")
public class PowerPointController {

    private static final Logger logger = LoggerFactory.getLogger(PowerPointController.class);
    private static final String DEFAULT_TEMPLATE = "template_01.pptx";

    @Autowired
    private PowerPointAnalysisService analysisService;

    @Autowired
    private PowerPointGenerationService generationService;

    /**
     * API to analyze PowerPoint template and return placeholder count, chart count, and table count
     * Template is optional - defaults to src/main/resources/template_01.pptx
     */
    @PostMapping("/analyze")
    public ResponseEntity<ApiResponse<TemplateAnalysisResponse>> analyzeTemplate(
            @RequestParam(value = "template", required = false) MultipartFile templateFile) {

        try {
            InputStream templateStream;
            String templateName;

            // Use default template if not provided
            if (templateFile == null || templateFile.isEmpty()) {
                logger.info("No template provided, using default template: {}", DEFAULT_TEMPLATE);
                ClassPathResource resource = new ClassPathResource(DEFAULT_TEMPLATE);
                templateStream = resource.getInputStream();
                templateName = DEFAULT_TEMPLATE;
            } else {
                if (!isValidPowerPointFile(templateFile)) {
                    return ResponseEntity.badRequest()
                        .body(ApiResponse.error("Invalid file format. Please upload a PowerPoint file (.pptx)"));
                }
                templateStream = templateFile.getInputStream();
                templateName = templateFile.getOriginalFilename();
            }

            logger.info("Analyzing PowerPoint template: {}", templateName);

            TemplateAnalysisResponse analysis = analysisService.analyzeTemplate(templateStream);

            logger.info("Template analysis completed successfully for: {}", templateName);
            return ResponseEntity.ok(ApiResponse.success("Template analyzed successfully", analysis));

        } catch (IOException e) {
            logger.error("Error analyzing template: {}", e.getMessage(), e);
            return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR)
                .body(ApiResponse.error("Error analyzing template: " + e.getMessage()));
        } catch (Exception e) {
            logger.error("Unexpected error during template analysis: {}", e.getMessage(), e);
            return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR)
                .body(ApiResponse.error("Unexpected error occurred during template analysis"));
        }
    }

    /**
     * API to generate PowerPoint file from template and data (workbook-only update)
     * Charts will require manual "Edit Data" click to display updated values
     * Template is optional - defaults to src/main/resources/template_01.pptx
     */
    @PostMapping("/generate")
    public ResponseEntity<?> generatePowerPoint(
            @RequestParam(value = "template", required = false) MultipartFile templateFile,
            @Valid @RequestPart("data") PowerPointGenerationRequest request) {

        try {
            InputStream templateStream;
            String templateName;

            // Use default template if not provided
            if (templateFile == null || templateFile.isEmpty()) {
                logger.info("No template provided, using default template: {}", DEFAULT_TEMPLATE);
                ClassPathResource resource = new ClassPathResource(DEFAULT_TEMPLATE);
                templateStream = resource.getInputStream();
                templateName = DEFAULT_TEMPLATE;
            } else {
                if (!isValidPowerPointFile(templateFile)) {
                    return ResponseEntity.badRequest()
                        .body(ApiResponse.error("Invalid file format. Please upload a PowerPoint file (.pptx)"));
                }
                templateStream = templateFile.getInputStream();
                templateName = templateFile.getOriginalFilename();
            }

            logger.info("Generating PowerPoint from template: {} (workbook-only update)", templateName);

            // Generate without chart cache refresh (workbook-only)
            byte[] generatedPpt = generationService.generatePowerPoint(templateStream, request, false);

            // Create response with generated file
            ByteArrayResource resource = new ByteArrayResource(generatedPpt);
            String filename = generateFilename(templateName);

            logger.info("PowerPoint generation completed successfully. Generated file size: {} bytes",
                       generatedPpt.length);

            return ResponseEntity.ok()
                .header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=\"" + filename + "\"")
                .contentType(MediaType.parseMediaType("application/vnd.openxmlformats-officedocument.presentationml.presentation"))
                .contentLength(generatedPpt.length)
                .body(resource);

        } catch (IOException e) {
            logger.error("Error generating PowerPoint: {}", e.getMessage(), e);
            return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR)
                .body(ApiResponse.error("Error generating PowerPoint: " + e.getMessage()));
        } catch (Exception e) {
            logger.error("Unexpected error during PowerPoint generation: {}", e.getMessage(), e);
            return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR)
                .body(ApiResponse.error("Unexpected error occurred during PowerPoint generation"));
        }
    }

    /**
     * API to generate PowerPoint file with chart cache refresh (immediate display)
     * Charts will display updated data immediately when PowerPoint opens
     * Uses XDDF API with axis ID and number format fixes
     * Template is optional - defaults to src/main/resources/template_01.pptx
     */
    @PostMapping("/generate-with-refresh")
    public ResponseEntity<?> generatePowerPointWithRefresh(
            @RequestParam(value = "template", required = false) MultipartFile templateFile,
            @Valid @RequestPart("data") PowerPointGenerationRequest request) {

        try {
            InputStream templateStream;
            String templateName;

            // Use default template if not provided
            if (templateFile == null || templateFile.isEmpty()) {
                logger.info("No template provided, using default template: {}", DEFAULT_TEMPLATE);
                ClassPathResource resource = new ClassPathResource(DEFAULT_TEMPLATE);
                templateStream = resource.getInputStream();
                templateName = DEFAULT_TEMPLATE;
            } else {
                if (!isValidPowerPointFile(templateFile)) {
                    return ResponseEntity.badRequest()
                        .body(ApiResponse.error("Invalid file format. Please upload a PowerPoint file (.pptx)"));
                }
                templateStream = templateFile.getInputStream();
                templateName = templateFile.getOriginalFilename();
            }

            logger.info("Generating PowerPoint from template: {} (with chart cache refresh)", templateName);

            // Generate with chart cache refresh (immediate display)
            byte[] generatedPpt = generationService.generatePowerPoint(templateStream, request, true);

            // Create response with generated file
            ByteArrayResource resource = new ByteArrayResource(generatedPpt);
            String filename = generateFilename(templateName);

            logger.info("PowerPoint generation with refresh completed successfully. Generated file size: {} bytes",
                       generatedPpt.length);

            return ResponseEntity.ok()
                .header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=\"" + filename + "\"")
                .contentType(MediaType.parseMediaType("application/vnd.openxmlformats-officedocument.presentationml.presentation"))
                .contentLength(generatedPpt.length)
                .body(resource);

        } catch (IOException e) {
            logger.error("Error generating PowerPoint with refresh: {}", e.getMessage(), e);
            return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR)
                .body(ApiResponse.error("Error generating PowerPoint: " + e.getMessage()));
        } catch (Exception e) {
            logger.error("Unexpected error during PowerPoint generation with refresh: {}", e.getMessage(), e);
            return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR)
                .body(ApiResponse.error("Unexpected error occurred during PowerPoint generation"));
        }
    }

    /**
     * API to generate PowerPoint file with CT* cache refresh (low-level XML approach)
     * Charts will display updated data immediately when PowerPoint opens
     * Uses CT* low-level XML manipulation for direct cache control
     * Template is optional - defaults to src/main/resources/template_01.pptx
     */
    @PostMapping("/generate-with-ct-cache")
    public ResponseEntity<?> generatePowerPointWithCTCache(
            @RequestParam(value = "template", required = false) MultipartFile templateFile,
            @Valid @RequestPart("data") PowerPointGenerationRequest request) {

        try {
            InputStream templateStream;
            String templateName;

            // Use default template if not provided
            if (templateFile == null || templateFile.isEmpty()) {
                logger.info("No template provided, using default template: {}", DEFAULT_TEMPLATE);
                ClassPathResource resource = new ClassPathResource(DEFAULT_TEMPLATE);
                templateStream = resource.getInputStream();
                templateName = DEFAULT_TEMPLATE;
            } else {
                if (!isValidPowerPointFile(templateFile)) {
                    return ResponseEntity.badRequest()
                        .body(ApiResponse.error("Invalid file format. Please upload a PowerPoint file (.pptx)"));
                }
                templateStream = templateFile.getInputStream();
                templateName = templateFile.getOriginalFilename();
            }

            logger.info("Generating PowerPoint from template: {} (with CT* cache refresh)", templateName);

            // Generate with CT* cache refresh (low-level XML approach)
            byte[] generatedPpt = generationService.generatePowerPoint(templateStream, request, true, true);

            // Create response with generated file
            ByteArrayResource resource = new ByteArrayResource(generatedPpt);
            String filename = generateFilename(templateName);

            logger.info("PowerPoint generation with CT* cache completed successfully. Generated file size: {} bytes",
                       generatedPpt.length);

            return ResponseEntity.ok()
                .header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=\"" + filename + "\"")
                .contentType(MediaType.parseMediaType("application/vnd.openxmlformats-officedocument.presentationml.presentation"))
                .contentLength(generatedPpt.length)
                .body(resource);

        } catch (IOException e) {
            logger.error("Error generating PowerPoint with CT* cache: {}", e.getMessage(), e);
            return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR)
                .body(ApiResponse.error("Error generating PowerPoint: " + e.getMessage()));
        } catch (Exception e) {
            logger.error("Unexpected error during PowerPoint generation with CT* cache: {}", e.getMessage(), e);
            return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR)
                .body(ApiResponse.error("Unexpected error occurred during PowerPoint generation"));
        }
    }

    /**
     * Health check endpoint
     */
    @GetMapping("/health")
    public ResponseEntity<ApiResponse<String>> healthCheck() {
        return ResponseEntity.ok(ApiResponse.success("PowerPoint service is running"));
    }

    /**
     * Get API information
     */
    @GetMapping("/info")
    public ResponseEntity<ApiResponse<Object>> getApiInfo() {
        return ResponseEntity.ok(ApiResponse.success("API Information", new Object() {
            public final String service = "PowerPoint Report Generator";
            public final String version = "1.2.0";
            public final String[] endpoints = {
                "POST /api/powerpoint/analyze - Analyze template structure",
                "POST /api/powerpoint/generate - Generate PowerPoint (workbook-only, requires manual refresh)",
                "POST /api/powerpoint/generate-with-refresh - Generate PowerPoint (XDDF cache with fixes)",
                "POST /api/powerpoint/generate-with-ct-cache - Generate PowerPoint (CT* low-level XML cache)",
                "GET /api/powerpoint/health - Health check",
                "GET /api/powerpoint/info - API information"
            };
            public final String description = "Service for analyzing PowerPoint templates and generating reports with dynamic data";
            public final String note = "/generate: workbook-only (manual refresh). /generate-with-refresh: XDDF cache + fixes (immediate). /generate-with-ct-cache: CT* XML cache (immediate, more control).";
        }));
    }

    private boolean isValidPowerPointFile(MultipartFile file) {
        String filename = file.getOriginalFilename();
        if (filename == null) {
            return false;
        }
        
        String contentType = file.getContentType();
        return filename.toLowerCase().endsWith(".pptx") || 
               (contentType != null && contentType.equals("application/vnd.openxmlformats-officedocument.presentationml.presentation"));
    }

    private String generateFilename(String originalFilename) {
        String timestamp = LocalDateTime.now().format(DateTimeFormatter.ofPattern("yyyyMMdd_HHmmss"));
        String baseName = originalFilename != null ? 
            originalFilename.replaceFirst("\\.[^.]+$", "") : "generated_report";
        return String.format("%s_generated_%s.pptx", baseName, timestamp);
    }
}