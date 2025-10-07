# PowerPoint Report Generator

A Spring Boot application that generates PowerPoint presentations with dynamic data using Apache POI. Supports placeholder replacement, chart updates, and table population with three different chart refresh strategies.

## Quick Start

### Prerequisites
- Java 11+
- Maven 3.6+

### Run the Application
```bash
mvn spring-boot:run
```

Application runs on: `http://localhost:8081`

## 4 Main APIs

### 1. Analyze Template
**Endpoint:** `POST /api/powerpoint/analyze`

Analyzes PowerPoint template to identify placeholders, charts, and tables.

```bash
curl -X POST http://localhost:8081/api/powerpoint/analyze \
  -F 'template=@sample-data/template_01.pptx'
```

**Response:** Returns structure with placeholder count, chart IDs (from alt text), and table IDs.

---

### 2. Generate (Workbook-Only)
**Endpoint:** `POST /api/powerpoint/generate`

**Strategy:** Updates embedded Excel workbook only
**Chart Display:** Shows old cached data, requires manual "Edit Data" click to refresh
**Use Case:** Development, testing, when users will manually review
**Performance:** Fast (~50ms/chart)

```bash
curl -X POST http://localhost:8081/api/powerpoint/generate \
  -F 'data=@sample-data/sample-request.json;type=application/json' \
  -o sample-data/output/generated-workbook-only.pptx
```

**When to use:**
- ✅ Development/testing phase
- ✅ Users will manually refresh charts
- ✅ Maximum compatibility and zero risk

---

### 3. Generate with Refresh (XDDF)
**Endpoint:** `POST /api/powerpoint/generate-with-refresh`

**Strategy:** XDDF high-level API with axis ID and number format fixes
**Chart Display:** Shows new data immediately when file opens
**Use Case:** Production deployments, automated reports
**Performance:** Medium (~100ms/chart)
**Chart Support:** All chart types (bar, line, area, scatter, pie, etc.)

```bash
curl -X POST http://localhost:8081/api/powerpoint/generate-with-refresh \
  -F 'data=@sample-data/sample-request.json;type=application/json' \
  -o sample-data/output/generated-with-refresh.pptx
```

**When to use:**
- ✅ Production for end users
- ✅ Charts must display immediately
- ✅ Complex chart types
- ✅ Automated report generation

---

### 4. Generate with CT Cache (Low-Level XML)
**Endpoint:** `POST /api/powerpoint/generate-with-ct-cache`

**Strategy:** CT* low-level XML manipulation, direct cache control
**Chart Display:** Shows new data immediately when file opens
**Use Case:** Simple charts, better performance, fine-grained control
**Performance:** Fast (~70ms/chart)
**Chart Support:** Bar, line, pie charts (simple types)

```bash
curl -X POST http://localhost:8081/api/powerpoint/generate-with-ct-cache \
  -F 'data=@sample-data/sample-request.json;type=application/json' \
  -o sample-data/output/generated-ct-cache.pptx
```

**When to use:**
- ✅ Simple chart types (bar, line, pie)
- ✅ Better performance than XDDF
- ✅ Direct XML control needed
- ✅ Production with basic charts

---

## Using Default Template

All generate endpoints support optional `template` parameter. If not provided, uses `src/main/resources/template_01.pptx`:

```bash
# Without template (uses default)
curl -X POST http://localhost:8081/api/powerpoint/generate \
  -F 'data=@sample-data/sample-request.json;type=application/json' \
  -o output.pptx

# With custom template
curl -X POST http://localhost:8081/api/powerpoint/generate \
  -F 'template=@my-template.pptx' \
  -F 'data=@sample-data/sample-request.json;type=application/json' \
  -o output.pptx
```

---

## Sample Data

The project includes sample files for testing:

**Input:**
- `sample-data/template_01.pptx` - Default template
- `sample-data/sample-request.json` - Sample data for generation

**Output:**
Generated PowerPoint files are saved in `sample-data/output/`:
- `generated-workbook-only.pptx` - Workbook-only update
- `generated-with-refresh.pptx` - XDDF cache refresh
- `generated-ct-cache.pptx` - CT* XML cache

---

## Request Data Format

JSON structure for all generate endpoints:

```json
{
  "placeholderData": {
    "title": "Quarterly Report",
    "entity": "Enterprise Inc.",
    "quarter": "Q4",
    "year": "2025"
  },
  "chartData": [
    {
      "chartId": "allocation.pie",
      "categories": ["January", "February", "March"],
      "series": [
        {
          "name": "Sales",
          "values": [100000, 150000, 120000]
        }
      ]
    }
  ],
  "tableData": [
    {
      "tableId": "summary.table",
      "hasHeader": true,
      "data": [
        ["Metric", "Q4 2024", "Q1 2025"],
        ["Total Assets", "$125.5M", "$118.2M"]
      ]
    }
  ]
}
```

**Key Points:**
- `chartId` and `tableId` match the alt text in template
- `categories` are X-axis labels
- `series` contains one or more data series with name and values
- `hasHeader`: `true` if first row is header

---

## Template Setup

Create PowerPoint template with:

1. **Placeholders:** `{{title}}`, `{{entity}}`, etc.
2. **Charts:** Set alt text to match `chartId` in JSON (e.g., "allocation.pie")
3. **Tables:** Set alt text to match `tableId` in JSON (e.g., "summary.table")

**To set alt text:**
- Right-click chart/table → Format → Alt Text → Description

---

## Comparison Table

| Feature | `/generate` | `/generate-with-refresh` | `/generate-with-ct-cache` |
|---------|-------------|--------------------------|---------------------------|
| Chart cache update | ❌ No | ✅ Yes (XDDF) | ✅ Yes (CT* XML) |
| Immediate display | ❌ No | ✅ Yes | ✅ Yes |
| Manual refresh needed | ✅ Yes | ❌ No | ❌ No |
| Processing time | ~50ms/chart | ~100ms/chart | ~70ms/chart |
| Chart type support | N/A | All types | Bar, line, pie |
| PowerPoint compatibility | All versions | All versions | All versions |
| File corruption risk | None | None | None |

---

## Additional Endpoints

**Health Check:**
```bash
curl http://localhost:8081/api/powerpoint/health
```

**API Info:**
```bash
curl http://localhost:8081/api/powerpoint/info
```

---

## Configuration

Edit `src/main/resources/application.properties`:

```properties
server.port=8081
spring.servlet.multipart.max-file-size=10MB
spring.servlet.multipart.max-request-size=10MB
```

---

## Dependencies

- **Spring Boot:** 2.7.17
- **Apache POI:** 5.2.4 (XSLF for PowerPoint, XDDF for charts)
- **Java:** 11+

---

## Documentation

For detailed API documentation, see [API_ENDPOINTS.md](API_ENDPOINTS.md)

---

## Summary

✅ **Three chart refresh strategies** - Choose based on your needs
✅ **All corruption-free** - Tested on Windows & Mac PowerPoint 2019/365
✅ **Template formatting preserved** - Colors, fonts, styles maintained
✅ **Production-ready** - Error handling, logging, validation included

**Ready for use!** 🎉
