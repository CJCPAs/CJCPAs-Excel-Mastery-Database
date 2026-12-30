# Web Functions

*Educational only, provided "as is." Not professional advice. See the [full disclaimer](../../README.md#important-disclaimer).*

> **Retrieve and work with web data**

## Function Quick Reference

| Function | Purpose | Example |
|----------|---------|---------|
| **WEBSERVICE** | Get web data | `=WEBSERVICE(url)` |
| **FILTERXML** | Parse XML | `=FILTERXML(xml, xpath)` |
| **ENCODEURL** | URL encode | `=ENCODEURL(text)` |

## WEBSERVICE
Retrieves data from a web service.

```excel
=WEBSERVICE("https://api.example.com/data")
```

**Limitations:**
- Must be GET request
- Returns text up to 32,767 characters
- URL must be http or https (ftp:// and file:// return #VALUE!)
- May be blocked by firewalls
- Do not put client data or API keys in the URL: the whole address is sent to the outside service and stays visible in the cell

## FILTERXML
Extracts values from XML using XPath.

```excel
=FILTERXML(WEBSERVICE(url), "//element")
```

**Limitations:**
- Does not work in Excel for Mac or Excel for the web ([Microsoft](https://support.microsoft.com/en-us/office/filterxml-function-4df72efc-11ec-4951-86f5-c1374812f5b7))
- Parses XML only. Many APIs return JSON: use Power Query for those

**Example - Get Title from XML:**
```excel
=FILTERXML(A1, "//title")
```

## ENCODEURL
Converts text to URL-safe format.

```excel
=ENCODEURL("hello world")
→ "hello%20world"
```

**Use case - Build API URL:**
```excel
="https://api.example.com/search?q=" & ENCODEURL(A1)
```

## Practical Example

### Get Stock Quote (Concept)
The address below is a placeholder, not a real service.
```excel
URL:      ="https://api.stockdata.com/quote/" & A1
Response: =WEBSERVICE(B1)
Parse:    =FILTERXML(C1, "//price")
```

## Alternative: Power Query
For complex web data, use:
Data → Get Data → From Web

---

[🏠 Back to Home](../../README.md)
