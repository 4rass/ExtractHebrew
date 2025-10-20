# PDF to Excel BiDi Converter

A Python script that extracts tabular data from PDF files containing Hebrew and English text, and converts it to a properly formatted Excel file with bidirectional (BiDi) text support.

## 🎯 Purpose

This script solves common issues when working with PDF files containing mixed Hebrew/English content:
- Extracts table data from PDF files
- Handles Hebrew text directionality issues
- Creates Excel files with proper RTL (Right-to-Left) support
- Maintains correct text alignment and formatting

## 📋 Requirements
 
```bash
pip install pdfplumber openpyxl python-bidi pandas
```

### Dependencies:
- **pdfplumber**: PDF text and table extraction
- **openpyxl**: Excel file creation and formatting
- **python-bidi**: Hebrew/Arabic bidirectional text handling
- **pandas**: Data manipulation and processing

## 🚀 Quick Start

1. **Update file paths** in the script:
```python
pdf_path = Path("your_pdf_file.pdf")
excel_path = Path("output_file.xlsx")
```

2. **Run the script**:
```bash
python pdf_to_excel_converter.py
```

3. **Output**: Excel file with properly formatted Hebrew/English content

## 📖 How It Works

### 1. PDF Processing
```python
with pdfplumber.open(pdf_path) as pdf:
    for page_num, page in enumerate(pdf.pages, 1):
        tables = page.extract_tables({
            "vertical_strategy": "lines",
            "horizontal_strategy": "lines", 
            "intersection_tolerance": 5,
        })
```
- Opens PDF and extracts tables from each page
- Uses line-based detection for better table recognition
- Processes each page separately

### 2. Hebrew Text Handling

#### Core Function: `reverse_hebrew_words()`
```python
def reverse_hebrew_words(text: str) -> str:
    """
    Finds and reverses only Hebrew words within a string,
    leaving numbers, symbols, and English text in place.
    Example: "קדב - 123" -> "בדק - 123"
    """
```

**Why reverse Hebrew words?**
- PDF extraction often reverses Hebrew character order
- This function corrects the character sequence
- Preserves numbers, punctuation, and English text

**How it works:**
1. Uses Unicode normalization (`NFC`) for consistent character handling
2. Regex pattern `[\u0590-\u05FF]+` identifies Hebrew character sequences
3. Reverses only the Hebrew portions using `[::-1]`

### 3. Bidirectional Text Processing

```python
clean = [
    reverse_hebrew_words(get_display(str(cell).strip())) 
    if isinstance(cell, str) else ""
    for cell in row
]
```

**Two-step process:**
1. **`get_display()`**: Applies Unicode bidirectional algorithm
2. **`reverse_hebrew_words()`**: Corrects Hebrew character order

### 4. Excel Formatting

#### RTL Sheet Setup
```python
ws.sheet_view.rightToLeft = True  # Enable RTL mode
```

#### Column Alignment Strategy
```python
if col_name == "משימה":  # Task column
    cell.alignment = left_align    # Left-aligned for mixed content
else:
    cell.alignment = align         # Right-aligned for Hebrew
```

#### Visual Row Reversal
```python
ws.append(visual_row[::-1])  # Reverse column order for RTL display
```

## 🔧 Configuration

### Column Headers
```python
COLUMN_HEADERS = ["שעת התחלה", "שעת סיום", "תחנת מוצא", "משימה", "#", "מירס", "שם עובד"]
```
Modify this list to match your PDF's column structure.

### Styling Options
```python
font = Font(name="Arial", size=15)
align = Alignment(horizontal="right", vertical="center", wrap_text=True)
left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)
```

### Table Extraction Parameters
```python
tables = page.extract_tables({
    "vertical_strategy": "lines",      # How to detect column boundaries
    "horizontal_strategy": "lines",    # How to detect row boundaries  
    "intersection_tolerance": 5,       # Line intersection sensitivity
})
```

## 📊 Output Structure

The script creates an Excel file with:
- **Multiple sheets**: One per PDF page (`עמוד 1`, `עמוד 2`, etc.)
- **RTL layout**: Proper Hebrew text direction
- **Auto-sized columns**: Based on content width
- **Mixed alignment**: 
  - Hebrew columns: Right-aligned
  - Task column (`משימה`): Left-aligned for mixed content

## 🐛 Common Issues & Solutions

### Issue: Hebrew text appears backwards
**Solution**: The `reverse_hebrew_words()` function should fix this. If not, check:
- PDF extraction quality
- Unicode normalization
- Character encoding

### Issue: Mixed content (Hebrew + English + Numbers) gets reordered
**Solution**: 
- Use the bidirectional isolation script provided separately
- Apply protection before `get_display()` processing

### Issue: Table extraction misses data
**Solution**: Adjust extraction parameters:
```python
"intersection_tolerance": 10,  # Increase for less precise PDFs
"snap_tolerance": 5,           # Add for better line detection
```

### Issue: Excel columns are misaligned
**Solution**: 
- Verify `COLUMN_HEADERS` matches your PDF structure
- Check the column reversal logic in the styling section

## 🔄 Processing Flow

```
PDF File
    ↓
[pdfplumber] Extract tables
    ↓  
[get_display] Apply BiDi algorithm
    ↓
[reverse_hebrew_words] Fix Hebrew character order
    ↓
[pandas] Structure data
    ↓
[openpyxl] Create Excel with RTL support
    ↓
Excel File
```

## 📝 Example Usage

```python
# Input PDF: Hebrew work schedule
# Content: Time slots, locations, employee names in Hebrew/English

# Output Excel:
# - Sheet per page
# - Proper Hebrew display  
# - Right-aligned headers
# - Left-aligned mixed content columns
# - Auto-sized columns
```

## 🎯 Best Practices

1. **Test with sample PDFs** before processing large files
2. **Backup original files** before conversion
3. **Verify column headers** match your PDF structure
4. **Check Hebrew display** in the output Excel file
5. **Adjust extraction parameters** if tables aren't detected properly

## 🔧 Customization

### For different PDF structures:
1. Update `COLUMN_HEADERS`
2. Modify alignment rules in the styling section
3. Adjust table extraction parameters

### For different languages:
1. Update Unicode ranges in `reverse_hebrew_words()`
2. Modify font and alignment settings
3. Adjust RTL/LTR sheet orientation

## 📚 Additional Resources

- [pdfplumber documentation](https://github.com/jsvine/pdfplumber)
- [openpyxl documentation](https://openpyxl.readthedocs.io/)
- [Unicode Bidirectional Algorithm](https://unicode.org/reports/tr9/)
- [Hebrew Unicode Range](https://en.wikipedia.org/wiki/Hebrew_(Unicode_block))

---

**Note**: This script is specifically designed for Hebrew/English mixed content. For other RTL languages (Arabic, etc.), modify the Unicode ranges accord