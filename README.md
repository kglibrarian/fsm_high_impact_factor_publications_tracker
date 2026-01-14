# PubMed High Impact Factor Publications Tracker

A comprehensive pipeline for tracking and analyzing high-impact publications from Northwestern University Feinberg School of Medicine, Lurie Children's Hospital, and Shirley Ryan AbilityLab.

> **Note:** This pipeline was developed with substantial assistance from **Claude (Sonnet 4.5)**, Anthropic's AI assistant. Claude helped with code architecture, documentation, debugging, and implementing best practices throughout the development process.


## Overview

This pipeline automatically retrieves publications from high-impact journals (Impact Factor ≥10), identifies Northwestern-affiliated authors, and generates formatted Excel and Word document reports with rich metadata and citation formatting.

**Key Features:**
- ✅ Automated PubMed searches for high-impact journals
- ✅ Comprehensive affiliation detection (70+ Feinberg departments/centers)
- ✅ Formatted Excel reports with tracked changes support
- ✅ Word documents with hyperlinked citations
- ✅ Bold formatting for Northwestern authors
- ✅ Document type classification (70+ types)
- ✅ NLM-style citations with clickable PubMed links

---

## Files in This Repository

### Main Scripts
- **`pubmed_highimpact_tracker.py`** - Standalone Python script (recommended for production)
- **`PubMed High Impact Factor Publications Tracker (main).ipynb`** - Jupyter notebook version (for development/testing)

### Documentation
- **`README.md`** - This file
- **`ROBUST_AFFILIATION_CHECKING_GUIDE.md`** - Details on affiliation detection
- **`WORD_DOCUMENT_EXPORT_GUIDE.md`** - Word document generation documentation
- **`BOLD_FINAL_FIX_EXPLAINED.md`** - Author bolding implementation

### Generated Files (in `output/` folder)
- **`YYYY_MM PubMed_Results.xlsx`** - Main Excel report with two sheets
- **`YYYY_MM PubMed_Results_Citations.docx`** - Word document with formatted citations

---

## Requirements

### Software
- **Python 3.7+**
- **Node.js** (optional, only if using Node.js-based Word generation)

### Python Libraries
```bash
pip install biopython pandas requests xlsxwriter python-docx
```

**Required packages:**
- `biopython` - PubMed API access via Entrez
- `pandas` - Data manipulation
- `requests` - CrossRef DOI lookups
- `xlsxwriter` - Excel file generation with formatting
- `python-docx` - Word document generation

---

## Quick Start Guide

### 1. Initial Setup

**Install dependencies:**
```bash
pip install biopython pandas requests xlsxwriter python-docx
```

**Configure your email:**
Open the script and set your email address (required by NCBI):
```python
USER_EMAIL = "[email protected]"  # CHANGE THIS
```

### 2. Monthly Workflow

**Step 1: Update Configuration**

Edit these four lines at the top of the script:
```python
# Date range for PubMed search
SEARCH_START_DATE = '2025/12/01'  # First day of month
SEARCH_END_DATE = '2025/12/31'    # Last day of month

# For filename and Word document title
TARGET_MONTH = 'Dec'
TARGET_YEAR = '2025'
```

**Step 2: Run the Script**

**Option A: Python Script (Recommended)**
```bash
python pubmed_highimpact_tracker.py
```

**Option B: Jupyter Notebook**
```bash
jupyter notebook
# Then open "PubMed High Impact Factor Publications Tracker (main).ipynb"
# Run All Cells
```

**Step 3: Review Outputs**

Check the `output/` folder for:
- `2025_12 PubMed_Results.xlsx`
- `2025_12 PubMed_Results_Citations.docx`

---

## Excel File Structure

### Sheet 1: "Feinberg Present"
Articles with at least one Northwestern/Feinberg/Lurie/Shirley author.

**Sorting:**
- **Include = 1** (top rows): Feinberg authors AND document type is Article/Review/Guideline
- **Include = 0** (bottom rows): Feinberg authors BUT document type is other (letters, editorials, etc.)
- Within each group: Alphabetical by first author

### Sheet 2: "Feinberg Not Present"
Articles with Northwestern authors but no Feinberg/Lurie/Shirley affiliation.

**Example:** Northwestern Kellogg School of Management, McCormick School of Engineering, etc.

### Column Structure

**Columns A-M: Document Type Flags**
- A: Include (1 or 0)
- B: Article
- C: Review
- D: Guideline
- E: Letters Included
- F: Letters Not Included
- G: Editorial Material
- H: Meeting Abstract
- I: Book
- J: News Item
- K: Biographical Item
- L: Correction
- M: Other

**Columns N-AJ: Publication Metadata**
- Authors (with Northwestern authors in bold)
- Article title
- Journal name (italicized in NLM citation)
- Publication date
- DOI
- PMID
- Volume, Issue, Pages
- Document types
- Affiliation presence flags
- **PubMed Link** (clickable URL)
- **NLM Citation** (formatted citation with rich text)

---

## Word Document Structure

### Header
```
Northwestern University Feinberg School of Medicine
High-Impact Publications - Dec 2025
```

### Citations (Numbered)
```
1. Smith J, Johnson K, Chen L. Machine learning approaches in predicting 
   treatment response. Nature Medicine. Dec 2025; 31(12):2045-2058.
```

**Formatting:**
- **Numbered** citations (1, 2, 3...)
- **Article titles** are blue, underlined hyperlinks to PubMed
- **Northwestern authors** are bold
- **Journal names** are italicized
- **All text** is Arial 12pt
- **Sorted** alphabetically by first author
- **Only includes** articles with Include flag = 1

---

## Affiliation Detection

### Comprehensive Department Matching

The pipeline recognizes **70+ Feinberg-affiliated keywords**, including:

**Direct Names:**
- Feinberg, Lurie, Shirley Ryan AbilityLab (SRA), Rehabilitation Institute of Chicago (RIC)

**Clinical Departments:**
- Preventive Medicine, Internal Medicine, Emergency Medicine, Family Medicine, Physical Medicine and Rehabilitation

**Basic Science:**
- Biochemistry and Molecular Genetics, Cell and Developmental Biology, Microbiology-Immunology, Neuroscience, Pathology, Pharmacology, Physiology

**Specialties:**
- Anesthesiology, Dermatology, Neurology, OB/GYN, Ophthalmology, Orthopaedic Surgery, Otolaryngology, Pediatrics, Psychiatry, Radiology, Surgery, Urology

**Centers & Institutes:**
- Robert H Lurie Comprehensive Cancer Center, Simpson Querrey, Mesulam Center, Bluhm Cardiovascular Institute, Center for Genetic Medicine

**VA Affiliations:**
- Jesse Brown VA Medical Center, Edward Hines Jr VA Hospital

**Why This Matters:**
Authors often list their department instead of "Feinberg School of Medicine."

**Example:**
```
"Department of Preventive Medicine, Northwestern University"
```
Is correctly identified as **Feinberg: Yes** ✅

See `ROBUST_AFFILIATION_CHECKING_GUIDE.md` for complete keyword list.

---

## Document Type Classification

### 70+ PubMed Document Types

The pipeline maps PubMed publication types to Web of Science categories with priority ranking:

**High Priority:**
- Retraction, Expression of Concern
- Correction, Published Erratum
- Review, Meta-Analysis, Systematic Review

**Standard Types:**
- Article (includes clinical trials, case reports)
- Editorial Material, Letter
- Meeting Abstract
- News Item, Biographical Item
- Book Chapter, Data Paper

**Title-Based Adjustments:**
- "-Reply" or "-Comment" in title → Letter
- "Guideline" in title → Guideline
- "Correction:" in title → Correction

See full classification system in the script's `PUBMED_TO_WOS_DOCTYPE_MAP` dictionary.

---

## Configuration Options

### Search Parameters

**Journal List** (lines 45-100):
```python
JOURNAL_SEARCH_QUERY = '(
    "JAMA"[Journal] OR
    "Nature"[Journal] OR
    "Science"[Journal] OR
    # ... etc
)'
```
Modify to add/remove journals from the search.

**Date Range** (lines 26-36):
```python
SEARCH_START_DATE = '2025/12/01'
SEARCH_END_DATE = '2025/12/31'
TARGET_MONTH = 'Dec'
TARGET_YEAR = '2025'
```
Update monthly for each run.

**Output Location** (line 109):
```python
OUTPUT_FOLDER = 'output'
```
Change to save files elsewhere.

### Affiliation Keywords

**Add Departments/Centers** (Section 5, lines ~1130-1180):
```python
FEINBERG_KEYWORDS = [
    # Existing keywords...
    
    # Add new ones here:
    'new department name',
    'new center name',
]
```

All matching is case-insensitive.

---

## Monthly Workflow Details

### Step-by-Step Process

**1. Data Retrieval (~5-10 minutes)**
   - Queries PubMed for high-impact journals
   - Retrieves full record details for each article
   - Extracts authors, affiliations, publication types
   - Looks up DOIs via CrossRef

**2. Data Processing (~1-2 minutes)**
   - Filters by publication date
   - Checks affiliations (70+ keywords)
   - Classifies document types (70+ types)
   - Generates formatted citations
   - Creates author lists with bold markers

**3. Excel Generation (~1 minute)**
   - Creates two-sheet workbook
   - Applies formatting (borders, colors, fonts)
   - Adds formulas (SUM for document types)
   - Rich text formatting (bold authors, italic journals)
   - Frozen header rows

**4. Word Generation (~30 seconds)**
   - Filters to Include = 1 articles
   - Formats citations with hyperlinks
   - Bolds Northwestern authors
   - Saves as .docx

**Total Time: ~10-15 minutes per run**

---

## Output Examples

### Excel File

**Filename:** `2025_12 PubMed_Results.xlsx`

**Sheet 1 Preview:**
```
| Include | Article | Review | ... | Authors                    | ArticleTitle           | JournalTitle     | ...
|---------|---------|--------|-----|----------------------------|------------------------|------------------|
|    1    |    1    |    0   | ... | Smith J, Johnson K, Chen L | Machine learning in... | Nature Medicine  | ...
|    1    |    0    |    1   | ... | Williams D, Rodriguez M    | Systematic review of...| JAMA             | ...
|    0    |    0    |    0   | ... | Taylor B, Anderson K       | Letter to the editor...| Science          | ...
```

**Features:**
- Include = 1 rows at top (ready for Word document)
- Bold author names for Northwestern affiliations
- Clickable PubMed links
- Rich text citations

### Word Document

**Filename:** `2025_12 PubMed_Results_Citations.docx`

**Content Preview:**
```
Northwestern University Feinberg School of Medicine
High-Impact Publications - Dec 2025

1. Smith J, Johnson K, Chen L. Machine learning approaches in predicting 
   treatment response. Nature Medicine. Dec 2025; 31(12):2045-2058.

2. Williams D, Rodriguez M. Systematic review of novel therapies. 
   JAMA. Dec 2025; 324(23):2401-2415.
```

**Features:**
- Numbered citations
- Blue, underlined hyperlinks on titles
- Bold Northwestern authors
- Italic journal names
- Arial 12pt throughout

---

## Troubleshooting

### Common Issues

**1. "ModuleNotFoundError: No module named 'Bio'"**

**Solution:**
```bash
pip install biopython pandas requests xlsxwriter python-docx
```

**2. "HTTP Error 429: Too Many Requests"**

**Cause:** PubMed rate limiting

**Solution:** Wait a few minutes and try again. The script includes built-in delays.

**3. "No articles with Include flag found"**

**Possible causes:**
- Wrong date range (no publications in that month)
- No Feinberg authors in high-impact journals that month
- Department name not in keyword list (add to FEINBERG_KEYWORDS)

**Solution:** Check your date range and review the "Feinberg Present" sheet to see if articles exist.

**4. Excel file opens with errors**

**Cause:** File is open in Excel while script is running

**Solution:** Close Excel file and re-run the script.

**5. Authors not appearing bold in Word**

**Cause:** The `AuthorsWithAffiliationNameInitial` column may not contain the expected data

**Solution:** Check Excel file - this column should list Northwestern authors. If empty, the affiliation detection may need adjustment.

### Debug Mode

**Check what's being retrieved:**

Add this after the PubMed search (Section 4):
```python
print(f"First record: {df.iloc[0]['ArticleTitle']}")
print(f"Authors: {df.iloc[0]['Authors']}")
print(f"Affiliations: {df.iloc[0]['AllAffiliations']}")
```

**Check affiliation matching:**

In Section 5, the script prints:
```
Affiliation Verification:
============================================================
Total articles: 150
Articles with Feinberg/Lurie/Shirley: 82
Articles with Northwestern: 145
============================================================
```

If "Feinberg" count seems low, review the keyword list.

---

## Customization

### Adding New Journals

**Edit the journal list** (Section 1, lines 45-100):
```python
JOURNAL_SEARCH_QUERY = '(
    "JAMA"[Journal] OR
    "Nature"[Journal] OR
    "Your New Journal"[Journal] OR
    # ... etc
)'
```

**Important:** Use exact journal names as they appear in PubMed.

### Changing Department Keywords

**Edit FEINBERG_KEYWORDS** (Section 5, lines ~1135-1180):
```python
FEINBERG_KEYWORDS = [
    # Existing keywords...
    
    # Add new department/center:
    'your department name',
    'your center name',
]
```

All matching is **case-insensitive** and uses **substring matching**.

**Example:** 
- Keyword: `'preventive medicine'`
- Matches: "Department of Preventive Medicine", "Div. of Preventive Medicine", "PREVENTIVE MEDICINE"

### Modifying Excel Formatting

**Colors, borders, fonts** are controlled in Section 6.

**Example: Change header color:**
```python
header_format = workbook.add_format({
    'bold': True,
    'align': 'center',
    'valign': 'vcenter',
    'bg_color': '#4472C4',  # Change this color
    'font_color': 'white',
    'border': 1
})
```

---

## Best Practices

### Monthly Workflow
1. ✅ Run on the **first business day** after month-end
2. ✅ Review the "Include = 1" articles before sharing
3. ✅ Check for any missed Feinberg affiliations
4. ✅ Archive previous month's files before generating new ones

### File Management
- Keep Excel files for historical records
- Word documents can be regenerated from Excel if needed
- Store in shared drive for team access

### Quality Checks
- Verify total article count matches expected volume
- Spot-check bold author names for accuracy
- Review document type classifications for correctness
- Check that PubMed links work

---

## Advanced Usage

### Running Programmatically

**From Python:**
```python
import subprocess

# Update dates first, then:
subprocess.run(['python', 'pubmed_highimpact_tracker.py'])
```

**From Command Line with Arguments:**

Modify the script to accept command-line arguments:
```python
import sys

if len(sys.argv) == 5:
    SEARCH_START_DATE = sys.argv[1]
    SEARCH_END_DATE = sys.argv[2]
    TARGET_MONTH = sys.argv[3]
    TARGET_YEAR = sys.argv[4]
```

Then run:
```bash
python pubmed_highimpact_tracker.py 2025/12/01 2025/12/31 Dec 2025
```

### Batch Processing

**Generate multiple months:**
```python
months = [
    ('2025/10/01', '2025/10/31', 'Oct', '2025'),
    ('2025/11/01', '2025/11/30', 'Nov', '2025'),
    ('2025/12/01', '2025/12/31', 'Dec', '2025'),
]

for start, end, month, year in months:
    # Update variables
    SEARCH_START_DATE = start
    SEARCH_END_DATE = end
    TARGET_MONTH = month
    TARGET_YEAR = year
    
    # Run the pipeline
    # ... (rest of script)
```

---

## Version History

### Version 2.0 (January 2026)
- ✅ Added comprehensive Feinberg department matching (70+ keywords)
- ✅ Implemented Word document generation with hyperlinked citations
- ✅ Fixed author bolding in Word documents
- ✅ Added document type classification (70+ types)
- ✅ Improved affiliation detection logic
- ✅ Added PubMed link column to Excel
- ✅ Removed text wrapping from Excel cells
- ✅ Improved NLM citation formatting

### Version 1.0 (Prior)
- ✅ Basic PubMed search and retrieval
- ✅ Excel export with two sheets
- ✅ Author name bolding in Excel
- ✅ Document type classification

---

## Support

### Questions or Issues?

**For technical issues:**
1. Check the Troubleshooting section above
2. Review error messages carefully
3. Ensure all dependencies are installed
4. Check your internet connection (PubMed API access required)

**For adding new departments/centers:**
1. Find exact name as it appears in PubMed affiliations
2. Add to FEINBERG_KEYWORDS list (lowercase)
3. Re-run the script

**For modifying the pipeline:**
1. Test changes in the Jupyter notebook first
2. Document your changes
3. Update this README if adding new features

---

## Credits

**Developed for:**
Northwestern University Feinberg School of Medicine
Galter Health Sciences Library

**Primary maintainer:**
Research Data & Assessment Librarian

**Key technologies:**
- NCBI Entrez API (PubMed data retrieval)
- CrossRef API (DOI lookups)
- Python libraries: biopython, pandas, xlsxwriter, python-docx

---

## License

Internal use only - Northwestern University Feinberg School of Medicine

---

## Appendix: Complete File Structure

```
PubMed_Tracker/
├── README.md                                          # This file
├── pubmed_highimpact_tracker.py                       # Main Python script
├── PubMed High Impact Factor Publications Tracker (main).ipynb  # Jupyter notebook
│
├── Documentation/
│   ├── ROBUST_AFFILIATION_CHECKING_GUIDE.md          # Affiliation detection details
│   ├── WORD_DOCUMENT_EXPORT_GUIDE.md                 # Word generation guide
│   └── BOLD_FINAL_FIX_EXPLAINED.md                   # Author bolding implementation
│
└── output/                                           # Generated files (created automatically)
    ├── 2025_12 PubMed_Results.xlsx                   # Excel report
    └── 2025_12 PubMed_Results_Citations.docx         # Word citations
```

---

**Acknowledgment suggestion for papers:**
> "Analysis pipeline development was assisted by Claude (Sonnet 4.5), an AI assistant created by Anthropic, for code implementation, documentation, and debugging. All research design decisions and result interpretations were made by the research team."

---

## 📄 License

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.
```
MIT License

Copyright (c) 2026 Northwestern University, Galter Health Sciences Library

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```

---

## 👥 Contributing

Contributions are welcome! Please feel free to submit a Pull Request. For major changes:

1. Fork the repository
2. Create your feature branch (`git checkout -b feature/AmazingFeature`)
3. Commit your changes (`git commit -m 'Add some AmazingFeature'`)
4. Push to the branch (`git push origin feature/AmazingFeature`)
5. Open a Pull Request

---
