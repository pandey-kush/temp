# Pro/Con Evaluator - Complete Guide

A single-prompt evaluation tool that assesses how well pros and cons in Mercer research reports adhere to professional standards and the Four Factor Assessment Framework.

---

## Table of Contents

1. [Overview](#overview)
2. [Installation & Setup](#installation--setup)
3. [Usage](#usage)
4. [Complete Flow Diagram](#complete-flow-diagram)
5. [Detailed Process Steps](#detailed-process-steps)
6. [Grading System](#grading-system)
7. [The Evaluation Prompt](#the-evaluation-prompt)
8. [Output Format](#output-format)
9. [Example Output](#example-output)

---

## Overview

The Pro/Con Evaluator analyzes investment research reports (PDF/DOCX) and evaluates each pro and con statement against Mercer's Four Factor Assessment Framework:

| Factor | Description |
|--------|-------------|
| **Factor 1: Idea Generation** | Team, philosophy, process, decision making |
| **Factor 2: Portfolio Construction** | Risk management, portfolio style & exposures |
| **Factor 3: Implementation** | Trading, capacity, turnover, fees |
| **Factor 4: Business Management** | Structure, governance, ESG, remuneration |

---

## Installation & Setup

### Requirements

```bash
pip install PyPDF2 python-docx openai
```

### Environment Variables

Create a `.env` file with:

```env
AZURE_OPENAI_ENDPOINT=https://your-endpoint.openai.azure.com/
AZURE_OPENAI_API_KEY=your_api_key
AZURE_OPENAI_GPT_DEPLOYMENT_NAME=gpt-4o
AZURE_OPENAI_API_VERSION=2025-01-01-preview
```

---

## Usage

### Command Line

```bash
# Basic usage
python procon_evaluator.py <document_path>

# With custom output path
python procon_evaluator.py report.pdf -o output.json

# Examples
python procon_evaluator.py "AB_Research_Report.pdf"
python procon_evaluator.py "report.docx" --output "evaluation_results.json"
```

### Supported File Formats

- `.pdf` - PDF documents
- `.docx` - Microsoft Word documents
- `.txt` - Plain text files
- `.md` - Markdown files

---

## Complete Flow Diagram

```
┌─────────────────────────────────────────────────────────────────────────────┐
│                              INPUT                                          │
│                    Research Report (PDF/DOCX)                               │
└─────────────────────────────────────────────────────────────────────────────┘
                                    │
                                    ▼
┌─────────────────────────────────────────────────────────────────────────────┐
│  STEP 1: DOCUMENT EXTRACTION                                                │
│  ═══════════════════════════                                                │
│                                                                             │
│  ┌─────────────┐    ┌─────────────┐    ┌─────────────┐                     │
│  │    PDF      │    │    DOCX     │    │  TXT/MD     │                     │
│  │  (PyPDF2)   │    │(python-docx)│    │  (native)   │                     │
│  └──────┬──────┘    └──────┬──────┘    └──────┬──────┘                     │
│         │                  │                  │                             │
│         └──────────────────┼──────────────────┘                             │
│                            ▼                                                │
│                     Raw Text Content                                        │
└─────────────────────────────────────────────────────────────────────────────┘
                                    │
                                    ▼
┌─────────────────────────────────────────────────────────────────────────────┐
│  STEP 2: SECTION DETECTION                                                  │
│  ═════════════════════════                                                  │
│                                                                             │
│  Searches for section headers followed by "Key takeaway" or "Pros":        │
│                                                                             │
│  ┌─────────────────────┐  ┌─────────────────────┐                          │
│  │   IDEA GENERATION   │  │ PORTFOLIO CONSTRUCT │                          │
│  │   Position: 9492    │  │   Position: 10785   │                          │
│  └─────────────────────┘  └─────────────────────┘                          │
│  ┌─────────────────────┐  ┌─────────────────────┐                          │
│  │   IMPLEMENTATION    │  │ BUSINESS MANAGEMENT │                          │
│  │   Position: 12367   │  │   Position: 13978   │                          │
│  └─────────────────────┘  └─────────────────────┘                          │
│                                                                             │
│  Note: Table of contents entries are filtered out by checking              │
│        for "Key takeaway" or "Pros" within 1500 characters                 │
└─────────────────────────────────────────────────────────────────────────────┘
                                    │
                                    ▼
┌─────────────────────────────────────────────────────────────────────────────┐
│  STEP 3: PRO/CON EXTRACTION                                                 │
│  ══════════════════════════                                                 │
│                                                                             │
│  For each section, find "Pros" and "Cons" headers:                         │
│                                                                             │
│  Section Content:                                                           │
│  ┌─────────────────────────────────────────────────────────────┐           │
│  │  IDEA GENERATION                                            │           │
│  │  Key takeaway: The focused team...                          │           │
│  │                                                             │           │
│  │  Pros ◄─── Header detected                                  │           │
│  │  • The team is experienced and collegiate...                │           │
│  │  • They are led by an enthusiastic investor...              │           │
│  │  • The strategy follows a clear philosophy...               │           │
│  │                                                             │           │
│  │  Cons ◄─── Header detected                                  │           │
│  │  • Although we believe the regional teams...                │           │
│  │  • Are the resources in Europe too light?                   │           │
│  └─────────────────────────────────────────────────────────────┘           │
│                                                                             │
│  Extraction handles:                                                        │
│  • Bullet points (•, -, *)                                                 │
│  • Multi-line statements (PDF line breaks)                                 │
│  • Joined text (e.g., "criteria.Cons" → "criteria.\nCons")                │
└─────────────────────────────────────────────────────────────────────────────┘
                                    │
                                    ▼
┌─────────────────────────────────────────────────────────────────────────────┐
│  STEP 4: LLM EVALUATION (Single Prompt per Point)                          │
│  ════════════════════════════════════════════════                          │
│                                                                             │
│  For EACH pro/con statement:                                               │
│                                                                             │
│  ┌─────────────────────────────────────────────────────────────┐           │
│  │                    EVALUATION PROMPT                        │           │
│  │                                                             │           │
│  │  Context:                                                   │           │
│  │  • Point type (pro/con)                                     │           │
│  │  • Section name                                             │           │
│  │  • The statement text                                       │           │
│  │                                                             │           │
│  │  Guidelines:                                                │           │
│  │  • Full Mercer Four Factor Framework                        │           │
│  │                                                             │           │
│  │  Task:                                                      │           │
│  │  • Assign grade (HIGH/MEDIUM/LOW)                           │           │
│  │  • Provide reasoning                                        │           │
│  └─────────────────────────────────────────────────────────────┘           │
│                            │                                               │
│                            ▼                                               │
│                    ┌───────────────┐                                       │
│                    │   GPT-4o      │                                       │
│                    │   Response    │                                       │
│                    └───────┬───────┘                                       │
│                            │                                               │
│                            ▼                                               │
│                    ┌───────────────────────────────────┐                   │
│                    │ {                                 │                   │
│                    │   "grade": "HIGH",                │                   │
│                    │   "reasoning": "The statement..." │                   │
│                    │ }                                 │                   │
│                    └───────────────────────────────────┘                   │
└─────────────────────────────────────────────────────────────────────────────┘
                                    │
                                    ▼
┌─────────────────────────────────────────────────────────────────────────────┐
│  STEP 5: AGGREGATION & SCORING                                             │
│  ═════════════════════════════                                             │
│                                                                             │
│  Section Grade Calculation:                                                │
│  ┌─────────────────────────────────────────────────────────────┐           │
│  │  If HIGH count >= 60% of total → Section Grade = HIGH       │           │
│  │  If HIGH count >= 30% of total → Section Grade = MEDIUM     │           │
│  │  If LOW count >= 50% of total  → Section Grade = LOW        │           │
│  │  Otherwise                     → Section Grade = MEDIUM     │           │
│  └─────────────────────────────────────────────────────────────┘           │
│                                                                             │
│  Overall Grade Calculation:                                                │
│  ┌─────────────────────────────────────────────────────────────┐           │
│  │  If HIGH count >= 60% of all   → Overall Grade = HIGH       │           │
│  │  If LOW count >= 50% of all    → Overall Grade = LOW        │           │
│  │  Otherwise                     → Overall Grade = MEDIUM     │           │
│  └─────────────────────────────────────────────────────────────┘           │
└─────────────────────────────────────────────────────────────────────────────┘
                                    │
                                    ▼
┌─────────────────────────────────────────────────────────────────────────────┐
│  STEP 6: OUTPUT GENERATION                                                 │
│  ═════════════════════════                                                 │
│                                                                             │
│  ┌─────────────────────┐         ┌─────────────────────┐                   │
│  │   Console Output    │         │    JSON Report      │                   │
│  │   (Formatted)       │         │   (Structured)      │                   │
│  └─────────────────────┘         └─────────────────────┘                   │
│                                                                             │
└─────────────────────────────────────────────────────────────────────────────┘
```

---

## Detailed Process Steps

### Step 1: Document Extraction

```python
class DocumentProcessor:
    def extract_text(self, file_path):
        # Detects file type and extracts text
        # PDF: Uses PyPDF2
        # DOCX: Uses python-docx
        # TXT/MD: Direct read
```

### Step 2: Section Detection

The extractor searches for actual section headers (not table of contents):

```python
SECTION_MARKERS = [
    (r'IDEA\s*GENERATION', 'idea_generation'),
    (r'PORTFOLIO\s*CONSTRUCTION', 'portfolio_construction'),
    (r'IMPLEMENTATION', 'implementation'),
    (r'BUSINESS\s*MANAGEMENT', 'business_management'),
]

# Validates by checking for "Key takeaway" or "Pros" nearby
```

### Step 3: Pro/Con Extraction

```python
# Finds Pros/Cons headers within each section
# Extracts bullet points between headers
# Handles multi-line text and PDF artifacts
```

### Step 4: LLM Evaluation

Each statement is sent to GPT-4o with:
- The statement text
- Section context
- Full Mercer guidelines
- Grading criteria

### Step 5: Grade Calculation

```python
def get_grade(score):
    if score >= 70: return "HIGH"
    elif score >= 40: return "MEDIUM"
    else: return "LOW"
```

---

## Grading System

### Grade Definitions

| Grade | Score Range | Criteria |
|-------|-------------|----------|
| 🟢 **HIGH** | 70-100 | Specific, evidence-based, addresses Mercer criteria with clear observations |
| 🟡 **MEDIUM** | 40-69 | Relevant and professional but could be more specific or detailed |
| 🔴 **LOW** | 0-39 | Vague, generic, incomplete, or lacks professional substance |

### HIGH Grade Criteria

A statement qualifies for HIGH if it has one or more of:

- ✅ Mentions specific people, roles, or team structure
- ✅ References processes, methodologies, or frameworks
- ✅ Provides clear observations based on due diligence
- ✅ Identifies specific strengths, risks, or characteristics
- ✅ Uses professional investment language appropriately
- ✅ Communicates actionable insights for investors

**Note:** Exact metrics or numbers are NOT required for HIGH grade.

### LOW Grade Criteria

A statement gets LOW only if:

- ❌ Is vague, generic, or incomplete
- ❌ Does not clearly relate to Mercer criteria
- ❌ Lacks professional quality or analytical substance
- ❌ Is too short or fragmented to convey meaning

---

## The Evaluation Prompt

The single prompt used for each evaluation:

```
You are an expert Mercer investment strategist conducting Investment Due Diligence (IDD).

## CONTEXT
Evaluating a {pro/con} statement from the "{section}" section.

## THE STATEMENT
"{point_text}"

## MERCER'S FOUR FACTOR ASSESSMENT FRAMEWORK
[Full guidelines included]

## EVALUATION CRITERIA
1. Relevance to Mercer Framework
2. Clarity & Substance  
3. Professional Quality

## GRADE LEVELS
- HIGH: Effectively addresses criteria with specific observations
- MEDIUM: Relevant but could be more detailed
- LOW: Vague, incomplete, or unprofessional

## RESPONSE FORMAT
{
    "grade": "<HIGH or MEDIUM or LOW>",
    "reasoning": "<explanation>"
}
```

---

## Output Format

### JSON Structure

```json
{
  "document_name": "AB_Research_Report.pdf",
  "evaluation_date": "2025-12-11T18:03:39",
  "overall_grade": "MEDIUM",
  "sections": {
    "idea_generation": {
      "section_grade": "MEDIUM",
      "pros": [
        {
          "point_text": "The team is experienced and collegiate...",
          "grade": "MEDIUM",
          "reasoning": "The statement addresses team dynamics..."
        },
        {
          "point_text": "The valuation discipline ensures...",
          "grade": "HIGH",
          "reasoning": "Effectively addresses Mercer criteria..."
        }
      ],
      "cons": [
        {
          "point_text": "Are the resources in Europe too light?",
          "grade": "LOW",
          "reasoning": "The statement is vague and incomplete..."
        }
      ]
    },
    "portfolio_construction": {...},
    "implementation": {...},
    "business_management": {...}
  }
}
```

### Console Output

```
================================================================================
🔍 MERCER RESEARCH REPORT EVALUATION
================================================================================

📄 Document: AB_Research_Report.pdf
📅 Date: 2025-12-11T18:03:39
🎯 Overall Grade: MEDIUM
📊 Total Evaluations: 32

📊 Grade Scale: HIGH (70-100) | MEDIUM (40-69) | LOW (0-39)

────────────────────────────────────────────────────────────────────────────────
📋 IDEA GENERATION
   Section Grade: MEDIUM
────────────────────────────────────────────────────────────────────────────────

  ✅ PROS (1/6 HIGH)
  ------------------------------------------------------------

  1. 🟡 Grade: MEDIUM
     Statement: The team is experienced and collegiate...
     Reasoning: The statement addresses team dynamics but could be more specific...

  2. 🟢 Grade: HIGH
     Statement: The valuation discipline ensures...
     Reasoning: Effectively addresses Mercer criteria with clear observations...

================================================================================
📊 SUMMARY
================================================================================
Document: AB_Research_Report.pdf
Overall Grade: MEDIUM
Grade Distribution: 4 HIGH, 27 MEDIUM, 1 LOW

Section Grades:
  - Idea Generation: MEDIUM
  - Portfolio Construction: MEDIUM
  - Implementation: MEDIUM
  - Business Management: MEDIUM
================================================================================
```

---

## Example Output

### Sample Evaluation Results

| Section | Pros HIGH | Cons HIGH | Section Grade |
|---------|-----------|-----------|---------------|
| Idea Generation | 1/6 | 0/2 | MEDIUM |
| Portfolio Construction | 0/4 | 0/2 | MEDIUM |
| Implementation | 0/4 | 0/3 | MEDIUM |
| Business Management | 3/5 | 0/6 | MEDIUM |

**Overall: MEDIUM** (4 HIGH, 27 MEDIUM, 1 LOW)

### Example HIGH-Graded Statement

> **Statement:** "The valuation discipline ensures the portfolio holds the best opportunities within the subset of companies already meeting their sustainable earnings growth criteria."
>
> **Grade:** HIGH
>
> **Reasoning:** The statement effectively addresses Mercer criteria by referencing a coherent valuation discipline, which is a key aspect of the 'Idea Generation' process. It provides a clear observation about how portfolio holdings are selected.

### Example LOW-Graded Statement

> **Statement:** "Are the resources in Europe too light?"
>
> **Grade:** LOW
>
> **Reasoning:** The statement is vague and lacks specificity, providing no clear observation or analysis. It does not directly address any aspect of the Mercer Four Factor Assessment Framework.

---

## File Structure

```
streamlit-linguistic-analysis/
├── procon_evaluator.py          # Main evaluator script
├── PROCON_EVALUATOR_GUIDE.md    # This documentation
├── .env                         # Azure OpenAI credentials
└── output/
    └── *_evaluation.json        # Generated reports
```

---

## Troubleshooting

### Unicode/Emoji Issues on Windows

```powershell
$env:PYTHONIOENCODING="utf-8"
python procon_evaluator.py report.pdf
```

### No HIGH Grades

If all statements receive MEDIUM/LOW, the prompt may be too strict. The current version is calibrated to give HIGH grades to well-written professional statements that demonstrate analytical insight, even without exact metrics.

### Missing Sections

Ensure the PDF contains the standard Mercer section headers:
- IDEA GENERATION
- PORTFOLIO CONSTRUCTION
- IMPLEMENTATION
- BUSINESS MANAGEMENT

---

## Version History

| Version | Date | Changes |
|---------|------|---------|
| 1.0 | 2025-12-11 | Initial release with single-prompt evaluation |
| 1.1 | 2025-12-11 | Simplified output to point_text, grade, reasoning |
| 1.2 | 2025-12-11 | Balanced grading criteria for realistic HIGH distribution |

