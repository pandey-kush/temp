"""
Pro/Con Evaluator for Mercer Research Reports

A streamlined evaluator that uses a single, comprehensive prompt to assess 
how well each pro/con in a research report adheres to Mercer's Four Factor 
Assessment Guidelines.

Usage:
    python procon_evaluator.py <document_path>
    python procon_evaluator.py AB_165396_270770_Concentrated_Growth_Equity_Update.pdf

Output:
    - Console output with confidence scores for each pro/con
    - JSON report saved to <document>_evaluation.json
"""

import os
import sys
import re
import json
import logging
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple
from datetime import datetime

# Document processing imports
try:
    import PyPDF2
    PDF_AVAILABLE = True
except ImportError:
    PDF_AVAILABLE = False
    print("⚠️ PyPDF2 not installed. Install with: pip install PyPDF2")

try:
    from docx import Document
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False
    print("⚠️ python-docx not installed. Install with: pip install python-docx")

try:
    from openai import AzureOpenAI
    OPENAI_AVAILABLE = True
except ImportError:
    OPENAI_AVAILABLE = False
    print("❌ openai package not installed. Install with: pip install openai")
    sys.exit(1)

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler('procon_evaluator.log', encoding='utf-8')
    ]
)
logger = logging.getLogger(__name__)


# ============================================================================
# MERCER GUIDELINES REFERENCE (Comprehensive)
# ============================================================================

MERCER_GUIDELINES = """
## Mercer Four Factor Assessment Framework

### FACTOR 1: IDEA GENERATION (Philosophy & Process)
Assess the quality of the investment team, their philosophy, and how they generate and research ideas.

**Team & Resources:**
- Skills: Team should be skilled, experienced, and appropriately sized
- Leadership & Stability: Clear leadership without excessive key-person risk
- Dynamics: Successful long-term working relationships and shared vision
- Diversity: Diversity within team with clear recruitment process
- Incentives: Remuneration aligned with client interests
- Distractions: No significant non-investment distractions

**Philosophy:**
- Inefficiencies: Clear understanding of market inefficiencies being exploited
- Validity: Academic/empirical support for investment philosophy
- Buy-in: Universal team commitment to the philosophy
- Differentiation: Attributes positioning strategy to outperform systematic alternatives

**Process:**
- Screening: Effective initial screening process for universe narrowing
- Idea Sourcing: Clear top-down or bottom-up idea generation approach
- Research Depth: Robust, consistent, well-documented company research
- Valuation: Coherent, consistently applied valuation framework
- Evolution: Evidence of learning from mistakes and process improvement

**Decision Making:**
- Structure: Clear decision-making process (PM led, committee, vote)
- Challenge: Effective challenge mechanism exists
- Biases: Awareness of behavioral biases
- Sell Discipline: Clear, adhered-to sell discipline
- Competitive Advantage: Proprietary models, non-traditional data, or superior access

### FACTOR 2: PORTFOLIO CONSTRUCTION
Assess how the manager defines and manages risk and constructs the portfolio.

**Risk Management:**
- Approach: Clear risk thinking (relative or absolute)
- Targeted Risks: Appropriate risk targeting with expected rewards
- Oversight: Separate risk function and/or CIO oversight
- Blind Spots: Awareness of unintended risks
- Learnings: Risk management evolution over time

**Portfolio Style & Exposures:**
- Characteristics: Portfolio reflects expected characteristics
- Position Sizing: Sizes reflect risk/reward trade-off
- Diversification: Appropriate diversification consideration
- Guidelines: Risk guidelines reflect mandate objectives
- Performance Targets: Clear targets, tracking error, stock count, turnover

### FACTOR 3: IMPLEMENTATION
Assess the ability to implement ideas efficiently and manage costs.

**Trading & Execution:**
- Process: Clear trading process and execution methodology
- Costs: Measurement of dealing costs (implicit and explicit)
- Resources: Sufficient dealing resources
- Channels: Appropriate dealing channels
- Currency: Clear currency management approach

**Capacity Management:**
- AUM Impact: Assessment of AUM impact on implementation
- Metrics: Clear capacity assessment metrics

**Turnover & Fees:**
- Consistency: Turnover consistent with investment horizon
- Value Add: Turnover value measurement
- Fee Reasonableness: Fees reasonable for strategy objectives
- Fee Alignment: Alignment with "fair and aligned" principles

### FACTOR 4: BUSINESS MANAGEMENT
Assess the stability and structure of the business organization.

**Structure & Governance:**
- Ownership: Clear ownership and organizational structure
- Changes: Recent AUM and organizational changes documented
- ESG Integration: ESG factors incorporated into mainstream process
- Remuneration: Team remuneration aligned with key factors
- Stability: Leadership and organizational stability
"""


# ============================================================================
# EVALUATION PROMPT (Single, Comprehensive)
# ============================================================================

EVALUATION_PROMPT = """You are an expert Mercer investment strategist conducting Investment Due Diligence (IDD). 
Your task is to evaluate a specific statement from a research report and determine how well it adheres to Mercer's professional standards.

## CONTEXT
You are evaluating a {point_type} statement from the "{section}" section of an investment strategy research report.

## THE STATEMENT TO EVALUATE
"{point_text}"

## MERCER'S FOUR FACTOR ASSESSMENT FRAMEWORK
{guidelines}

## EVALUATION CRITERIA

Evaluate how well this statement serves its purpose in a professional research report:

1. **Relevance to Mercer Framework**
   - Does it address relevant aspects of the Four Factor Assessment?
   - Is it appropriate for the section it appears in?

2. **Clarity & Substance**
   - Does it communicate a clear point or observation?
   - Does it provide useful information for investment decision-making?

3. **Professional Quality**
   - Is it written in appropriate investment terminology?
   - Does it reflect analytical thinking and due diligence?

## YOUR TASK

Assign a grade based on the following criteria:

**GRADE LEVELS:**

- **HIGH**: The statement effectively addresses Mercer criteria with one or more of:
  • Mentions specific people, roles, or team structure
  • References processes, methodologies, or frameworks
  • Provides clear observations based on due diligence
  • Identifies specific strengths, risks, or characteristics
  • Uses professional investment language appropriately
  • Communicates actionable insights for investors
  
  *Note: A statement does NOT need exact metrics or numbers to be HIGH grade. Clear, professional observations that demonstrate analytical insight qualify as HIGH.*

- **MEDIUM**: The statement is relevant and professional but:
  • Could be more specific or detailed
  • Makes general observations without clear supporting rationale
  • Addresses relevant topics but lacks depth
  • Is acceptable but would benefit from enhancement

- **LOW**: The statement has significant issues:
  • Is vague, generic, or incomplete
  • Does not clearly relate to Mercer criteria
  • Lacks professional quality or analytical substance
  • Is too short or fragmented to convey meaning

## IMPORTANT GRADING GUIDANCE

- Be BALANCED in your assessment - most well-written professional statements should receive HIGH or MEDIUM
- Statements that name specific people, describe processes, or provide clear professional observations deserve HIGH
- Only assign LOW to statements that are genuinely incomplete, vague, or unprofessional
- Consider the context: research reports often use qualitative language that is still valuable

## RESPONSE FORMAT (JSON)

{{
    "grade": "<HIGH or MEDIUM or LOW>",
    "reasoning": "<2-3 sentences explaining the grade - highlight what the statement does well and any limitations>"
}}

Respond ONLY with valid JSON."""


# ============================================================================
# DATA CLASSES
# ============================================================================

def get_grade(score: float) -> str:
    """Convert numeric score to grade level"""
    if score >= 70:
        return "HIGH"
    elif score >= 40:
        return "MEDIUM"
    else:
        return "LOW"


@dataclass
class EvaluationResult:
    """Result of evaluating a single pro or con"""
    point_text: str
    point_type: str  # "pro" or "con"
    section: str
    grade: str  # HIGH, MEDIUM, LOW
    reasoning: str

@dataclass
class SectionEvaluation:
    """Evaluation for a single section"""
    section_name: str
    pros_results: List[EvaluationResult] = field(default_factory=list)
    cons_results: List[EvaluationResult] = field(default_factory=list)
    overall_section_grade: str = "MEDIUM"

@dataclass
class FullEvaluation:
    """Complete evaluation of all sections"""
    document_name: str
    evaluation_date: str
    sections: Dict[str, SectionEvaluation] = field(default_factory=dict)
    overall_grade: str = "MEDIUM"
    summary: str = ""
    total_llm_calls: int = 0


# ============================================================================
# DOCUMENT PROCESSOR
# ============================================================================

class DocumentProcessor:
    """Handles text extraction from PDF and DOCX files"""
    
    def extract_text(self, file_path: str) -> Optional[str]:
        if not os.path.exists(file_path):
            logger.error(f"File not found: {file_path}")
            return None
        
        ext = os.path.splitext(file_path.lower())[1]
        
        try:
            if ext == '.pdf':
                return self._extract_from_pdf(file_path)
            elif ext == '.docx':
                return self._extract_from_docx(file_path)
            elif ext in ['.txt', '.md']:
                with open(file_path, 'r', encoding='utf-8') as f:
                    return f.read()
            else:
                logger.error(f"Unsupported format: {ext}")
                return None
        except Exception as e:
            logger.error(f"Error extracting text: {e}")
            return None
    
    def _extract_from_pdf(self, file_path: str) -> str:
        if not PDF_AVAILABLE:
            raise ImportError("PyPDF2 required")
        
        text_parts = []
        with open(file_path, 'rb') as file:
            reader = PyPDF2.PdfReader(file)
            for page in reader.pages:
                text = page.extract_text()
                if text:
                    text_parts.append(text)
        return '\n\n'.join(text_parts)
    
    def _extract_from_docx(self, file_path: str) -> str:
        if not DOCX_AVAILABLE:
            raise ImportError("python-docx required")
        
        doc = Document(file_path)
        return '\n\n'.join(p.text for p in doc.paragraphs if p.text.strip())


# ============================================================================
# PRO/CON EXTRACTOR
# ============================================================================

class ProConExtractor:
    """Extracts pros and cons from Mercer research reports"""
    
    SECTION_MARKERS = [
        (r'IDEA\s*GENERATION', 'idea_generation'),
        (r'PORTFOLIO\s*CONSTRUCTION', 'portfolio_construction'),
        (r'IMPLEMENTATION', 'implementation'),
        (r'BUSINESS\s*MANAGEMENT', 'business_management'),
    ]
    
    def extract(self, text: str) -> Dict[str, Dict[str, List[str]]]:
        """Extract pros and cons organized by section"""
        # Normalize text
        text = self._normalize_text(text)
        
        results = {
            "idea_generation": {"pros": [], "cons": []},
            "portfolio_construction": {"pros": [], "cons": []},
            "implementation": {"pros": [], "cons": []},
            "business_management": {"pros": [], "cons": []},
        }
        
        # Find section positions
        section_positions = []
        for pattern, section_name in self.SECTION_MARKERS:
            matches = list(re.finditer(pattern, text, re.IGNORECASE))
            for m in matches:
                following = text[m.start():m.start() + 1500]
                if re.search(r'Key\s*takeaway|Pros\s*\n', following, re.IGNORECASE):
                    section_positions.append((m.start(), section_name))
                    break
        
        section_positions.sort(key=lambda x: x[0])
        section_positions.append((len(text), 'end'))
        
        # Extract from each section
        for i in range(len(section_positions) - 1):
            pos, section_name = section_positions[i]
            next_pos, _ = section_positions[i + 1]
            
            if section_name == 'end':
                continue
            
            section_content = text[pos:next_pos]
            pros, cons = self._extract_section_pros_cons(section_content)
            results[section_name]["pros"] = pros
            results[section_name]["cons"] = cons
        
        return results
    
    def _normalize_text(self, text: str) -> str:
        text = re.sub(r'[●○■□▪▫–—►▸▹‣⁃]', '•', text)
        text = re.sub(r'(\w)Cons\s*\n', r'\1.\nCons\n', text)
        text = re.sub(r'\.Cons', '.\nCons', text)
        lines = [re.sub(r'[ \t]+', ' ', line).strip() for line in text.split('\n')]
        return '\n'.join(lines)
    
    def _extract_section_pros_cons(self, section_text: str) -> Tuple[List[str], List[str]]:
        pros, cons = [], []
        
        # Find marker positions
        pros_matches = list(re.finditer(r'\n\s*Pros\s*\n', section_text, re.IGNORECASE))
        cons_matches = list(re.finditer(r'(?:\.|\n\s*)Cons\s*\n', section_text, re.IGNORECASE))
        
        all_markers = [(m.start(), 'pros', m.end()) for m in pros_matches]
        all_markers += [(m.start(), 'cons', m.end()) for m in cons_matches]
        all_markers.sort(key=lambda x: x[0])
        all_markers.append((len(section_text), 'end', len(section_text)))
        
        for i in range(len(all_markers) - 1):
            pos, marker_type, content_start = all_markers[i]
            next_pos, _, _ = all_markers[i + 1]
            
            if marker_type in ('pros', 'cons'):
                content = section_text[content_start:next_pos]
                
                # Stop at section markers
                for stop in ['RESEARCH REPORT', 'MERCER', 'Key takeaway', 'ASSESSMENT']:
                    idx = content.upper().find(stop)
                    if idx != -1:
                        content = content[:idx]
                
                points = self._extract_bullets(content)
                if marker_type == 'pros':
                    pros.extend(points)
                else:
                    cons.extend(points)
        
        return pros, cons
    
    def _extract_bullets(self, text: str) -> List[str]:
        points = []
        current = ""
        
        for line in text.split('\n'):
            line = line.strip()
            if not line or line.isupper() and len(line) < 40:
                if current:
                    points.append(current.strip())
                    current = ""
                continue
            
            if re.match(r'^[•\-\*]\s*', line):
                if current:
                    points.append(current.strip())
                current = re.sub(r'^[•\-\*]\s*', '', line)
            elif current:
                current += " " + line
        
        if current:
            points.append(current.strip())
        
        # Clean and filter
        cleaned = []
        for p in points:
            p = re.sub(r'\s+', ' ', p).strip()
            if len(p) > 20 and not p.startswith('RESEARCH') and not p.startswith('©'):
                cleaned.append(p)
        
        return cleaned


# ============================================================================
# EVALUATOR
# ============================================================================

class ProConEvaluator:
    """Single-prompt evaluator for research report pros/cons"""
    
    def __init__(self):
        self.endpoint = os.getenv('AZURE_OPENAI_ENDPOINT', 'https://genai-coe-llm.openai.azure.com/')
        self.api_key = os.getenv('AZURE_OPENAI_API_KEY', '')
        self.deployment = os.getenv('AZURE_OPENAI_GPT_DEPLOYMENT_NAME', 'gpt-4o')
        self.api_version = os.getenv('AZURE_OPENAI_API_VERSION', '2025-01-01-preview')
        
        if not self.api_key:
            self._load_env_file()
        
        if not self.api_key:
            raise ValueError("Azure OpenAI API key not found")
        
        self.client = AzureOpenAI(
            azure_endpoint=self.endpoint,
            api_key=self.api_key,
            api_version=self.api_version
        )
        
        self.doc_processor = DocumentProcessor()
        self.extractor = ProConExtractor()
        self.total_calls = 0
        
        logger.info(f"Evaluator initialized with deployment: {self.deployment}")
    
    def _load_env_file(self):
        for env_path in ['.env', 'backend/.env', '../.env']:
            if os.path.exists(env_path):
                try:
                    with open(env_path, 'r') as f:
                        for line in f:
                            line = line.strip()
                            if line and not line.startswith('#') and '=' in line:
                                key, value = line.split('=', 1)
                                value = value.strip().strip('"').strip("'")
                                if key.strip() == 'AZURE_OPENAI_API_KEY':
                                    self.api_key = value
                                elif key.strip() == 'AZURE_OPENAI_ENDPOINT':
                                    self.endpoint = value
                                elif key.strip() == 'AZURE_OPENAI_GPT_DEPLOYMENT_NAME':
                                    self.deployment = value
                    logger.info(f"Loaded environment from {env_path}")
                    break
                except Exception as e:
                    logger.warning(f"Could not load {env_path}: {e}")
    
    def evaluate_document(self, file_path: str) -> FullEvaluation:
        """Evaluate all pros/cons in a document"""
        logger.info(f"🔍 Evaluating document: {file_path}")
        
        # Extract text
        text = self.doc_processor.extract_text(file_path)
        if not text:
            raise ValueError(f"Could not extract text from {file_path}")
        
        logger.info(f"📄 Extracted {len(text)} characters")
        
        # Extract pros/cons
        extracted = self.extractor.extract(text)
        total_pros = sum(len(s["pros"]) for s in extracted.values())
        total_cons = sum(len(s["cons"]) for s in extracted.values())
        logger.info(f"📊 Found {total_pros} pros and {total_cons} cons")
        
        # Initialize evaluation
        evaluation = FullEvaluation(
            document_name=os.path.basename(file_path),
            evaluation_date=datetime.now().isoformat(),
        )
        
        # Evaluate each section
        for section_name, section_data in extracted.items():
            section_eval = self._evaluate_section(
                section_name,
                section_data["pros"],
                section_data["cons"]
            )
            evaluation.sections[section_name] = section_eval
        
        # Calculate overall scores
        self._calculate_scores(evaluation)
        evaluation.total_llm_calls = self.total_calls
        
        # Generate summary
        evaluation.summary = self._generate_summary(evaluation)
        
        logger.info(f"📈 Total LLM calls: {self.total_calls}")
        
        return evaluation
    
    def _evaluate_section(self, section_name: str, pros: List[str], cons: List[str]) -> SectionEvaluation:
        """Evaluate a single section"""
        logger.info(f"  📋 Evaluating: {section_name.replace('_', ' ').title()}")
        
        section_eval = SectionEvaluation(section_name=section_name)
        
        for i, pro in enumerate(pros):
            logger.info(f"    ✅ Pro {i+1}/{len(pros)}")
            result = self._evaluate_point(pro, "pro", section_name)
            section_eval.pros_results.append(result)
        
        for i, con in enumerate(cons):
            logger.info(f"    ⚠️ Con {i+1}/{len(cons)}")
            result = self._evaluate_point(con, "con", section_name)
            section_eval.cons_results.append(result)
        
        # Calculate grade distribution
        all_results = section_eval.pros_results + section_eval.cons_results
        if all_results:
            high_count = sum(1 for r in all_results if r.grade == "HIGH")
            total = len(all_results)
            
            # Determine section grade based on distribution
            if high_count >= total * 0.6:
                section_eval.overall_section_grade = "HIGH"
            elif high_count >= total * 0.3:
                section_eval.overall_section_grade = "MEDIUM"
            else:
                low_count = sum(1 for r in all_results if r.grade == "LOW")
                if low_count >= total * 0.5:
                    section_eval.overall_section_grade = "LOW"
                else:
                    section_eval.overall_section_grade = "MEDIUM"
        
        return section_eval
    
    def _evaluate_point(self, point_text: str, point_type: str, section: str) -> EvaluationResult:
        """Evaluate a single pro or con using the comprehensive prompt"""
        
        prompt = EVALUATION_PROMPT.format(
            point_type=point_type,
            section=section.replace('_', ' ').title(),
            point_text=point_text,
            guidelines=MERCER_GUIDELINES
        )
        
        try:
            response = self.client.chat.completions.create(
                model=self.deployment,
                messages=[
                    {
                        "role": "system",
                        "content": "You are an expert Mercer investment strategist conducting rigorous due diligence evaluation. Respond only with valid JSON."
                    },
                    {"role": "user", "content": prompt}
                ],
                temperature=0.2,
                max_tokens=1500
            )
            self.total_calls += 1
            
            response_text = response.choices[0].message.content.strip()
            
            # Clean JSON
            if response_text.startswith('```json'):
                response_text = response_text[7:]
            if response_text.startswith('```'):
                response_text = response_text[3:]
            if response_text.endswith('```'):
                response_text = response_text[:-3]
            
            result = json.loads(response_text.strip())
            
            grade = result.get("grade", "MEDIUM")
            reasoning = result.get("reasoning", "")
            
            return EvaluationResult(
                point_text=point_text,
                point_type=point_type,
                section=section,
                grade=grade,
                reasoning=reasoning
            )
            
        except Exception as e:
            logger.error(f"Evaluation error: {e}")
            return EvaluationResult(
                point_text=point_text,
                point_type=point_type,
                section=section,
                grade="LOW",
                reasoning=f"Could not evaluate due to error: {e}"
            )
    
    def _calculate_scores(self, evaluation: FullEvaluation):
        """Calculate overall grade based on distribution"""
        all_results = []
        for section in evaluation.sections.values():
            all_results.extend(section.pros_results + section.cons_results)
        
        if all_results:
            high_count = sum(1 for r in all_results if r.grade == "HIGH")
            low_count = sum(1 for r in all_results if r.grade == "LOW")
            total = len(all_results)
            
            if high_count >= total * 0.6:
                evaluation.overall_grade = "HIGH"
            elif low_count >= total * 0.5:
                evaluation.overall_grade = "LOW"
            else:
                evaluation.overall_grade = "MEDIUM"
    
    def _generate_summary(self, evaluation: FullEvaluation) -> str:
        """Generate summary"""
        all_results = []
        for section in evaluation.sections.values():
            all_results.extend(section.pros_results + section.cons_results)
        
        high_count = sum(1 for r in all_results if r.grade == "HIGH")
        medium_count = sum(1 for r in all_results if r.grade == "MEDIUM")
        low_count = sum(1 for r in all_results if r.grade == "LOW")
        
        summary_parts = [
            f"Document: {evaluation.document_name}",
            f"Overall Grade: {evaluation.overall_grade}",
            f"Grade Distribution: {high_count} HIGH, {medium_count} MEDIUM, {low_count} LOW",
            "",
            "Section Grades:"
        ]
        
        for name, section in evaluation.sections.items():
            if section.pros_results or section.cons_results:
                pros_high = sum(1 for r in section.pros_results if r.grade == "HIGH")
                cons_high = sum(1 for r in section.cons_results if r.grade == "HIGH")
                summary_parts.append(
                    f"  - {name.replace('_', ' ').title()}: {section.overall_section_grade}"
                )
        
        return "\n".join(summary_parts)


# ============================================================================
# OUTPUT
# ============================================================================

def print_results(evaluation: FullEvaluation):
    """Print formatted results"""
    
    print("\n" + "=" * 80)
    print("🔍 MERCER RESEARCH REPORT EVALUATION")
    print("=" * 80)
    
    print(f"\n📄 Document: {evaluation.document_name}")
    print(f"📅 Date: {evaluation.evaluation_date}")
    print(f"🎯 Overall Grade: {evaluation.overall_grade}")
    print(f"📊 Total Evaluations: {evaluation.total_llm_calls}")
    
    # Grade legend
    print(f"\n📊 Grade Scale: HIGH (70-100) | MEDIUM (40-69) | LOW (0-39)")
    
    for section_name, section in evaluation.sections.items():
        if not section.pros_results and not section.cons_results:
            continue
        
        print(f"\n{'─' * 80}")
        print(f"📋 {section_name.replace('_', ' ').upper()}")
        print(f"   Section Grade: {section.overall_section_grade}")
        print(f"{'─' * 80}")
        
        if section.pros_results:
            high_count = sum(1 for r in section.pros_results if r.grade == "HIGH")
            print(f"\n  ✅ PROS ({high_count}/{len(section.pros_results)} HIGH)")
            print("  " + "-" * 60)
            
            for i, result in enumerate(section.pros_results, 1):
                emoji = "🟢" if result.grade == "HIGH" else "🟡" if result.grade == "MEDIUM" else "🔴"
                print(f"\n  {i}. {emoji} Grade: {result.grade}")
                print(f"     Statement: {result.point_text[:90]}{'...' if len(result.point_text) > 90 else ''}")
                print(f"     Reasoning: {result.reasoning[:150]}{'...' if len(result.reasoning) > 150 else ''}")
        
        if section.cons_results:
            high_count = sum(1 for r in section.cons_results if r.grade == "HIGH")
            print(f"\n  ⚠️ CONS ({high_count}/{len(section.cons_results)} HIGH)")
            print("  " + "-" * 60)
            
            for i, result in enumerate(section.cons_results, 1):
                emoji = "🟢" if result.grade == "HIGH" else "🟡" if result.grade == "MEDIUM" else "🔴"
                print(f"\n  {i}. {emoji} Grade: {result.grade}")
                print(f"     Statement: {result.point_text[:90]}{'...' if len(result.point_text) > 90 else ''}")
                print(f"     Reasoning: {result.reasoning[:150]}{'...' if len(result.reasoning) > 150 else ''}")
    
    print(f"\n{'=' * 80}")
    print("📊 SUMMARY")
    print("=" * 80)
    print(evaluation.summary)
    
    print("\n" + "=" * 80)


def save_json_report(evaluation: FullEvaluation, output_path: str):
    """Save evaluation to JSON with simplified structure"""
    
    # Build simplified output
    output = {
        "document_name": evaluation.document_name,
        "evaluation_date": evaluation.evaluation_date,
        "overall_grade": evaluation.overall_grade,
        "sections": {}
    }
    
    for section_name, section in evaluation.sections.items():
        section_data = {
            "section_grade": section.overall_section_grade,
            "pros": [],
            "cons": []
        }
        
        for result in section.pros_results:
            section_data["pros"].append({
                "point_text": result.point_text,
                "grade": result.grade,
                "reasoning": result.reasoning
            })
        
        for result in section.cons_results:
            section_data["cons"].append({
                "point_text": result.point_text,
                "grade": result.grade,
                "reasoning": result.reasoning
            })
        
        output["sections"][section_name] = section_data
    
    with open(output_path, 'w', encoding='utf-8') as f:
        json.dump(output, f, indent=2, ensure_ascii=False)
    
    logger.info(f"📁 Report saved to: {output_path}")


# ============================================================================
# MAIN
# ============================================================================

def main():
    import argparse
    
    parser = argparse.ArgumentParser(
        description="Evaluate research report pros/cons against Mercer Guidelines"
    )
    parser.add_argument("document_path", help="Path to the research report")
    parser.add_argument("--output", "-o", help="Output JSON file path")
    
    args = parser.parse_args()
    
    if not os.path.exists(args.document_path):
        print(f"❌ File not found: {args.document_path}")
        sys.exit(1)
    
    output_path = args.output or os.path.splitext(args.document_path)[0] + "_evaluation.json"
    
    try:
        print("🚀 Initializing Pro/Con Evaluator...")
        evaluator = ProConEvaluator()
        
        print(f"\n📖 Evaluating: {args.document_path}")
        evaluation = evaluator.evaluate_document(args.document_path)
        
        print_results(evaluation)
        save_json_report(evaluation, output_path)
        
        print(f"\n✅ Evaluation complete! Report saved to: {output_path}")
        
    except Exception as e:
        logger.error(f"❌ Error: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()

