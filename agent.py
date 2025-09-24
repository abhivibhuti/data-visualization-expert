""" BRD Agent (agent.py)

Creates a BRD from a transcript using a template, applies NLP + optional GPT refinement, produces DOCX and PDF outputs and an HTML mockup.

Usage:

Put a docx template at templates/brd_template.docx (placeholders used below)

Run: python agent.py --transcript transcript.txt --project "MyProject"


Placeholders expected in the DOCX template (exact text replacements): [PROJECT_NAME] [PROJECT_SUMMARY] [FUNCTIONAL_REQUIREMENTS] [NON_FUNCTIONAL_REQUIREMENTS] [STAKEHOLDERS] [ASSUMPTIONS] [RISKS]

Optional: set OPENAI_API_KEY in env to enable GPT refinement of extracted requirements.

Dependencies: pip install python-docx spacy jinja2 fpdf openai docx2pdf python -m spacy download en_core_web_sm

"""

import os import re import argparse import json from typing import List, Dict, Any

Document generation

import docx from docx.shared import Pt

HTML templating

from jinja2 import Template

Simple PDF generation

from fpdf import FPDF

NLP

import spacy

Optional OpenAI

try: import openai OPENAI_AVAILABLE = True except Exception: OPENAI_AVAILABLE = False

class BRDAgent: def init(self, template_path="templates/brd_template.docx", output_dir="output"): self.template_path = template_path self.output_dir = output_dir os.makedirs(self.output_dir, exist_ok=True)

# Load spaCy model
    try:
        self.nlp = spacy.load("en_core_web_sm")
    except Exception as e:
        raise RuntimeError("spaCy model en_core_web_sm not found. Run: python -m spacy download en_core_web_sm")

    # If OPENAI_API_KEY present, configure
    if OPENAI_AVAILABLE and os.getenv("OPENAI_API_KEY"):
        openai.api_key = os.getenv("OPENAI_API_KEY")
        self.gpt_enabled = True
    else:
        self.gpt_enabled = False

# ---------------------- Transcript parsing & extraction ----------------------
def extract_candidates(self, transcript: str) -> Dict[str, List[str]]:
    """Use rule-based + spaCy to extract candidate sentences for each BRD section."""
    doc = self.nlp(transcript)

    sentences = [sent.text.strip() for sent in doc.sents if len(sent.text.strip()) > 5]

    func = []
    nonfunc = []
    stakeholders = set()
    assumptions = []
    risks = []

    # Heuristics: sentences containing keywords
    func_keywords = ["should", "must", "shall", "allow", "enable", "support", "filter", "export", "login", "authenticate", "role-based", "report", "dashboard", "upload"]
    nonfunc_keywords = ["performance", "latency", "scalable", "availability", "uptime", "security", "responsive", "mobile", "browser", "compliance", "backup"]
    stakeholder_keywords = ["admin", "user", "customer", "manager", "sales", "ops", "operator", "analyst", "stakeholder"]
    assumption_keywords = ["assume", "assuming", "if", "unless", "provided", "expected"]
    risk_keywords = ["risk", "risk of", "may fail", "might", "concern", "issue", "depend"]

    for s in sentences:
        sl = s.lower()
        # stakeholders: try entity recognition too
        sent_doc = self.nlp(s)
        for ent in sent_doc.ents:
            if ent.label_ in ("ORG", "PERSON"):
                stakeholders.add(ent.text)

        if any(k in sl for k in func_keywords):
            func.append(s)
        if any(k in sl for k in nonfunc_keywords):
            nonfunc.append(s)
        if any(k in sl for k in stakeholder_keywords):
            stakeholders.update([w for w in re.findall(r"\b[A-Za-z0-9_\- ]{2,30}\b", s) if any(st in w.lower() for st in stakeholder_keywords)])
        if any(k in sl for k in assumption_keywords):
            assumptions.append(s)
        if any(k in sl for k in risk_keywords):
            risks.append(s)

    # Fallback: if no functional requirements identified, take imperative sentences or sentences containing verbs
    if not func:
        for s in sentences:
            if "will" in s.lower() or s.strip().startswith("- "):
                func.append(s)

    return {
        "functional": func,
        "non_functional": nonfunc,
        "stakeholders": list(stakeholders),
        "assumptions": assumptions,
        "risks": risks,
        "summary": self.summarize_transcript(transcript)
    }

def summarize_transcript(self, transcript: str, max_sentences:int=3) -> str:
    # Very small extractive summary: pick top sentences by length + keywords
    doc = self.nlp(transcript)
    sentences = [s.text.strip() for s in doc.sents if len(s.text.strip())>10]
    # Score sentences
    scores = []
    for s in sentences:
        score = 0
        sl = s.lower()
        score += len(s)
        score += sum(sl.count(k) for k in ["require", "should", "must", "need", "want", "dashboard", "report", "export"]) * 20
        scores.append((score, s))
    scores.sort(reverse=True, key=lambda x: x[0])
    top = [s for _, s in scores[:max_sentences]]
    return " ".join(top)

# ---------------------- Optional GPT refinement ----------------------
def refine_with_gpt(self, candidates: Dict[str, Any], project_name: str) -> Dict[str, Any]:
    if not self.gpt_enabled:
        return candidates

    prompt = self.build_refine_prompt(candidates, project_name)
    try:
        resp = openai.ChatCompletion.create(
            model="gpt-4o-mini",
            messages=[{"role":"user", "content": prompt}],
            temperature=0.0,
            max_tokens=800
        )
        content = resp['choices'][0]['message']['content']
        # Expect JSON back; try to parse
        parsed = json.loads(content)
        return parsed
    except Exception as e:
        print("GPT refinement failed, falling back to heuristic extraction:", str(e))
        return candidates

def build_refine_prompt(self, candidates: Dict[str, Any], project_name: str) -> str:
    # Build a concise prompt asking GPT to refine/canonicalize the lists into structured JSON
    prompt = (
        f"You are a helpful assistant that converts rough requirement extracts into a well-structured BRD JSON.\n"
        f"Project: {project_name}\n\n"
        f"Input provides lists of candidate sentences under keys: functional, non_functional, stakeholders, assumptions, risks, summary.\n"
        f"Please return a JSON with keys: project_name, summary (1-2 sentences), functional_requirements (list of {min(5,len(candidates.get('functional',[])))} items with short title and description), non_functional_requirements (list), stakeholders (list), assumptions (list), risks (list).\n\n"
        f"Here is the raw input JSON:\n{json.dumps(candidates, indent=2) }\n\n"
        f"Return ONLY valid JSON.\n"
    )
    return prompt

# ---------------------- Document + Mockup creation ----------------------
def load_template(self) -> docx.Document:
    return docx.Document(self.template_path)

def create_brd_docx(self, structured: Dict[str, Any], project_name: str) -> str:
    doc = self.load_template()

    # Quick helper to replace placeholder text in paragraphs and tables
    def replace_in_paragraphs(doc_obj, placeholder, text):
        for p in doc_obj.paragraphs:
            if placeholder in p.text:
                inline = p.runs
                # replace whole paragraph text simply
                p.text = p.text.replace(placeholder, text)
        for table in doc_obj.tables:
            for row in table.rows:
                for cell in row.cells:
                    if placeholder in cell.text:
                        cell.text = cell.text.replace(placeholder, text)

    # Compose sections as formatted strings
    summary = structured.get('summary', '')
    func_list = structured.get('functional_requirements') or structured.get('functional') or []
    nonfunc_list = structured.get('non_functional_requirements') or structured.get('non_functional') or []
    stakeholders = structured.get('stakeholders', [])
    assumptions = structured.get('assumptions', [])
    risks = structured.get('risks', [])

    func_text = "\n".join([f"{i+1}. {self.to_brief(req)}" for i, req in enumerate(func_list)]) if func_list else "N/A"
    nonfunc_text = "\n".join([f"{i+1}. {self.to_brief(req)}" for i, req in enumerate(nonfunc_list)]) if nonfunc_list else "N/A"
    stakeholders_text = "\n".join([f"- {s}" for s in stakeholders]) if stakeholders else "N/A"
    assumptions_text = "\n".join([f"- {a}" for a in assumptions]) if assumptions else "N/A"
    risks_text = "\n".join([f"- {r}" for r in risks]) if risks else "N/A"

    replace_in_paragraphs(doc, "[PROJECT_NAME]", project_name)
    replace_in_paragraphs(doc, "[PROJECT_SUMMARY]", summary)
    replace_in_paragraphs(doc, "[FUNCTIONAL_REQUIREMENTS]", func_text)
    replace_in_paragraphs(doc, "[NON_FUNCTIONAL_REQUIREMENTS]", nonfunc_text)
    replace_in_paragraphs(doc, "[STAKEHOLDERS]", stakeholders_text)
    replace_in_paragraphs(doc, "[ASSUMPTIONS]", assumptions_text)
    replace_in_paragraphs(doc, "[RISKS]", risks_text)

    out_docx = os.path.join(self.output_dir, f"BRD_{self.sanitize_filename(project_name)}.docx")
    doc.save(out_docx)
    return out_docx

def to_brief(self, text_or_obj) -> str:
    # If item is dict with title & description, format neatly; else return string
    if isinstance(text_or_obj, dict):
        title = text_or_obj.get('title') or text_or_obj.get('name') or ''
        desc = text_or_obj.get('description') or text_or_obj.get('desc') or ''
        return f"{title}: {desc}" if title else desc
    return str(text_or_obj)

def create_pdf_from_docx_simple(self, docx_path: str) -> str:
    # Simple approach: convert docx text to a PDF using fpdf. This is not WYSIWYG but readable.
    doc = docx.Document(docx_path)
    pdf = FPDF()
    pdf.add_page()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.set_font("Arial", size=12)
    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue
        # break into smaller chunks
        pdf.multi_cell(0, 8, text)
    out_pdf = os.path.join(self.output_dir, f"BRD_{self.sanitize_filename(os.path.splitext(os.path.basename(docx_path))[0])}.pdf")
    pdf.output(out_pdf)
    return out_pdf

def create_html_mockup(self, structured: Dict[str, Any], project_name: str) -> str:
    template_html = """

<!doctype html>

<html>
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width,initial-scale=1" />
  <title>Mockup - {{project}}</title>
  <style>
    body{ font-family: Arial, sans-serif; padding: 20px; }
    .header{ font-size: 28px; font-weight: 700; }
    .row{ display:flex; gap: 20px; margin-top:20px }
    .card{ flex:1; border:1px solid #ddd; border-radius:8px; padding:16px; min-height:120px }
    .label{ font-weight:600; margin-bottom:8px }
    .small{ color:#666; font-size:14px }
  </style>
</head>
<body>
  <div class="header">Mockup / Wireframe - {{project}}</div>
  <div class="small">Auto-generated from transcript summary: {{summary}}</div>  <div class="row">
    <div class="card">
      <div class="label">Filters</div>
      <div>Region, Product Category, Time Range, User Role</div>
    </div>
    <div class="card">
      <div class="label">Main Dashboard</div>
      <div>KPIs, Charts, Export button (Excel, PDF)</div>
    </div>
  </div>  <div class="row">
    <div class="card">
      <div class="label">Details / Drilldown</div>
      <div>Row-level table with pagination, sorting, export</div>
    </div>
    <div class="card">
      <div class="label">User Actions</div>
      <div>Login, Role-based access, Admin Management</div>
    </div>
  </div>  <h3>Functional Requirements</h3>
  <ol>
  {% for r in functional %}
    <li>{{r}}</li>
  {% endfor %}
  </ol>  <h3>Non-functional Requirements</h3>
  <ul>
  {% for r in nonfunc %}
    <li>{{r}}</li>
  {% endfor %}
  </ul></body>
</html>
"""
        tpl = Template(template_html)
        html = tpl.render(
            project=project_name,
            summary=structured.get('summary','N/A'),
            functional=structured.get('functional_requirements') or structured.get('functional') or [],
            nonfunc=structured.get('non_functional_requirements') or structured.get('non_functional') or []
        )
        out_html = os.path.join(self.output_dir, f"Mockup_{self.sanitize_filename(project_name)}.html")
        with open(out_html, 'w', encoding='utf-8') as f:
            f.write(html)
        return out_html# ---------------------- Utilities ----------------------
def sanitize_filename(self, name:str) -> str:
    return re.sub(r"[^a-zA-Z0-9_\-]", "_", name)

# ---------------------- High level pipeline ----------------------
def run_pipeline(self, transcript_text: str, project_name: str) -> Dict[str, str]:
    candidates = self.extract_candidates(transcript_text)
    if self.gpt_enabled:
        structured = self.refine_with_gpt(candidates, project_name)
    else:
        # Convert candidates to a reasonable structured shape
        structured = {
            'summary': candidates.get('summary',''),
            'functional_requirements': candidates.get('functional',[]),
            'non_functional_requirements': candidates.get('non_functional',[]),
            'stakeholders': candidates.get('stakeholders',[]),
            'assumptions': candidates.get('assumptions',[]),
            'risks': candidates.get('risks',[])
        }

    out_docx = self.create_brd_docx(structured, project_name)
    out_pdf = self.create_pdf_from_docx_simple(out_docx)
    out_html = self.create_html_mockup(structured, project_name)

    return {'docx': out_docx, 'pdf': out_pdf, 'html': out_html}

---------------------- CLI ----------------------

def load_transcript_from_file(path: str) -> str: with open(path, 'r', encoding='utf-8') as f: return f.read()

def main(): parser = argparse.ArgumentParser() parser.add_argument('--transcript', type=str, required=True, help='Path to transcript txt file') parser.add_argument('--project', type=str, required=True, help='Project name') parser.add_argument('--template', type=str, default='templates/brd_template.docx', help='Path to docx template') args = parser.parse_args()

transcript = load_transcript_from_file(args.transcript)
agent = BRDAgent(template_path=args.template)
outputs = agent.run_pipeline(transcript, args.project)

print("Outputs generated:")
for k,v in outputs.items():
    print(f" - {k}: {v}")

if name == 'main': main()

