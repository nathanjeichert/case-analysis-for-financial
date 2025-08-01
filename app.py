

"""
Main Flask application for the AI Casefile Analysis Tool.

This application provides a web-based UI for analyzing legal case files.
It allows users to:
- Select a directory of case files.
- Run an AI-powered analysis to extract information based on customizable questions.
- View the results in a preview and save them to an Excel file.
- Modify the analysis questions and save them.
- Set and save their OpenAI API key.
"""

import os
import json
import logging
from pathlib import Path
from flask import Flask, render_template, request, jsonify, Response, stream_with_context
import pandas as pd
from tqdm import tqdm
import pypdf
from docx import Document
import mammoth
import chardet
from bs4 import BeautifulSoup
from openai import OpenAI
import ocrmypdf
import tempfile
import os

# --- Basic Setup ---
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

app = Flask(__name__)

# Configure Tesseract path for Windows
def test_ocrmypdf():
    """Test if OCRmyPDF is properly installed and accessible."""
    try:
        import ocrmypdf
        from pypdf import PdfWriter, PageObject
        
        # Create a minimal test PDF
        with tempfile.NamedTemporaryFile(suffix='.pdf', delete=False) as input_pdf:
            writer = PdfWriter()
            page = PageObject.create_blank_page(width=200, height=200)
            writer.add_page(page)
            writer.write(input_pdf)
            input_path = input_pdf.name
        
        with tempfile.NamedTemporaryFile(suffix='.pdf', delete=False) as output_pdf:
            output_path = output_pdf.name
        
        try:
            # Test OCRmyPDF with minimal settings
            ocrmypdf.ocr(input_path, output_path, skip_text=True, 
                        progress_bar=False, quiet=True)
            
            logger.info("✅ OCRmyPDF is installed and working properly")
            return True
            
        finally:
            # Clean up test files
            try:
                os.unlink(input_path)
                os.unlink(output_path)
            except:
                pass
                
    except ImportError:
        logger.error("❌ OCRmyPDF is not installed")
        logger.error("Please install: pip install ocrmypdf")
        return False
    except Exception as e:
        logger.error(f"❌ OCRmyPDF test failed: {e}")
        logger.error("Please ensure Tesseract is installed and in your PATH")
        logger.error("Windows: https://github.com/tesseract-ocr/tesseract")
        return False

# Test dependencies on startup
OCRMYPDF_AVAILABLE = test_ocrmypdf()

# --- Configuration and Helper Functions ---

def get_config_path(filename="config.json"):
    """Gets the path to a config file in the user's home directory."""
    return Path.home() / ".ai_casefile_analysis" / filename

def load_config(filename="config.json"):
    """Loads a JSON configuration file."""
    config_path = get_config_path(filename)
    if not config_path.exists():
        return {}
    try:
        with open(config_path, "r", encoding="utf-8") as f:
            return json.load(f)
    except (json.JSONDecodeError, FileNotFoundError):
        return {}

def save_config(config, filename="config.json"):
    """Saves a dictionary to a JSON configuration file."""
    config_path = get_config_path(filename)
    config_path.parent.mkdir(parents=True, exist_ok=True)
    with open(config_path, "w", encoding="utf-8") as f:
        json.dump(config, f, indent=4)

# --- Core Analysis Logic ---

class LegalCaseAnalyzer:
    """Analyzes legal case files using an AI model."""

    SHAREPOINT_FOLDERS = {
        'Client', 'Corresp', 'Costs', 'Demand', 'Depos', 'Disc', 'Evid',
        'Experts', 'Liens', 'Lit', 'Mediation', 'Memos', 'Records', 'Settlement', 'Trial'
    }

    def __init__(self, search_parameters: dict, api_key: str, folder_config: dict):
        """Initializes the analyzer with search parameters, API key, and folder config."""
        self.openai_client = OpenAI(api_key=api_key)
        self.search_parameters = search_parameters
        self.selected_folders = set(folder_config.get('selected_folders', list(self.SHAREPOINT_FOLDERS)))

    def analyze_directory(self, directory_path: str):
        """
        Generator function that yields progress updates while analyzing a directory.
        """
        path = Path(directory_path)
        if not path.exists():
            raise ValueError(f"Directory {directory_path} does not exist")

        extracted_text_dir = path / "Extracted Text for AI"
        extracted_text_dir.mkdir(exist_ok=True)

        # The selected path IS the case folder, subfolders are the document categories
        case_folder = path
        case_name = case_folder.name
        
        files_to_process = []
        logger.info(f"Looking for subfolders in: {case_folder}")
        logger.info(f"Selected folders from settings: {self.selected_folders}")
        
        for sf in case_folder.iterdir():
            logger.info(f"Found item: {sf.name}, is_dir: {sf.is_dir()}")
            if sf.is_dir() and sf.name in self.selected_folders and sf.name != "Extracted Text for AI":
                logger.info(f"Processing subfolder: {sf.name}")
                subfolder_files = [fp for fp in sf.glob("**/*") if fp.is_file() and self._is_supported_file(fp)]
                logger.info(f"Found {len(subfolder_files)} files in {sf.name}")
                files_to_process.extend(subfolder_files)
        
        total_files = len(files_to_process)
        processed_files = 0
        logger.info(f"Total files to process: {total_files}")
        
        yield f"data: {json.dumps({'progress': 0, 'status': 'Starting text extraction...'})}\n\n"

        # Step 1: Extract text from all documents
        for file_path in files_to_process:
            extracted_text_path = extracted_text_dir / f"{file_path.stem}.txt"
            
            # Always re-extract if file is newer than cached version, or if cache doesn't exist
            should_extract = (
                not extracted_text_path.exists() or 
                file_path.stat().st_mtime > extracted_text_path.stat().st_mtime
            )
            
            if should_extract:
                logger.info(f"🔄 Extracting text from: {file_path.name}")
                text = self._extract_text(file_path)
                if text:
                    with open(extracted_text_path, "w", encoding="utf-8") as f:
                        f.write(text)
                    logger.info(f"💾 Saved extracted text: {extracted_text_path.name}")
                else:
                    logger.warning(f"⚠️ No text extracted from: {file_path.name}")
            else:
                logger.info(f"📋 Using cached text: {file_path.name}")
                
            processed_files += 1
            progress = (processed_files / total_files) * 50
            yield f"data: {json.dumps({'progress': progress, 'status': f'Processing {file_path.name}'})}\n\n"

        # Step 2: Analyze the single case
        logger.info(f"Analyzing case: {case_name}")
        
        notes_file_path = extracted_text_dir / f"{case_name}_notes.md"
        with open(notes_file_path, "w", encoding="utf-8") as notes_file:
            notes_file.write(f"# Analysis Notes for Case: {case_name}\n\n")

        # Process each extracted text file and append notes to the single notes file
        processed_text_files = 0
        for file_path in files_to_process:
            extracted_text_path = extracted_text_dir / f"{file_path.stem}.txt"
            if extracted_text_path.exists():
                with open(extracted_text_path, "r", encoding="utf-8") as f:
                    text = f.read()
                logger.info(f"Processing text from: {file_path.name}")
                self._extract_and_append_notes(text, file_path.name, notes_file_path)
                processed_text_files += 1
                
                # Update progress during note extraction
                note_progress = 50 + (processed_text_files / total_files) * 25
                yield f"data: {json.dumps({'progress': note_progress, 'status': f'Analyzing {file_path.name}'})}\n\n"
        
        logger.info(f"Processed {processed_text_files} text files for notes")

        # Update progress for final analysis
        yield f"data: {json.dumps({'progress': 75, 'status': f'Compiling answers for {case_name}'})}\n\n"

        final_answers = self._get_final_answers(notes_file_path, case_folder, files_to_process)
        logger.info(f"Final answers for {case_name}: {final_answers}")
        logger.info(f"Type of final_answers: {type(final_answers)}")
        
        # Format case name: "Lastname, Firstname"
        formatted_case_name = ", ".join(case_name.split())
        
        case_data = {"Case Name": formatted_case_name}
        # Ensure answers align with question IDs
        for question in self.search_parameters.get('questions', []):
            q_id = question.get('id')
            answer = final_answers.get(q_id, "N/A") if isinstance(final_answers, dict) else "N/A"
            case_data[q_id] = answer
            logger.info(f"Question {q_id}: {answer}")

        all_case_data = [case_data]  # Single case = single row

        output_path = self._save_to_excel(all_case_data, directory_path)
        
        # Generate HTML preview of the excel file
        df = pd.read_excel(output_path)
        yield f"data: {json.dumps({'result': df.to_html(index=False, classes='table table-striped')})}\n\n"


    def _extract_and_append_notes(self, text: str, filename: str, notes_file_path: Path):
        """Extracts relevant notes from text and appends them to a file."""
        if not text or len(text.strip()) < 50:
            return

        prompt = self._create_extraction_prompt(text, filename)
        try:
            response = self.openai_client.responses.create(
                model="gpt-4.1-nano",
                instructions="You are a meticulous legal analyst representing the plaintiff. Extract specific, relevant information from documents. Focus on definitive facts and direct quotes. Do not speculate or mention questions that have no clear answer in the document.",
                input=prompt
            )
            notes = response.output_text
            if notes and notes.strip():
                with open(notes_file_path, "a", encoding="utf-8") as notes_file:
                    notes_file.write(f"## Notes from: {filename}\n\n{notes}\n\n---\n\n")
        except Exception as e:
            logger.error(f"Error extracting notes from {filename} with LLM: {e}")

    def _create_extraction_prompt(self, text: str, filename: str) -> str:
        """Creates the prompt for the note extraction LLM call."""
        questions_for_prompt = []
        for q in self.search_parameters.get('questions', []):
            question_info = {'id': q['id'], 'question': q['question']}
            if q.get('description'):
                question_info['description'] = q['description']
            if q.get('type') == 'dropdown' and q.get('options'):
                question_info['options'] = q['options']
            questions_for_prompt.append(question_info)

        questions_text = json.dumps(questions_for_prompt, indent=2)
        return f'''
You are analyzing document: {filename}

As a legal analyst representing the plaintiff, please analyze this document and provide:

1. **Document Summary (1-3 sentences)**: Briefly describe what this document is and its main purpose/content.

2. **Specific Findings Only**: If this document contains specific, factual information that definitively answers any of the questions below, include that information with direct quotes or specific details. 

**CRITICAL INSTRUCTIONS:**
- ONLY include findings where you have definitive information from the document
- Do NOT mention questions that are not clearly addressed in this document
- Do NOT include speculative or uncertain information
- Do NOT write "this document does not address..." or similar negative statements
- Focus on what IS definitively present, not what is absent
- Use specific details, dates, names, and direct quotes when available

**Questions for reference:**
{questions_text}

**Document Text (first 8000 characters):**
---
{text[:8000]}
---

**Response Format:**
## Document Summary
[Brief factual summary of what this document is]

## Specific Findings
[Only definitive, specific information that clearly answers the questions - skip this section entirely if no clear answers are found]
        '''

    def _find_critical_documents(self, case_folder: Path, files_to_process: list) -> str:
        """Find and return full text of critical documents based on configured keywords."""
        critical_docs_config = load_config("critical_docs_config.json")
        if not critical_docs_config:
            # Default keywords
            keywords = [
                {'term': 'Demand', 'match_type': 'contains'},
                {'term': 'Client Ques', 'match_type': 'contains'},
                {'term': 'Questionnaire', 'match_type': 'contains'}
            ]
        else:
            keywords = critical_docs_config.get('keywords', [])
        
        extracted_text_dir = case_folder / "Extracted Text for AI"
        critical_docs_text = []
        
        for file_path in files_to_process:
            filename = file_path.name
            
            # Check if file matches any critical document keywords
            is_critical = False
            for keyword in keywords:
                term = keyword['term']
                match_type = keyword.get('match_type', 'contains')
                
                if match_type == 'contains' and term.lower() in filename.lower():
                    is_critical = True
                    break
                elif match_type == 'exact' and term.lower() == filename.lower():
                    is_critical = True
                    break
            
            if is_critical:
                extracted_text_path = extracted_text_dir / f"{file_path.stem}.txt"
                if extracted_text_path.exists():
                    try:
                        with open(extracted_text_path, "r", encoding="utf-8") as f:
                            text = f.read()
                        if text.strip():
                            critical_docs_text.append(f"## Critical Document: {filename}\n\n{text}\n\n---\n")
                            logger.info(f"📋 Included critical document: {filename}")
                    except Exception as e:
                        logger.error(f"Error reading critical document {filename}: {e}")
        
        if critical_docs_text:
            return "# Critical Documents Full Text\n\n" + "\n".join(critical_docs_text)
        else:
            return "# Critical Documents Full Text\n\nNo critical documents found based on configured keywords."

    def _generate_folder_structure_index(self, case_folder: Path) -> str:
        """Generate an index of the case folder structure for context."""
        structure_lines = [f"# Case Folder Structure: {case_folder.name}\n"]
        
        def add_directory_structure(directory: Path, indent_level: int = 0):
            """Recursively add directory structure."""
            indent = "  " * indent_level
            
            for item in sorted(directory.iterdir()):
                if item.name == "Extracted Text for AI":
                    continue
                    
                if item.is_dir():
                    # Get all files recursively
                    all_files = list(item.glob("**/*"))
                    file_count = len([f for f in all_files if f.is_file()])
                    
                    if file_count == 0:
                        structure_lines.append(f"{indent}📁 **{item.name}/** (empty)")
                    else:
                        structure_lines.append(f"{indent}📁 **{item.name}/** ({file_count} files)")
                        
                        # Add subdirectory structure recursively
                        add_directory_structure(item, indent_level + 1)
                        
                elif item.is_file():
                    structure_lines.append(f"{indent}📄 {item.name}")
        
        try:
            add_directory_structure(case_folder)
            return "\n".join(structure_lines)
            
        except Exception as e:
            logger.error(f"Error generating folder structure: {e}")
            return f"# Case Folder Structure: {case_folder.name}\n(Error generating structure index)"

    def _get_final_answers(self, notes_file_path: Path, case_folder: Path, files_to_process: list) -> dict:
        """Gets the final answers from the compiled notes file."""
        with open(notes_file_path, "r", encoding="utf-8") as notes_file:
            notes_content = notes_file.read()

        if not notes_content.strip():
            logger.warning(f"No notes were generated for {notes_file_path.stem}. Skipping final analysis.")
            return {}

        folder_structure = self._generate_folder_structure_index(case_folder)
        critical_docs = self._find_critical_documents(case_folder, files_to_process)
        
        # Save the folder structure index as a separate file
        extracted_text_dir = case_folder / "Extracted Text for AI"
        folder_index_path = extracted_text_dir / f"{case_folder.name}_folder_index.md"
        try:
            with open(folder_index_path, "w", encoding="utf-8") as f:
                f.write(folder_structure)
            logger.info(f"💾 Saved folder index: {folder_index_path.name}")
        except Exception as e:
            logger.error(f"Error saving folder index: {e}")
        
        prompt = self._create_final_answer_prompt(notes_content, folder_structure, critical_docs, case_folder.name)
        try:
            response = self.openai_client.responses.create(
                model="gpt-4.1-mini",
                instructions="You are a senior legal analyst. Based on the provided notes, answer the following questions as accurately as possible. For dropdown questions, you MUST select one of the provided options. Respond with a single JSON object where the keys are the question 'id's.",
                input=prompt,
                text={
                    "format": {"type": "json_object"}
                }
            )
            return json.loads(response.output_text)
        except Exception as e:
            logger.error(f"Error getting final answers from LLM: {e}")
            return {}

    def _create_final_answer_prompt(self, notes: str, folder_structure: str, critical_docs: str, case_name: str) -> str:
        """Creates the prompt for the final answer generation LLM call."""
        questions_for_prompt = []
        for q in self.search_parameters.get('questions', []):
            question_info = {'id': q['id'], 'question': q['question']}
            if q.get('description'):
                question_info['description'] = q['description']
            if q.get('type') == 'dropdown' and q.get('options'):
                question_info['options'] = q['options']
                question_info['type'] = 'dropdown'
            elif q.get('type') == 'boolean':
                question_info['type'] = 'boolean'
                question_info['options'] = ['Yes', 'No']
            questions_for_prompt.append(question_info)
        questions_text = json.dumps(questions_for_prompt, indent=2)
        return f'''
You are a senior legal analyst representing the plaintiff in this case, {case_name}. Answer the following questions based on the compiled notes, case folder structure, and critical documents provided.

**Case Folder Structure:**
{folder_structure}

**Questions to Answer:**
{questions_text}

**Compiled Document Analysis Notes:**
---
{notes}
---

{critical_docs}

**Instructions:**
- You are representing the plaintiff in case: {case_name}
- Base your answers on the information in the compiled notes and critical documents
- Critical documents (if found) contain the most important case information - prioritize them over general notes
- Use the folder structure to understand case context (e.g., empty Trial folder likely means no trial occurred)
- For dropdown questions, select the most appropriate option from the provided choices
- For boolean questions, answer Yes or No
- Be precise and factual in your responses
- If information is unclear or contradictory, use your best judgment based on the available evidence
        '''

    def _save_to_excel(self, data: list, output_dir: str) -> Path:
        """Saves the final data to an Excel file."""
        if not data:
            logger.warning("No data was generated to save.")
            # Create an empty file to avoid errors
            p = Path(output_dir) / "AI Case Insights.xlsx"
            if not p.exists():
                pd.DataFrame().to_excel(p, index=False)
            return p

        new_df = pd.DataFrame(data)

        output_path = Path(output_dir) / "AI Case Insights.xlsx"

        # Create a map of question IDs to question text for renaming columns
        question_map = {q['id']: q['question'] for q in self.search_parameters.get('questions', [])}

        if output_path.exists():
            try:
                existing_df = pd.read_excel(output_path)
                # Important: Before concatenating, rename existing columns to their IDs
                # to ensure alignment with the new data's ID-based columns.
                reverse_question_map = {v: k for k, v in question_map.items()}
                existing_df.rename(columns=reverse_question_map, inplace=True)

                # Now, filter columns based on the *new* set of question IDs
                new_question_ids = [q['id'] for q in self.search_parameters.get('questions', [])]
                cols_to_keep = ["Case Name"] + [col for col in existing_df.columns if col in new_question_ids]
                existing_df = existing_df[cols_to_keep]

                combined_df = pd.concat([existing_df, new_df], ignore_index=True)
            except Exception as e:
                logger.error(f"Error reading or merging with existing Excel file, it will be overwritten: {e}")
                combined_df = new_df
        else:
            combined_df = new_df

        # Reorder columns to have Case Name first, then the questions in their defined order
        ordered_ids = [q['id'] for q in self.search_parameters.get('questions', [])]
        column_order = ["Case Name"] + [qid for qid in ordered_ids if qid in combined_df.columns]
        combined_df = combined_df[column_order]

        # Rename the columns from IDs to the full question text for the final output
        combined_df.rename(columns=question_map, inplace=True)

        combined_df.to_excel(output_path, index=False)
        logger.info(f"Successfully saved analysis to {output_path}")
        return output_path

    def _is_supported_file(self, file_path: Path) -> bool:
        """Checks if a file extension is supported for text extraction."""
        supported_extensions = {'.pdf', '.docx', '.doc', '.txt', '.rtf', '.html'}
        return file_path.suffix.lower() in supported_extensions

    def _extract_text(self, file_path: Path) -> str:
        """Extracts text from a file, routing to the correct helper method."""
        extension = file_path.suffix.lower()
        try:
            if extension == '.pdf':
                return self._extract_pdf_text(file_path)
            elif extension == '.docx':
                return self._extract_docx_text(file_path)
            elif extension == '.doc':
                return self._extract_doc_text(file_path)
            elif extension in ['.txt', '.rtf']:
                return self._extract_plain_text(file_path)
            elif extension == '.html':
                return self._extract_html_text(file_path)
            else:
                return ""
        except Exception as e:
            logger.error(f"Error extracting text from {file_path}: {e}")
            return ""

    def _extract_pdf_text(self, file_path: Path) -> str:
        """Extracts text from a PDF file using hybrid approach: basic first, then OCR if needed."""
        import time
        start_time = time.time()
        
        logger.info(f"📄 Processing {file_path.name} ({file_path.stat().st_size / 1024:.1f} KB)")
        
        # Step 1: Try basic text extraction first
        logger.info(f"🔍 Attempting basic text extraction from {file_path.name}")
        basic_text = self._extract_pdf_text_basic(file_path)
        
        # Calculate text density to determine if OCR is needed
        if basic_text.strip():
            # Get page count for density calculation
            try:
                from pypdf import PdfReader
                with open(file_path, 'rb') as file:
                    pdf_reader = PdfReader(file)
                    page_count = len(pdf_reader.pages)
                
                char_count = len(basic_text.strip())
                chars_per_page = char_count / max(page_count, 1)
                
                logger.info(f"📊 Basic extraction: {char_count} chars across {page_count} pages ({chars_per_page:.0f} chars/page)")
                
                # Only skip OCR if we have very high text density (1000+ chars/page)
                if chars_per_page >= 1000:  # Full page of text - safe to skip OCR
                    extraction_time = time.time() - start_time
                    logger.info(f"✅ Using basic extraction for {file_path.name} ({extraction_time:.1f}s) - high text density ({chars_per_page:.0f} chars/page)")
                    return basic_text
                else:
                    logger.info(f"🔄 Text density below threshold ({chars_per_page:.0f} chars/page < 1000), using OCR to ensure all text is captured")
                    
            except Exception as e:
                logger.warning(f"Could not analyze basic text quality: {e}")
                # If we can't analyze, be conservative and use OCR unless we got a lot of text
                if len(basic_text.strip()) > 5000:  # Only skip OCR if we got substantial text
                    logger.info(f"✅ Using basic extraction for {file_path.name} - got {len(basic_text)} characters")
                    return basic_text
                else:
                    logger.info(f"🔄 Cannot analyze text quality and only got {len(basic_text)} chars, using OCR to be safe")
        else:
            logger.info(f"🔄 Basic extraction failed or returned no text, trying OCR")
        
        # Step 2: Use OCR if basic extraction was insufficient
        if not OCRMYPDF_AVAILABLE:
            logger.error(f"❌ Cannot OCR {file_path.name} - OCRmyPDF not available")
            logger.info(f"🔄 Returning basic extraction results ({len(basic_text)} chars)")
            return basic_text
        
        logger.info(f"🔍 Starting OCR for {file_path.name}")
        
        try:
            # Create a temporary file for OCR output
            with tempfile.NamedTemporaryFile(suffix='.pdf', delete=False) as temp_pdf:
                temp_path = temp_pdf.name
            
            try:
                # Use OCRmyPDF with settings optimized for mixed content
                ocrmypdf.ocr(
                    str(file_path),
                    temp_path,
                    skip_text=True,    # Only OCR pages without good text
                    progress_bar=False,
                    quiet=True,
                    deskew=True,
                    clean=True,
                    optimize=0
                )
                
                # Extract text from the OCR'd PDF
                ocr_result = self._extract_pdf_text_basic(Path(temp_path))
                
                extraction_time = time.time() - start_time
                logger.info(f"✅ OCR completed for {file_path.name} in {extraction_time:.1f} seconds")
                logger.info(f"📄 Final result: {len(ocr_result)} characters")
                
                return ocr_result
                
            finally:
                # Clean up temporary file
                try:
                    os.unlink(temp_path)
                except:
                    pass
                    
        except Exception as e:
            logger.error(f"❌ OCR failed for {file_path.name}: {e}")
            logger.info(f"🔄 Falling back to basic text extraction ({len(basic_text)} chars)")
            return basic_text
    
    def _extract_pdf_text_basic(self, file_path: Path) -> str:
        """Basic PDF text extraction without OCR."""
        text_parts = []
        try:
            with open(file_path, 'rb') as file:
                pdf_reader = pypdf.PdfReader(file)
                for page in pdf_reader.pages:
                    text = page.extract_text()
                    if text:
                        text_parts.append(text)
        except Exception as e:
            logger.error(f"Error extracting basic text from PDF {file_path}: {e}")
            return ""
        
        return "\n\n".join(text_parts)


    def _extract_docx_text(self, file_path: Path) -> str:
        """Extracts text from a .docx file."""
        doc = Document(file_path)
        return "\n\n".join([p.text for p in doc.paragraphs if p.text])

    def _extract_doc_text(self, file_path: Path) -> str:
        """Extracts text from a .doc file."""
        try:
            with open(file_path, 'rb') as doc_file:
                result = mammoth.extract_raw_text(doc_file)
                return result.value
        except Exception as e:
            logger.error(f"Error with mammoth for {file_path}: {e}")
            return ""

    def _extract_plain_text(self, file_path: Path) -> str:
        """Extracts text from plain text or RTF files."""
        with open(file_path, 'rb') as file:
            raw_data = file.read()
            encoding = chardet.detect(raw_data)['encoding'] or 'utf-8'
        with open(file_path, 'r', encoding=encoding, errors='ignore') as file:
            return file.read()

    def _extract_html_text(self, file_path: Path) -> str:
        """Extracts text from an HTML file."""
        with open(file_path, 'r', encoding='utf-8', errors='ignore') as file:
            soup = BeautifulSoup(file.read(), 'html.parser')
            return soup.get_text(separator='\n')

# --- Flask Routes ---

@app.route('/')
def index():
    """Serves the main HTML page."""
    return render_template('index.html')

@app.route('/run-analysis', methods=['POST'])
def run_analysis():
    """Handles the analysis request and streams progress updates."""
    data = request.get_json()
    logger.info(f"Received request data: {data}")
    folder_path = data.get('folder_path') if data else None
    logger.info(f"Extracted folder_path: {folder_path}")
    
    if not folder_path:
        logger.error("Folder path is missing from request")
        return jsonify({"error": "Folder path is missing."}), 400

    # Try multiple possible locations for the folder
    possible_paths = [
        Path(folder_path),  # Direct path (if somehow full path was provided)
        Path.home() / "Documents" / folder_path,  # In user's Documents folder
        Path(os.getcwd()) / folder_path,  # In current working directory
        Path(os.getcwd()).parent / folder_path,  # In parent of current directory
    ]
    
    target_path = None
    for path in possible_paths:
        logger.info(f"Checking path: {path}")
        if path.exists() and path.is_dir():
            target_path = path
            logger.info(f"Found target folder at: {target_path}")
            break
    
    if not target_path:
        logger.error(f"Could not find folder '{folder_path}' in any expected location")
        return jsonify({"error": f"Could not find folder '{folder_path}'. Tried: {[str(p) for p in possible_paths]}"}), 400

    config = load_config()
    api_key = config.get('api_key')
    
    try:
        with open("searchparameters.json", "r") as f:
            search_parameters = json.load(f)
    except (FileNotFoundError, json.JSONDecodeError):
        return jsonify({"error": "searchparameters.json is missing or invalid."}), 400

    if not api_key:
        return jsonify({"error": "API key is not set in the settings."}), 400

    folder_config = load_config("folder_config.json")

    analyzer = LegalCaseAnalyzer(search_parameters, api_key, folder_config)
    
    return Response(stream_with_context(analyzer.analyze_directory(str(target_path))), mimetype='text/event-stream')


@app.route('/get-parameters', methods=['GET'])
def get_parameters():
    """Gets the current search parameters."""
    try:
        with open("searchparameters.json", "r") as f:
            params = json.load(f)
    except (FileNotFoundError, json.JSONDecodeError):
        default_params = {"questions": [
            {"id": "case_summary", "question": "Provide a brief, neutral summary.", "description": "This is a test description.", "type": "open_ended", "options": []}
        ]}
        with open("searchparameters.json", "w") as f:
            json.dump(default_params, f, indent=4)
        return jsonify(default_params)
    return jsonify(params)

@app.route('/save-parameters', methods=['POST'])
def save_parameters():
    """Saves the modified search parameters."""
    data = request.get_json()
    
    # Create a mapping from question text to existing IDs to preserve them
    existing_questions = {}
    try:
        with open("searchparameters.json", "r") as f:
            existing_data = json.load(f)
            for q in existing_data.get('questions', []):
                key = f"{q.get('question', '')}_{q.get('type', '')}"
                existing_questions[key] = q.get('id')
    except (FileNotFoundError, json.JSONDecodeError):
        pass
    
    # Assign IDs, preserving existing ones and ensuring uniqueness
    used_ids = set()
    for i, q in enumerate(data.get('questions', [])):
        key = f"{q.get('question', '')}_{q.get('type', '')}"
        
        # Try to use existing ID first
        if key in existing_questions and existing_questions[key] not in used_ids:
            q['id'] = existing_questions[key]
            used_ids.add(q['id'])
        # If no existing ID or it's already used, create a new one
        elif 'id' not in q or not q.get('id') or q['id'] in used_ids:
            # Create semantic ID based on question content
            question_text = q.get('question', f'question_{i}').lower()
            # Clean up text to make valid ID
            clean_text = ''.join(c if c.isalnum() else '_' for c in question_text)
            clean_text = '_'.join(clean_text.split('_')[:3])  # Take first 3 words
            base_id = f"q_{clean_text}"
            
            # Ensure uniqueness
            counter = 1
            final_id = base_id
            while final_id in used_ids:
                final_id = f"{base_id}_{counter}"
                counter += 1
            
            q['id'] = final_id
            used_ids.add(final_id)
        else:
            used_ids.add(q['id'])

    with open("searchparameters.json", "w") as f:
        json.dump(data, f, indent=4)
    return jsonify({"status": "success"})

@app.route('/get-api-key', methods=['GET'])
def get_api_key():
    """Gets the saved OpenAI API key."""
    config = load_config()
    return jsonify({"api_key": config.get('api_key', '')})

@app.route('/save-api-key', methods=['POST'])
def save_api_key():
    """Saves the OpenAI API key."""
    data = request.get_json()
    api_key = data.get('api_key')
    if api_key:
        config = load_config()
        config['api_key'] = api_key
        save_config(config)
        return jsonify({"status": "success"})
    return jsonify({"error": "API key is missing."}), 400

@app.route('/get-folder-config', methods=['GET'])
def get_folder_config():
    """Gets the folder selection configuration."""
    folder_config = load_config("folder_config.json")
    all_folders = sorted(list(LegalCaseAnalyzer.SHAREPOINT_FOLDERS))
    return jsonify({
        'all_folders': all_folders,
        'selected_folders': folder_config.get('selected_folders', all_folders)
    })

@app.route('/save-folder-config', methods=['POST'])
def save_folder_config():
    """Saves the folder selection configuration."""
    data = request.get_json()
    selected_folders = data.get('selected_folders')
    if selected_folders is not None:
        save_config({'selected_folders': selected_folders}, "folder_config.json")
        return jsonify({"status": "success"})
    return jsonify({"error": "Invalid folder configuration."}), 400

@app.route('/get-critical-docs-config', methods=['GET'])
def get_critical_docs_config():
    """Gets the critical documents configuration."""
    config = load_config("critical_docs_config.json")
    default_config = {
        'keywords': [
            {'term': 'Demand', 'match_type': 'contains'},
            {'term': 'Client Ques', 'match_type': 'contains'},
            {'term': 'Questionnaire', 'match_type': 'contains'}
        ]
    }
    return jsonify(config if config else default_config)

@app.route('/save-critical-docs-config', methods=['POST'])
def save_critical_docs_config():
    """Saves the critical documents configuration."""
    data = request.get_json()
    keywords = data.get('keywords')
    if keywords is not None:
        save_config({'keywords': keywords}, "critical_docs_config.json")
        return jsonify({"status": "success"})
    return jsonify({"error": "Invalid critical documents configuration."}), 400

@app.route('/clear-cache', methods=['POST'])
def clear_cache():
    """Clears the extracted text cache to force re-processing."""
    try:
        data = request.get_json()
        folder_path = data.get('folder_path')
        
        if not folder_path:
            return jsonify({"error": "Folder path is required"}), 400
            
        # Find the folder using the same logic as run-analysis
        possible_paths = [
            Path(folder_path),
            Path.home() / "Documents" / folder_path,
            Path(os.getcwd()) / folder_path,
            Path(os.getcwd()).parent / folder_path,
        ]
        
        target_path = None
        for path in possible_paths:
            if path.exists() and path.is_dir():
                target_path = path
                break
        
        if not target_path:
            return jsonify({"error": f"Could not find folder: {folder_path}"}), 400
            
        # Clear cache from the same location as analyzer creates it
        extracted_text_dir = target_path / "Extracted Text for AI"
        if extracted_text_dir.exists():
            import shutil
            shutil.rmtree(extracted_text_dir)
            logger.info(f"🗑️ Cleared cache for: {folder_path}")
            return jsonify({"status": "success", "message": f"Cache cleared for {folder_path}"})
        else:
            return jsonify({"status": "success", "message": "No cache found to clear"})
            
    except Exception as e:
        logger.error(f"Error clearing cache: {e}")
        return jsonify({"error": "Failed to clear cache"}), 500

@app.route('/count-tokens', methods=['POST'])
def count_tokens():
    """Count tokens in all cached text files for a folder."""
    try:
        import tiktoken
        
        data = request.get_json()
        folder_path = data.get('folder_path')
        
        if not folder_path:
            return jsonify({"error": "Folder path is missing"}), 400
        
        # Find the target folder (same logic as other routes)
        possible_paths = [
            Path(folder_path),
            Path.home() / "Documents" / folder_path,
            Path(os.getcwd()) / folder_path,
            Path(os.getcwd()).parent / folder_path,
        ]
        
        target_path = None
        for path in possible_paths:
            if path.exists() and path.is_dir():
                target_path = path
                break
        
        if not target_path:
            return jsonify({"error": f"Could not find folder: {folder_path}"}), 400
        
        # Check if extracted text directory exists (same path as analyzer)
        extracted_text_dir = target_path / "Extracted Text for AI"
        
        logger.info(f"🔍 Looking for cached text in: {extracted_text_dir}")
        
        if not extracted_text_dir.exists():
            logger.warning(f"⚠️ Cache directory not found: {extracted_text_dir}")
            return jsonify({"error": f"No cached text found for {folder_path}. Run analysis first."}), 400
        
        # Get all .txt files
        txt_files = list(extracted_text_dir.glob("*.txt"))
        
        logger.info(f"📁 Found {len(txt_files)} text files in cache")
        
        if not txt_files:
            logger.warning(f"⚠️ No .txt files found in: {extracted_text_dir}")
            return jsonify({"error": f"No text files found in cache for {folder_path}"}), 400
        
        # Initialize tiktoken encoder for GPT-4 (cl100k_base encoding)
        encoding = tiktoken.get_encoding("cl100k_base")
        
        total_tokens = 0
        total_characters = 0
        file_count = 0
        
        logger.info(f"🔢 Counting tokens in {len(txt_files)} cached files for {folder_path}")
        
        for txt_file in txt_files:
            try:
                with open(txt_file, 'r', encoding='utf-8') as f:
                    content = f.read()
                    
                if content.strip():  # Only count non-empty files
                    tokens = len(encoding.encode(content))
                    characters = len(content)
                    
                    total_tokens += tokens
                    total_characters += characters
                    file_count += 1
                    
                    logger.debug(f"📄 {txt_file.name}: {tokens:,} tokens, {characters:,} chars")
                    
            except Exception as e:
                logger.warning(f"⚠️ Could not process {txt_file.name}: {e}")
                continue
        
        # Estimate cost based on GPT-4 pricing (as of 2024)
        # Input tokens: $0.03 per 1K tokens for GPT-4
        cost_per_1k_tokens = 0.03
        estimated_cost = (total_tokens / 1000) * cost_per_1k_tokens
        
        logger.info(f"🎉 Token count complete: {total_tokens:,} tokens across {file_count} files")
        
        return jsonify({
            "total_tokens": total_tokens,
            "total_characters": total_characters,
            "file_count": file_count,
            "model": "gpt-4 (cl100k_base encoding)",
            "estimated_cost": estimated_cost,
            "folder_path": folder_path
        })
        
    except ImportError:
        return jsonify({"error": "tiktoken library not installed. Run: pip install tiktoken"}), 500
    except Exception as e:
        logger.error(f"Error counting tokens: {e}")
        return jsonify({"error": f"Token counting failed: {str(e)}"}), 500

@app.route('/ingest-files', methods=['POST'])
def ingest_files():
    """Ingest files (OCR/extract text) without running AI analysis."""
    try:
        data = request.get_json()
        folder_path = data.get('folder_path')
        
        if not folder_path:
            return jsonify({"error": "Folder path is missing."}), 400

        # Find the target folder (same logic as other routes)
        possible_paths = [
            Path(folder_path),
            Path.home() / "Documents" / folder_path,
            Path(os.getcwd()) / folder_path,
            Path(os.getcwd()).parent / folder_path,
        ]
        
        target_path = None
        for path in possible_paths:
            if path.exists() and path.is_dir():
                target_path = path
                break
        
        if not target_path:
            return jsonify({"error": f"Could not find folder '{folder_path}'"}), 400

        def generate():
            analyzer = CaseAnalyzer()
            
            # Only do the ingestion part - extract text from files
            try:
                path = Path(target_path)
                if not path.exists():
                    yield f"data: {json.dumps({'error': 'Directory not found'})}\n\n"
                    return

                files_to_process = analyzer._get_files_to_process(path)
                if not files_to_process:
                    yield f"data: {json.dumps({'error': 'No supported files found'})}\n\n"
                    return

                extracted_text_dir = path / "Extracted Text for AI"
                extracted_text_dir.mkdir(exist_ok=True)

                total_files = len(files_to_process)
                processed_files = 0
                
                yield f"data: {json.dumps({'progress': 0, 'status': 'Starting text extraction...'})}\n\n"

                # Extract text from all documents
                for file_path in files_to_process:
                    extracted_text_path = extracted_text_dir / f"{file_path.stem}.txt"
                    
                    # Always re-extract if file is newer than cached version, or if cache doesn't exist
                    should_extract = (
                        not extracted_text_path.exists() or 
                        file_path.stat().st_mtime > extracted_text_path.stat().st_mtime
                    )
                    
                    if should_extract:
                        logger.info(f"🔄 Extracting text from: {file_path.name}")
                        text = analyzer._extract_text(file_path)
                        if text:
                            with open(extracted_text_path, "w", encoding="utf-8") as f:
                                f.write(text)
                            logger.info(f"💾 Saved extracted text: {extracted_text_path.name}")
                        else:
                            logger.warning(f"⚠️ No text extracted from: {file_path.name}")
                    else:
                        logger.info(f"📋 Using cached text: {file_path.name}")
                        
                    processed_files += 1
                    progress = (processed_files / total_files) * 100
                    yield f"data: {json.dumps({'progress': progress, 'status': f'Processing {file_path.name}'})}\n\n"

                # Complete
                yield f"data: {json.dumps({'progress': 100, 'status': 'Text extraction complete!'})}\n\n"
                yield f"data: {json.dumps({'result': f'Successfully ingested {total_files} files. Text cached and ready for analysis.'})}\n\n"
                
            except Exception as e:
                logger.error(f"Error during ingestion: {e}")
                yield f"data: {json.dumps({'error': f'Ingestion failed: {str(e)}'})}\n\n"

        return Response(stream_with_context(generate()), mimetype='text/plain')
        
    except Exception as e:
        logger.error(f"Error starting ingestion: {e}")
        return jsonify({"error": "Failed to start ingestion"}), 500

@app.route('/get-file-tree', methods=['POST'])
def get_file_tree():
    """Get file tree with token counts for the Analyze Full Files feature."""
    try:
        import tiktoken
        
        data = request.get_json()
        folder_path = data.get('folder_path')
        
        if not folder_path:
            return jsonify({"error": "Folder path is missing"}), 400

        # Find the target folder
        possible_paths = [
            Path(folder_path),
            Path.home() / "Documents" / folder_path,
            Path(os.getcwd()) / folder_path,
            Path(os.getcwd()).parent / folder_path,
        ]
        
        target_path = None
        for path in possible_paths:
            if path.exists() and path.is_dir():
                target_path = path
                break
        
        if not target_path:
            return jsonify({"error": f"Could not find folder: {folder_path}"}), 400

        # Check if extracted text directory exists
        extracted_text_dir = target_path / "Extracted Text for AI"
        
        if not extracted_text_dir.exists():
            return jsonify({"error": f"No cached text found for {folder_path}. Run file ingestion first."}), 400

        # Initialize tiktoken encoder
        encoding = tiktoken.get_encoding("cl100k_base")
        
        # Build file tree with token counts
        file_tree = []
        total_tokens = 0
        
        # Get all .txt files and organize by structure
        txt_files = list(extracted_text_dir.glob("*.txt"))
        
        for txt_file in txt_files:
            try:
                with open(txt_file, 'r', encoding='utf-8') as f:
                    content = f.read()
                
                if content.strip():
                    tokens = len(encoding.encode(content))
                    total_tokens += tokens
                    
                    # Skip folder index files
                    if not txt_file.name.endswith('_folder_index.md') and not txt_file.name.endswith('_notes.md'):
                        file_tree.append({
                            'name': txt_file.stem,  # Remove .txt extension
                            'type': 'file',
                            'tokens': tokens,
                            'path': str(txt_file),
                            'size': len(content)
                        })
                        
            except Exception as e:
                logger.warning(f"Could not process {txt_file.name}: {e}")
                continue
        
        # Sort by token count (descending)
        file_tree.sort(key=lambda x: x['tokens'], reverse=True)
        
        return jsonify({
            'files': file_tree,
            'total_tokens': total_tokens,
            'total_files': len(file_tree)
        })
        
    except ImportError:
        return jsonify({"error": "tiktoken library not installed"}), 500
    except Exception as e:
        logger.error(f"Error getting file tree: {e}")
        return jsonify({"error": f"Failed to get file tree: {str(e)}"}), 500

@app.route('/analyze-full-files', methods=['POST'])
def analyze_full_files():
    """Analyze selected files directly with GPT-4.1-mini, skipping nano summaries."""
    try:
        data = request.get_json()
        folder_path = data.get('folder_path')
        selected_files = data.get('selected_files', [])
        
        if not folder_path:
            return jsonify({"error": "Folder path is missing"}), 400
        
        if not selected_files:
            return jsonify({"error": "No files selected"}), 400

        # Find the target folder
        possible_paths = [
            Path(folder_path),
            Path.home() / "Documents" / folder_path,
            Path(os.getcwd()) / folder_path,
            Path(os.getcwd()).parent / folder_path,
        ]
        
        target_path = None
        for path in possible_paths:
            if path.exists() and path.is_dir():
                target_path = path
                break
        
        if not target_path:
            return jsonify({"error": f"Could not find folder: {folder_path}"}), 400

        def generate():
            try:
                # Get questions/parameters
                try:
                    with open("searchparameters.json", "r") as f:
                        search_params = json.load(f)
                    questions = search_params.get("questions", [])
                except (FileNotFoundError, json.JSONDecodeError):
                    questions = []
                if not questions:
                    yield f"data: {json.dumps({'error': 'No analysis questions configured'})}\n\n"
                    return

                yield f"data: {json.dumps({'progress': 10, 'status': 'Loading selected files...'})}\n\n"

                # Load selected file contents
                extracted_text_dir = target_path / "Extracted Text for AI"
                combined_text = []
                total_chars = 0
                
                for file_name in selected_files:
                    txt_file = extracted_text_dir / f"{file_name}.txt"
                    if txt_file.exists():
                        try:
                            with open(txt_file, 'r', encoding='utf-8') as f:
                                content = f.read().strip()
                                if content:
                                    combined_text.append(f"=== {file_name} ===\n{content}")
                                    total_chars += len(content)
                        except Exception as e:
                            logger.warning(f"Could not read {txt_file}: {e}")
                
                if not combined_text:
                    yield f"data: {json.dumps({'error': 'No text content found in selected files'})}\n\n"
                    return

                full_text = "\n\n".join(combined_text)
                
                # More accurate token estimation using tiktoken if available
                try:
                    import tiktoken
                    encoding = tiktoken.get_encoding("cl100k_base")
                    actual_tokens = len(encoding.encode(full_text))
                    logger.info(f"📊 Combined text: {total_chars:,} characters, {actual_tokens:,} tokens from {len(selected_files)} files")
                except ImportError:
                    estimated_tokens = total_chars // 4  # Rough estimate
                    logger.info(f"📊 Combined text: {total_chars:,} characters (~{estimated_tokens:,} estimated tokens) from {len(selected_files)} files")

                yield f"data: {json.dumps({'progress': 30, 'status': f'Analyzing {len(selected_files)} files with GPT-4.1-mini...'})}\n\n"

                # Get OpenAI client
                config = load_config()
                api_key = config.get('api_key')
                
                if not api_key:
                    yield f"data: {json.dumps({'error': 'OpenAI API key not configured'})}\n\n"
                    return
                
                client = OpenAI(api_key=api_key)

                # Prepare the analysis prompt
                questions_text = "\n".join([f"{i+1}. {q['question']}" + (f" ({q['description']})" if q.get('description') else "") 
                                          for i, q in enumerate(questions)])
                
                # Check if the combined text is too large (rough estimate: 4 chars per token)
                estimated_tokens = len(full_text) // 4 + len(questions_text) // 4 + 500  # +500 for prompt overhead
                max_context = 1000000  # Based On GPT-4.1-mini context limit
                
                if estimated_tokens > max_context:
                    logger.warning(f"⚠️ Input too long ({estimated_tokens:,} estimated tokens > {max_context:,}). Truncating...")
                    # Calculate how much text we can include (leave room for questions and instructions)
                    available_chars = (max_context - 2000) * 4  # Conservative estimate, leave 2k tokens for prompt
                    truncated_text = full_text[:available_chars] + "\n\n[CONTENT TRUNCATED DUE TO LENGTH]"
                    logger.info(f"📝 Truncated to {len(truncated_text):,} characters")
                else:
                    truncated_text = full_text
                    logger.info(f"📝 Using full text: {len(full_text):,} characters")
                
                analysis_prompt = f"""You are analyzing legal case files. Please answer the following questions based on the provided documents:

QUESTIONS TO ANSWER:
{questions_text}

INSTRUCTIONS:
- Answer each question concisely but thoroughly
- Use specific details from the documents when possible
- If information for a question is not available, state "Information not available"
- Organize your response clearly by question number

DOCUMENTS:
{truncated_text}"""

                # Call GPT-4.1-mini directly
                try:
                    response = client.responses.create(
                        model="gpt-4.1-mini",
                        instructions="You are an expert legal analyst helping to extract key information from case files.",
                        input=analysis_prompt
                    )
                    
                    # Debug the response object
                    logger.info(f"🔍 Response type: {type(response)}")
                    logger.info(f"🔍 Response str: {str(response)}")
                    
                    try:
                        # Use the new response API structure
                        logger.info("🔍 Attempting response.output_text")
                        ai_response = response.output_text
                        logger.info(f"✅ Successfully extracted AI response: {len(ai_response)} chars")
                    except Exception as extract_error:
                        logger.error(f"❌ Error extracting AI response: {extract_error}")
                        logger.error(f"❌ Error type: {type(extract_error)}")
                        
                        # Try to inspect the response structure
                        try:
                            logger.error(f"🔍 hasattr output_text: {hasattr(response, 'output_text')}")
                            logger.error(f"🔍 response attributes: {dir(response)}")
                        except Exception as debug_error:
                            logger.error(f"🔍 Debug error: {debug_error}")
                        
                        raise Exception(f"Failed to extract AI response: {extract_error}")
                    
                    yield f"data: {json.dumps({'progress': 80, 'status': 'Processing AI response...'})}\n\n"
                    
                    # Parse the AI response to extract answers
                    final_answers = {}
                    
                    # Try to extract answers by question number
                    lines = ai_response.split('\n')
                    current_question_idx = None
                    current_answer = []
                    
                    for line in lines:
                        line = line.strip()
                        if not line:
                            continue
                            
                        # Check if this line starts a new question (1., 2., etc.)
                        import re
                        question_match = re.match(r'^(\d+)\.', line)
                        if question_match:
                            # Save previous answer if we have one
                            if current_question_idx is not None and current_answer:
                                answer_text = ' '.join(current_answer).strip()
                                if current_question_idx < len(questions):
                                    final_answers[questions[current_question_idx]['question']] = answer_text
                            
                            # Start new question
                            current_question_idx = int(question_match.group(1)) - 1
                            current_answer = [line[len(question_match.group(0)):].strip()]
                        else:
                            # Continue current answer
                            if current_question_idx is not None:
                                current_answer.append(line)
                    
                    # Don't forget the last answer
                    if current_question_idx is not None and current_answer:
                        answer_text = ' '.join(current_answer).strip()
                        if current_question_idx < len(questions):
                            final_answers[questions[current_question_idx]['question']] = answer_text
                    
                    # Fill in any missing answers
                    for question in questions:
                        if question['question'] not in final_answers:
                            final_answers[question['question']] = "Information not available"
                    
                    yield f"data: {json.dumps({'progress': 90, 'status': 'Generating Excel preview...'})}\n\n"
                    
                    # Create Excel preview (same format as regular analysis)
                    case_name = target_path.name
                    excel_data = []
                    
                    # Create a single row with all answers
                    row_data = {"File Name": f"{case_name} (Full Files Analysis)"}
                    for question in questions:
                        row_data[question['question']] = final_answers.get(question['question'], "Information not available")
                    excel_data.append(row_data)
                    
                    # Generate Excel file
                    import pandas as pd
                    df = pd.DataFrame(excel_data)
                    
                    output_file = target_path / f"{case_name}_full_files_analysis.xlsx"
                    df.to_excel(output_file, index=False)
                    
                    # Create HTML preview
                    html_preview = df.to_html(index=False, classes='table table-striped', escape=False)
                    
                    yield f"data: {json.dumps({'progress': 100, 'status': 'Analysis complete!'})}\n\n"
                    yield f"data: {json.dumps({'result': html_preview})}\n\n"
                    
                    logger.info(f"🎉 Full files analysis completed for {case_name}")
                    
                except Exception as ai_error:
                    logger.error(f"AI analysis error: {ai_error}")
                    yield f"data: {json.dumps({'error': f'AI analysis failed: {str(ai_error)}'})}\n\n"
                    
            except Exception as e:
                logger.error(f"Error during full files analysis: {e}")
                yield f"data: {json.dumps({'error': f'Analysis failed: {str(e)}'})}\n\n"

        return Response(stream_with_context(generate()), mimetype='text/plain')
        
    except Exception as e:
        logger.error(f"Error starting full files analysis: {e}")
        return jsonify({"error": "Failed to start analysis"}), 500


if __name__ == '__main__':
    # Ensure searchparameters.json exists on startup
    if not Path("searchparameters.json").exists():
        get_parameters() 
    app.run(debug=True)
