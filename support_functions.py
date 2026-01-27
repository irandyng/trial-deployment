import re
import os, shutil
import json
import docx
import sys
from pathlib import Path
from PIL import Image
import io
import mammoth
from datetime import datetime
import requests
import pandas as pd
from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_BREAK
from docx.enum.section import WD_SECTION
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from typing import Dict, List, Any, Optional, Tuple
from collections import defaultdict
import math
from copy import deepcopy
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import win32com.client
import pythoncom
import zipfile
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION_START
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt  # Add this import at top of file

class DeepSeekMonitoringReview:
    def __init__(self):
        # Configuration paths
        # self.base_path = Path("M:/Version 2")
        self.base_path = Path(__file__).parent.absolute()
        # self.base_path = Path("C:/")
        # self.data_path = self.base_path / "data"
        # self.project_data_folder = self.base_path / "project_data"
        self.prompts_path = self.base_path / "prompts"
        self.templates_path = self.base_path / "templates"
        self.template_file = self.templates_path / "SMR_cover_page_template.docx"
        self.setting_path = self.base_path / "setting"
        self.setting_file = self.setting_path / "basic.json"
        self.parameter_file = self.setting_path / "parameters.json"
        # self.reports_base = self.base_path / "reports"
        # DeepSeek API configuration
        self.api_key = "sk-a5ab5c85b97a4938b9a9915c315dc828"  # Replace with your actual API key
        self.api_url = "https://api.deepseek.com/v1/chat/completions"

        # Checkpoint type mapping
        self.checkpoint_files = {
            'BUILDING SETTLEMENT CHECKPOINT': 'bscp.json',
            'GROUND SETTLEMENT CHECKPOINT': 'gscp.json',
            'UTILITY SETTLEMENT CHECKPOINT': 'uscp.json',
            'GROUNDWATER LEVEL CHECKPOINT': 'gwcp.json',
            'TILTING MONITORING CHECKPOINT': 'tmcp.json',
            'CRACK-WIDTH MONITORING CHECKPOINT': 'cwcp.json',
            'VIBRATION MONITORING CHECKPOINT': 'vmcp.json'
        }

        self.unit_list = {
            'BUILDING SETTLEMENT CHECKPOINT': 'm',
            'GROUND SETTLEMENT CHECKPOINT': 'm',
            'UTILITY SETTLEMENT CHECKPOINT': 'm',
            'GROUNDWATER LEVEL CHECKPOINT': 'm',
            'TILTING MONITORING CHECKPOINT': 'rads',
            'CRACK-WIDTH MONITORING CHECKPOINT': 'mm',
            'VIBRATION MONITORING CHECKPOINT': 'mm/s'
        }

    def get_latest_reading_folder(self, project_folder):
        """Find the latest reading folder based on readings(YYYYMMDD) pattern"""
        reading_folders = []
        for item in os.listdir(project_folder):
            if os.path.isdir(os.path.join(project_folder,item)) and re.match(r'^readings\(\d{8}\)$', item):
                # Extract the date string (8 digits) from inside parentheses
                match = re.search(r'\((\d{8})\)', item)
                if match:
                    date_str = match.group(1)
                    try:
                        date = datetime.strptime(date_str, '%Y%m%d')
                        reading_folders.append((item, date))
                    except ValueError:
                        continue
        if not reading_folders:
            raise FileNotFoundError("No reading folders found")
        # Sort by date descending and get latest
        reading_folders.sort(key=lambda x: x[1], reverse=True)
        return reading_folders[0][0]

    def load_project_data(self, file_path=None):
        """Load project data from DOCX file
        Args:
            file_path (str or Path, optional): Custom path to DOCX file.
                If None, uses default path.
        """
        if file_path:
            # Convert string to Path if needed, or use as-is if already Path
            docx_path = Path(file_path) if isinstance(file_path, str) else file_path
        else:
            # Use default path
            docx_path = self.data_path / "project_data.docx"

        # Check if file exists
        if not docx_path.exists():
            raise FileNotFoundError(f"DOCX file not found: {docx_path}")

        # Convert DOCX to text
        with open(docx_path, 'rb') as docx_file:
            result = mammoth.extract_raw_text(docx_file)
            text_content = result.value

        # Extract JSON from text (assuming JSON is in the document)
        try:
            # Look for JSON pattern in the text
            json_match = re.search(r'\{.*\}', text_content, re.DOTALL)
            if json_match:
                project_data = json.loads(json_match.group())
            else:
                # If no JSON found, try to parse the entire text
                project_data = json.loads(text_content)
        except json.JSONDecodeError as e:
            print(f"Error parsing project data: {e}")
            # Create minimal project data structure
            project_data = {
                "start_date": "2025-01-01",
                "end_date": "2025-12-31",
                "project_name": "Unknown Project"
            }
        return project_data

    def load_review_prompt(self):
        """Load the review prompt from text file"""
        prompt_path = self.prompts_path / "review_prompt.txt"
        with open(prompt_path, 'r', encoding='utf-8') as f:
            return f.read()

    def load_checkpoint_data(self, report_folder, checkpoint_type):
        """Load data for a specific checkpoint type"""
        filename = self.checkpoint_files[checkpoint_type]
        json_path = os.path.join(report_folder,filename)
        # print(f"Loading checkpoint data from: {json_path}")
        if not os.path.exists(json_path):
            print(f"Warning: {filename} not found in {report_folder}")
            return None
        with open(json_path, 'r', encoding='utf-8') as f:
            return json.load(f)

    def create_combined_prompt(self, base_prompt, project_data, checkpoint_data, checkpoint_type):
        """Create a combined prompt for DeepSeek API"""
        prompt = f"""{base_prompt}

        PROJECT INFORMATION:
        {json.dumps(project_data, indent=2)}

        CHECKPOINT TYPE: {checkpoint_type}

        CHECKPOINT READINGS DATA:
        {json.dumps(checkpoint_data, indent=2)}

        # Please analyze these monitoring checkpoint readings and provide a comprehensive review including:
        # 1. Data quality assessment
        # 2. Trends and patterns observed
        # 3. Any concerning readings or anomalies
        # 4. Recommendations for further monitoring
        # 5. Summary of findings
        # Format your response in clear sections with appropriate headings."""
        return prompt

    def call_deepseek_api(self, prompt):
        """Make API call to DeepSeek"""
        headers = {
            "Authorization": f"Bearer {self.api_key}",
            "Content-Type": "application/json"
        }

        payload = {
            "model": "deepseek-chat",
            "messages": [
                {"role": "system",
                 "content": "You are a monitoring and surveying expert analyzing construction monitoring data."},
                {"role": "user", "content": prompt}
            ],
            "temperature": 0.3,
            "max_tokens": 2000
        }

        try:
            response = requests.post(self.api_url, headers=headers, json=payload, timeout=60)
            response.raise_for_status()
            result = response.json()
            return result['choices'][0]['message']['content']
        except requests.exceptions.RequestException as e:
            print(f"API call failed: {e}")
            # Return a fallback response for testing
            return f"Analysis for checkpoint (API call failed: {str(e)})"

    class HeadingStyle:
        """Class to define heading styles"""
        def __init__(self, font_name=None, font_size=None, bold=False,
                     italic=False, color=None, alignment=None):
            self.font_name = font_name
            self.font_size = font_size
            self.bold = bold
            self.italic = italic
            self.color = color
            self.alignment = alignment
        @classmethod
        def default_style(cls, level):
            """Get default style based on heading level"""
            styles = {
                1: cls(font_name="Arial", font_size=14, bold=True, alignment=0),
                2: cls(font_name="Arial", font_size=12, bold=True, alignment=0),
                3: cls(font_name="Arial", font_size=10, bold=True, alignment=0),
                4: cls(font_name="Arial", font_size=9, bold=True, alignment=0),
                5: cls(font_name="Arial", font_size=8, bold=True, alignment=0),
            }
            return styles.get(level, cls())

    def add_heading(self, doc, text, level=1, style=None):
        """
        Add a heading using a HeadingStyle object.
        Parameters:
        -----------
        doc : Document, The document
        text : str, Heading text
        level : int, Heading level
        style : HeadingStyle or dict, optional, Style configuration
        Returns:
        --------
        heading : Paragraph
        """
        # Convert dict to HeadingStyle if needed
        if isinstance(style, dict):
            style = self.HeadingStyle(**style)
        # Use default style if none provided
        if style is None:
            style = self.HeadingStyle.default_style(level)
        # Add heading
        heading = doc.add_heading(text, level=level)
        # Apply style
        if heading.runs:
            run = heading.runs[0]
        else:
            run = heading.add_run(text)
        if style.font_name:
            run.font.name = style.font_name
        if style.font_size:
            run.font.size = Pt(style.font_size)
        run.bold = style.bold
        run.italic = style.italic
        if style.color:
            if isinstance(style.color, tuple) and len(style.color) == 3:
                run.font.color.rgb = RGBColor(*style.color)
            elif isinstance(style.color, str):
                color_hex = style.color.lstrip('#')
                rgb = tuple(int(color_hex[i:i + 2], 16) for i in (0, 2, 4))
                run.font.color.rgb = RGBColor(*rgb)
        if style.alignment is not None:
            if isinstance(style.alignment, int):
                alignments = {
                    0: WD_ALIGN_PARAGRAPH.LEFT,
                    1: WD_ALIGN_PARAGRAPH.CENTER,
                    2: WD_ALIGN_PARAGRAPH.RIGHT,
                    3: WD_ALIGN_PARAGRAPH.JUSTIFY
                }
                heading.alignment = alignments.get(style.alignment, WD_ALIGN_PARAGRAPH.LEFT)
            else:
                heading.alignment = style.alignment
        return heading

    def add_blank_lines(self, doc, n=1):
        for i in range(n): doc.add_heading('', level=3)

    def add_paragraph(self, doc, text, style='Normal'):
        """Add a paragraph to the document"""
        para = doc.add_paragraph(text, style=style)
        run = para.runs[0] if para.runs else para.add_run(text)
        run.font.name = 'Arial'  # Change font type
        run.font.size = Pt(10)  # Change font size
        run.font.bold = False
        run.font.italic = False
        run.font.color.rgb = RGBColor(0, 0, 0)  # Black color
        return para

    def build_introduction_prompt(project_data):
        prompt = f"""
        Write a concise Introduction section for a site monitoring report with these guidelines:
        PROJECT DETAILS:
        - Contract Number: {project_data.get('contrat_no', 'N/A')}
        - Project Title: {project_data.get('project_title', 'N/A')}
        - Report Name : {project_data.get('report_name', 'N/A')}
        - Reporting Period : {project_data.get('project_period', 'N/A')}
        - Contractor : {project_data.get('contractor_name', 'N/A')}
        REQUIREMENTS FOR INTRODUCTION:
        (i) A general description of the project:
            - Overview of {project_data.get('project_title', 'the project')}
            - Its purpose and location
            - Key aspects of the monitoring program
        (ii) Report Purpose:
            - This report is prepared by the contractor to review the results of the site monitoring data
            - Data obtained in the reporting period ({project_data.get('reporting_period', 'specified period')})
            - Focus on {project_data.get('monitoring_type', 'site monitoring')}
        (iii) General Review of Monitoring Data:
            - A general review of {project_data.get('num_checkpoints', 'various')} monitoring checkpoints
            - Analysis of trends in readings
            - Highlighting any abnormalities or deviations
            - Discussion of significant findings
        (iv) Report Contents:
            - Graph plots of readings collected during the reporting period
            - Summary of monitoring data for ease of reference
            - Visual representations for analysis
        Write the introduction in 1 paragraph covering all four points above.
        Use formal technical language appropriate for a site monitoring report.
        Keep it concise but comprehensive (about 200 words).
        No header "Introduction" is needed in the output, just the text.
        """
        return prompt.strip()

    def add_page_break(self, doc):
        """Add a page break"""
        doc.add_page_break()

    def add_section_break(self, doc):
        doc.add_section(WD_SECTION.NEW_PAGE)

    def add_image_to_doc(self, doc, image_path, caption=None, width=6):
        """Add an image to the document with optional caption"""
        if not Path(image_path).exists():
            print(f"Image not found: {image_path}")
            return
        # Add image
        doc.add_picture(image_path, width=Inches(width))
        # Add caption if provided
        if caption:
            para = self.add_paragraph(doc,'')
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = para.add_run(caption)
            run.bold = True
        # Add empty paragraph after image

    def add_text_to_doc(self, doc, section_no, cp_type, discussion_text, heading_level=2):
        heading = self.add_heading(doc, f'{section_no} {cp_type}', heading_level)
        heading.alignment = WD_ALIGN_PARAGRAPH.LEFT
        # Process the discussion text with markdown support
        paragraphs = self._split_into_paragraphs(discussion_text)
        for para_content in paragraphs:
            if not para_content.strip():
                continue
            # Check if this is a heading (starts with ###)
            # Handle both formats: "### **TEXT**" and "### TEXT"
            if para_content.strip().startswith('###'):
                # Extract heading text, removing both ### and any ** markers
                heading_text = para_content.replace('###', '').strip()
                # Remove ** markers if present
                if heading_text.startswith('**') and heading_text.endswith('**'):
                    heading_text = heading_text[2:-2].strip()
                # Add as subheading (level 3) with consistent styling
                sub_heading = self.add_heading(doc, heading_text, level=3)
                sub_heading.alignment = WD_ALIGN_PARAGRAPH.LEFT
                # Apply consistent formatting to all heading level 3
                for run in sub_heading.runs:
                    run.font.size = Pt(12)
                    run.font.name = 'Arial'
                    run.font.bold = True
                    # Optional: Add color for consistency
                    # run.font.color.rgb = RGBColor(31, 73, 125)  # Dark blue
                continue
            # Check if this is a bold paragraph (entire paragraph is bold but NOT a heading)
            # Only if it doesn't start with ###
            if (para_content.strip().startswith('**') and
                    para_content.strip().endswith('**') and
                    not para_content.strip().startswith('###')):
                # Create normal paragraph with bold text
                para = self.add_paragraph(doc,'')
                para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                para.paragraph_format.space_before = Pt(6)
                para.paragraph_format.space_after = Pt(6)
                para.paragraph_format.line_spacing = 1.5
                # Add bold run (remove ** markers)
                run = para.add_run(para_content.strip()[2:-2])
                run.font.size = Pt(11)
                run.font.name = 'Arial'
                run.bold = True
                continue
            # Check for numbered list items
            if re.match(r'^\d+\.\s+', para_content.strip()):
                # Handle numbered list
                self._add_numbered_list_item(doc, para_content.strip())
                continue
            # Check for bullet list items (optional enhancement)
            if re.match(r'^[-•*]\s+', para_content.strip()):
                # Handle bullet list
                self._add_bullet_list_item(doc, para_content.strip())
                continue
            # Regular paragraph with possible inline formatting
            self._add_formatted_paragraph(doc, para_content.strip())

    def _split_into_paragraphs(self, text):
        """
        Split text into paragraphs, handling different paragraph separators.
        """
        # Replace different newline combinations with a consistent marker
        text = text.replace('\r\n', '\n').replace('\r', '\n')
        # Split by double newlines (standard paragraphs)
        paragraphs = text.split('\n\n')
        # Further split if there are single newlines that should be separate paragraphs
        expanded_paragraphs = []
        for para in paragraphs:
            lines = para.strip().split('\n')
            current_group = []
            for line in lines:
                line = line.strip()
                if not line:
                    continue
                # Check if this line should start a new paragraph
                should_start_new = (
                        line.startswith('###') or
                        (line.startswith('**') and line.endswith('**') and len(
                            line.split()) <= 5) or  # Short bold lines
                        re.match(r'^\d+\.\s+', line) or
                        re.match(r'^[-•*]\s+', line)
                )
                if should_start_new:
                    # Save current group if exists
                    if current_group:
                        expanded_paragraphs.append('\n'.join(current_group))
                        current_group = []
                    # Start new group with this line
                    expanded_paragraphs.append(line)
                else:
                    # Continue current paragraph
                    current_group.append(line)
            # Add remaining group
            if current_group:
                expanded_paragraphs.append('\n'.join(current_group))
        return expanded_paragraphs

    def _add_formatted_paragraph(self, doc, text):
        """
        Add a paragraph with inline formatting (bold text with **).
        """
        para = self.add_paragraph(doc,'')
        para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        para.paragraph_format.space_before = Pt(6)
        para.paragraph_format.space_after = Pt(6)
        para.paragraph_format.line_spacing = 1.5
        # Split text by bold markers
        parts = re.split(r'(\*\*.+?\*\*)', text)
        for part in parts:
            if part.startswith('**') and part.endswith('**'):
                # Bold text
                run = para.add_run(part[2:-2])  # Remove ** markers
                run.font.size = Pt(10)
                run.font.name = 'Arial'
                run.bold = True
            elif part:
                # Regular text
                run = para.add_run(part)
                run.font.size = Pt(10)
                run.font.name = 'Arial'

    def _add_numbered_list_item(self, doc, text):
        # Create a paragraph with list number style
        para = doc.add_paragraph(style='List Number')
        para.paragraph_format.space_before = Pt(3)
        para.paragraph_format.space_after = Pt(3)
        para.paragraph_format.line_spacing = 1.5
        # Extract the number prefix and content
        match = re.match(r'^(\d+\.\s*)(.+)', text)
        if match:
            content = match.group(2)
            # Split by bold markers
            parts = re.split(r'(\*\*.+?\*\*)', content)
            for part in parts:
                if part.startswith('**') and part.endswith('**'):
                    # Bold text within list item
                    run = para.add_run(part[2:-2])
                    run.font.size = Pt(11)
                    run.font.name = 'Arial'
                    run.bold = True
                elif part:
                    # Regular text
                    run = para.add_run(part)
                    run.font.size = Pt(11)
                    run.font.name = 'Arial'
        else:
            # Fallback if pattern doesn't match
            run = para.add_run(text)
            run.font.size = Pt(11)
            run.font.name = 'Arial'

    def _add_bullet_list_item(self, doc, text):
        # Create a paragraph with list bullet style
        para = doc.add_paragraph(style='List Bullet')
        para.paragraph_format.space_before = Pt(3)
        para.paragraph_format.space_after = Pt(3)
        para.paragraph_format.line_spacing = 1.5
        # Remove bullet marker
        content = re.sub(r'^[-•*]\s+', '', text)
        # Split by bold markers
        parts = re.split(r'(\*\*.+?\*\*)', content)
        for part in parts:
            if part.startswith('**') and part.endswith('**'):
                # Bold text within list item
                run = para.add_run(part[2:-2])
                run.font.size = Pt(10)
                run.font.name = 'Arial'
                run.bold = True
            elif part:
                # Regular text
                run = para.add_run(part)
                run.font.size = Pt(10)
                run.font.name = 'Arial'

    def add_checkpoint_section(self, doc, checkpoint_type, analysis_text, plots_folder):
        """Add a complete checkpoint section to the document"""
        # Add checkpoint type as heading
        # self.add_heading(doc, checkpoint_type, level=2)
        # # Add the AI analysis
        # self.add_paragraph(doc, analysis_text)
        # Add image if exists
        image_patterns = [
            f"*{checkpoint_type.replace(' ', '_').lower()}*.png",
            f"*{checkpoint_type.replace(' ', '_').lower()}*.jpg",
            f"*{self.checkpoint_files[checkpoint_type].replace('.json', '')}*.png"
        ]
        image_added = False
        for pattern in image_patterns:
            image_files = list(plots_folder.glob(pattern))
            if image_files:
                caption = f"Figure: {checkpoint_type} Monitoring Data"
                self.add_image_to_doc(doc, str(image_files[0]), caption=caption)
                image_added = True
                break
        if not image_added:
            self.add_paragraph(doc, f"Note: Plot image for {checkpoint_type} was not found in the plots folder.",
                               style='Intense Quote')
        # Add a small space before next section
        self.add_page_break(doc)

    def generate_summary(self, project_data, all_analyses):
        """Generate a summary section"""
        summary_prompt = f"""Based on the following project data and individual checkpoint analyses, provide a comprehensive executive summary:
        PROJECT DATA:
        {json.dumps(project_data, indent=2)}
        INDIVIDUAL CHECKPOINT ANALYSES:
        {json.dumps(all_analyses, indent=2)}
        Please a summary of the report covering:
        1. An overview of the results of monitoring data in the reporting period
        2. highlight only those observations with imminent risk or very critical issues 
        3. General recommendations on following up actions but avoid repeating detailed recommendations from individual analyses
        4. Keep it concise (about 200 words).
        Format as a summary section suitable for project management."""
        return self.call_deepseek_api(summary_prompt)

    def read_json_file(self, json_file):
        with open(json_file, 'r', encoding='utf-8') as f:
            return json.load(f)

    def save_json_file(self, json_file, data):
        with open(json_file, 'w', encoding='utf-8') as f:
            json.dump(data, f, indent=4, ensure_ascii=False)

    def add_cover(self, report_folder):
        """Main method to generate blank report with cover page only"""
        # print("Generating a blank report")
        replacements_count = 0
        def replace_placeholder_smart(run, placeholder, value):
            """Smart replacement that preserves individual run formatting."""
            nonlocal replacements_count
            if placeholder in run.text:
                # Store the run's formatting
                formatting = {
                    'font_name': run.font.name,
                    'font_size': run.font.size,
                    'bold': run.font.bold,
                    'italic': run.font.italic,
                    'underline': run.font.underline,
                    'color': run.font.color
                }
                # Replace the text
                run.text = run.text.replace(placeholder, value)
                replacements_count += 1
                # Reapply formatting
                if formatting['font_name']:
                    run.font.name = formatting['font_name']
                if formatting['font_size']:
                    run.font.size = formatting['font_size']
                if formatting['bold'] is not None:
                    run.font.bold = formatting['bold']
                if formatting['italic'] is not None:
                    run.font.italic = formatting['italic']
                if formatting['underline'] is not None:
                    run.font.underline = formatting['underline']
                if formatting['color'] and hasattr(formatting['color'], 'rgb'):
                    run.font.color.rgb = formatting['color'].rgb
                return True
            return False

        def process_paragraph(paragraph):
            """Process a single paragraph for placeholders."""
            nonlocal replacements_count
            # Find all placeholders in this paragraph
            placeholders = re.findall(r'\{(\w+)\}', paragraph.text)
            extended_project_data = project_data.copy()
            extended_project_data['left_header'] = extended_project_data['contractor_name']
            extended_project_data['center_header'] = ''
            extended_project_data['right_header'] = extended_project_data['report_name']

            for placeholder_name in placeholders:
                if placeholder_name in extended_project_data:
                    value = str(extended_project_data[placeholder_name])
                    placeholder = f'{{{placeholder_name}}}'
                    # First try to replace in individual runs
                    replaced = False
                    for run in paragraph.runs:
                        if replace_placeholder_smart(run, placeholder, value):
                            replaced = True
                            break

                    # If placeholder spans multiple runs or not found in runs,
                    # do a paragraph-level replacement but preserve style
                    if not replaced and placeholder in paragraph.text:
                        # Store paragraph style
                        style = paragraph.style
                        paragraph_alignment = paragraph.alignment

                        # Store first run's formatting as fallback
                        if paragraph.runs:
                            first_run = paragraph.runs[0]
                            font_name = first_run.font.name
                            font_size = first_run.font.size
                        else:
                            font_name = None
                            font_size = None
                        # Replace text
                        paragraph.text = paragraph.text.replace(placeholder, value)
                        replacements_count += 1
                        # Reapply style and alignment
                        paragraph.style = style
                        paragraph.alignment = paragraph_alignment
                        # Try to reapply font formatting
                        if font_name or font_size:
                            for run in paragraph.runs:
                                if font_name:
                                    run.font.name = font_name
                                if font_size:
                                    run.font.size = font_size
        review_report_file = os.path.join(report_folder, 'review_report.docx')
        readings = self.read_json_file(os.path.join(report_folder, 'readings.json'))
        project_data = readings
        shutil.copyfile(self.template_file, review_report_file)
        doc = docx.Document(review_report_file)
        # Process all paragraphs
        for paragraph in doc.paragraphs:
            process_paragraph(paragraph)
        # Process tables
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        process_paragraph(paragraph)
        # Process headers and footers
        for section in doc.sections:
            for paragraph in section.header.paragraphs:
                process_paragraph(paragraph)
            for paragraph in section.footer.paragraphs:
                process_paragraph(paragraph)
        print('REPORT COVER PAGE ADDED')
        return doc

    def process_all_checkpoints(self, doc, report_folder, toc_section_mark, section_no=4.0):
        project_data = self.extract_project_data(os.path.join(report_folder,'readings.json'))
        base_prompt = self.load_review_prompt()
        # Load or create report document
        report_docx_path = os.path.join(report_folder, 'review_report.docx')
        self.add_heading(doc, f'{section_no:.1f} MONITORING CHECKPOINT REVIEW', level=1)
        toc_section_mark['MONITORING CHECKPOINT REVIEW'] = f'{section_no:.1f}'
        all_analyses = {}
        sec_no = section_no
        for checkpoint_type, filename in self.checkpoint_files.items():
            checkpoint_data = self.load_checkpoint_data(report_folder, checkpoint_type)
            if not checkpoint_data:
                print(f"Skipping {checkpoint_type} - no data found")
                all_analyses[checkpoint_type] = "No data available"
                continue
            else: # increase the section number if only the type of checkpoint existed
                sec_no += 0.1
                sub_section_no_str = f'{sec_no:.1f}'
            # Create combined prompt and call API
            combined_prompt = self.create_combined_prompt(base_prompt, project_data, checkpoint_data, checkpoint_type)
            analysis_text = self.call_deepseek_api(combined_prompt)
            all_analyses[checkpoint_type] = analysis_text
            self.add_text_to_doc(doc, sub_section_no_str, checkpoint_type, analysis_text, heading_level = 3)
            plots_folder = Path(os.path.join(report_folder,"data-plots"))
            self.add_checkpoint_section(doc, checkpoint_type, analysis_text, plots_folder)
            doc.save(report_docx_path)
            print(f'REPORT {checkpoint_type} Section ADDED')
            toc_section_mark[checkpoint_type] = sub_section_no_str

        # Add summary section
        print("\nGENERATING SUMMARY OF REPORT...")
        summary_text = self.generate_summary(project_data, all_analyses)
        self.add_text_to_doc(doc, f'{section_no+1:.1f}', 'SUMMARY', summary_text, heading_level=1)
        toc_section_mark['SUMMARY'] = f'{section_no+1:.1f}'
        return doc, toc_section_mark

    def add_TOC(self, doc):
        self.add_section_break(doc)
        heading = self.add_heading(doc, 'TABLE OF CONTENTS', level=1)
        title = doc.add_paragraph()
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        title_run = title.add_run("")  # TABLE OF CONTENTS
        title_run.font.size = Pt(12)
        title_run.font.bold = True
        for i in range(1, 22):
            p = doc.add_paragraph()
            # Clear any existing tab stops
            p.paragraph_format.tab_stops.clear_all()
            # Add a right-aligned tab stop at 6.5 inches (right margin)
            p.paragraph_format.tab_stops.add_tab_stop(Inches(6.5), WD_ALIGN_PARAGRAPH.RIGHT)
            # Add section name
            section_run = p.add_run(f"{{section_{i}}}")
            section_run.font.size = Pt(12)
            # Add tab character - this will align to the right tab stop
            p.add_run("\t")
            # Add page number - it will be right-aligned at the tab stop
            page_run = p.add_run(f"{{page_{i}}}")
            page_run.font.size = Pt(12)
            page_run.font.bold = True
        # heading.alignment = WD_ALIGN_PARAGRAPH.LEFT
        # # doc.save(report_docx_path)
        # print('REPORT TABLE OF CONTENTS ADDED')
        return doc


    def extract_project_data(self, reading_json_file):
        """Extract project data from readings JSON file"""
        project_data = {}
        with open(reading_json_file, 'r', encoding='utf-8') as f:
            readings_data = json.load(f)
        for key, value in readings_data.items():
            if key != 'data': project_data[key] = value
        return project_data

    def build_intro_prompt(self, project_data):
        prompt = f"""
        Write a concise Introduction section for a site monitoring report with these guidelines:
        PROJECT DETAILS:
        - Contract Number: {project_data.get('contrat_no', 'N/A')}
        - Project Title: {project_data.get('project_name', 'N/A')}
        - Report Name : {project_data.get('report_name', 'N/A')}
        - Reporting Period : {project_data.get('reporting_period', 'N/A')}
        - Contractor : {project_data.get('contractor_name', 'N/A')}

        REQUIREMENTS FOR INTRODUCTION:

        (i) A general description of the project:
            - Overview of {project_data.get('project_name', 'the project')}
            - Its purpose and location
            - Key aspects of the monitoring program

        (ii) Report Purpose:
            - This report is prepared by the contractor to review the results of the site monitoring data
            - Data obtained in the reporting period ({project_data.get('reporting_period', 'specified period')})
            - Focus on {project_data.get('monitoring_type', 'site monitoring')}

        (iii) General Review of Monitoring Data:
            - A general review of {project_data.get('nof_checkpoints', 'various')} monitoring checkpoints
            - Analysis of trends in readings
            - Highlighting any abnormalities or deviations
            - Discussion of significant findings

        (iv) Report Contents:
            - Graph plots of readings collected during the reporting period
            - Summary of monitoring data for ease of reference
            - Visual representations for analysis

        Write the introduction in 1 paragraph covering all four points above.
        Use formal technical language appropriate for a site monitoring report.
        Keep it concise but comprehensive (about 200 words).
        No header "Introduction" is needed in the output, just the text.
        """
        return prompt.strip()

    def add_intro(self, doc, report_folder, toc_section_mark, section_no=1.0):
        self.add_section_break(doc)
        project_data = self.extract_project_data(os.path.join(report_folder, 'readings.json'))
        prompt = self.build_intro_prompt(project_data)
        introduction_text = self.call_deepseek_api(prompt)
        heading = self.add_heading(doc,f'{section_no:.1f} INTRODUCTION', level=1)
        heading.alignment = WD_ALIGN_PARAGRAPH.LEFT
        self.add_blank_lines(doc, 1)
        paragraphs = introduction_text.split('\n\n')
        for para_text in paragraphs:
            if para_text.strip():  # Skip empty paragraphs
                para = doc.add_paragraph(para_text.strip())
                # Format paragraph
                para.paragraph_format.space_before = Pt(6)
                para.paragraph_format.space_after = Pt(6)
                para.paragraph_format.line_spacing = 1.5
                para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                # Set font
                for run in para.runs:
                    run.font.size = Pt(10)
                    run.font.name = 'Arial'
        print('REPORT INTRODUCTION ADDED')
        toc_section_mark['INTRODUCTION'] = str(section_no)
        return doc, toc_section_mark, section_no+1

    def add_site_plans(self, doc, report_folder, toc_section_mark, section_no, add_descriptions=False):
        self.add_page_break(doc)
        heading = self.add_heading(doc, f'{section_no:.1f} SITE PLANS', level=1)
        self.add_blank_lines(doc,3)
        heading.alignment = WD_ALIGN_PARAGRAPH.LEFT
        max_width_cm=12
        spacing_cm=1
        site_plans_folder = os.path.join(report_folder,'site-plans')
        if not os.path.isdir(site_plans_folder):
            print(f"site-plans folder does not exist: {site_plans_folder}")
            return doc, section_no # as there is no site plans provided, no need to increase the section_no
        image_files = []
        folder_path = Path(site_plans_folder)
        for ext in ['.png', '.jpg', '.jpeg', '.webp']:
            image_files.extend(folder_path.glob(f'*{ext}'))
        image_files.sort(key=lambda x: x.name.lower())
        if not image_files:  # if there is no image files in the images_folder, return to the original doc
            print("No site plans are added!")
            return doc
        # Add each image with flexible placement
        for i, img_path in enumerate(image_files):
            # print(f"Adding {i + 1}/{len(image_files)}: {img_path.name}")
            with Image.open(img_path) as img:
                # Calculate proportional height
                original_width, original_height = img.size
                aspect_ratio = original_height / original_width
                # Calculate width (not exceeding max width)
                width_cm = min(max_width_cm, 15)  # Cap at 15cm
                height_cm = width_cm * aspect_ratio
                # Convert to RGB if needed
                if img.mode != 'RGB':
                    img = img.convert('RGB')
                # Save to bytes
                img_bytes = io.BytesIO()
                img.save(img_bytes, format='PNG')
                img_bytes.seek(0)
                # Add to document
                paragraph = doc.add_paragraph()
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                run = paragraph.add_run()
                run.add_picture(img_bytes, width=Cm(width_cm))
                # Add caption/description
                if add_descriptions:
                    caption = doc.add_paragraph()
                    caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    # File info
                    info_text = f"Image {i + 1}: {img_path.name} | "
                    info_text += f"Size: {original_width}x{original_height} | "
                    info_text += f"Format: {img.format if hasattr(img, 'format') else 'N/A'}"
                    caption_run = caption.add_run(info_text)
                    caption_run.font.size = Pt(9)
                    caption_run.font.color.rgb = RGBColor(120, 120, 120)
                else:
                    # Simple filename caption
                    caption = doc.add_paragraph(img_path.name)
                    caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    caption.runs[0].font.size = Pt(10)
                # Add spacing
                spacing_paragraph = doc.add_paragraph()
                spacing_paragraph.paragraph_format.space_after = Pt(spacing_cm * 28.35)  # Convert cm to points
        # doc.save(report_docx_path)
        print('REPORT SITE PLANS ADDED')
        toc_section_mark['SITE PLANS']=str(section_no)
        return doc, toc_section_mark, section_no+1

    def add_site_photos(self, doc, report_folder, toc_section_mark, section_no, add_descriptions=False,
                                 max_images_per_page=None, min_page_height_cm=25):
        # First, add page break and initial heading
        self.add_page_break(doc)
        # Initial heading
        heading_text = f'{section_no:.1f} SITE PHOTOGRAPHS'
        heading = self.add_heading(doc, heading_text, level=1)
        self.add_blank_lines(doc, 1)
        heading.alignment = WD_ALIGN_PARAGRAPH.LEFT

        # Parameters
        max_width_cm = 10
        spacing_cm = 0.25

        # Page dimensions (A4: 29.7cm height, minus margins)
        page_height_cm = 29.7
        top_margin_cm = 2.54  # 1 inch
        bottom_margin_cm = 2.54  # 1 inch
        usable_height_cm = page_height_cm - top_margin_cm - bottom_margin_cm

        # Track current vertical position on page
        current_height_cm = 3.0  # Initial heading takes about 3cm

        site_photos_folder = os.path.join(report_folder,'site-photos')
        if not os.path.isdir(site_photos_folder):
            print(f"site-photos folder does not exist: {site_photos_folder}")
            return doc, toc_section_mark, section_no
        # Get image files
        image_files = []
        folder_path = Path(site_photos_folder)
        for ext in ['.png', '.jpg', '.jpeg', '.webp']:
            image_files.extend(folder_path.glob(f'*{ext}'))
        image_files.sort(key=lambda x: x.name.lower())
        if not image_files:
            print("No site photos are added!")
            return doc, toc_section_mark, section_no
        page_number = 1
        images_added = 0
        for i, img_path in enumerate(image_files):
            print(f"Adding {i + 1}/{len(image_files)}: {img_path.name}")
            # Get image dimensions to calculate height
            with Image.open(img_path) as img:
                original_width, original_height = img.size
                aspect_ratio = original_height / original_width
                width_cm = min(max_width_cm, 15)
                image_height_cm = width_cm * aspect_ratio

                # Estimate total height for this image block (image + caption + spacing)
                caption_height_cm = 0.8  # Approximate caption height
                spacing_height_cm = spacing_cm
                total_block_height_cm = image_height_cm + caption_height_cm + spacing_height_cm

                # Check if we need a new page
                if (current_height_cm + total_block_height_cm) > usable_height_cm and images_added > 0:
                    # Add page break
                    self.add_page_break(doc)

                    # Add continuation heading
                    cont_heading = doc.add_heading(f'{section_no:.1f} SITE PHOTOGRAPHS (Cont\'d)', level=1)
                    cont_heading.alignment = WD_ALIGN_PARAGRAPH.LEFT
                    self.add_blank_lines(doc, 1)

                    # Reset height counter
                    current_height_cm = 3.0  # Heading height
                    page_number += 1

                # Re-open image for processing
                with Image.open(img_path) as img:
                    # Convert to RGB if needed
                    if img.mode != 'RGB':
                        img = img.convert('RGB')

                    # Save to bytes
                    img_bytes = io.BytesIO()
                    img.save(img_bytes, format='PNG')
                    img_bytes.seek(0)

                    # Add to document
                    paragraph = doc.add_paragraph()
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    run = paragraph.add_run()
                    run.add_picture(img_bytes, width=Cm(width_cm))

                    # Add caption/description
                    if add_descriptions:
                        caption = doc.add_paragraph()
                        caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        info_text = f"Image {i + 1}: {img_path.name} | "
                        info_text += f"Size: {original_width}x{original_height} | "
                        info_text += f"Format: {img.format if hasattr(img, 'format') else 'N/A'}"
                        caption_run = caption.add_run(info_text)
                        caption_run.font.size = Pt(9)
                        caption_run.font.color.rgb = RGBColor(120, 120, 120)
                    else:
                        # Simple filename caption
                        caption = doc.add_paragraph(img_path.name)
                        caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        caption.runs[0].font.size = Pt(10)

                    # Add spacing
                    spacing_paragraph = doc.add_paragraph()
                    spacing_paragraph.paragraph_format.space_after = Pt(spacing_cm * 28.35)

                    # Update height counter
                    current_height_cm += total_block_height_cm
                    images_added += 1

        print(f'REPORT SITE PHOTOS ADDED ({page_number} pages)')
        toc_section_mark['SITE PHOTOGRAPHS'] = str(section_no)

        return doc, toc_section_mark, section_no + 1

    def add_reading_tables(self, doc, report_folder, toc_section_mark, checkpoints_per_table,
                           include_changes: bool = True,
                           include_summary: bool = True,
                           row_height_cm: float = 0.8,  # Default row height in cm
                           font_size: int = 9,  # Default font size in points
                           prevent_text_wrap: bool = True):  # Prevent text wrapping

        basic_setting = self.read_json_file(self.setting_file)
        # variations = self.read_json_file(self.parameter_file)

        report_folder = Path(report_folder)
        project_data = self.extract_project_data(os.path.join(report_folder, 'readings.json'))
        report_docx_path = Path(os.path.join(report_folder, 'review_report.docx'))
        list_of_checkpoints_available = []
        for checkpoint_type, filename in self.checkpoint_files.items():
            checkpoint_data = self.load_checkpoint_data(report_folder, checkpoint_type)
            if checkpoint_data:
                list_of_checkpoints_available.append(checkpoint_type)
        toc_section_mark = self.add_appendix_page(doc, toc_section_mark, list_of_checkpoints_available)
        # Store all checkpoints for summary
        all_checkpoints = {}
        appendix_letter = 'A'
        checkpoint_type_count = 1
        for checkpoint_type, filename in self.checkpoint_files.items():
            print(f"\nProcessing {checkpoint_type}...")
            checkpoint_data = self.load_checkpoint_data(report_folder, checkpoint_type)
            print(f'Loaded data for {checkpoint_type}')
            # Skip if no data
            if not checkpoint_data:
                print(f"No data for {checkpoint_type}, skipping...")
                continue
            if checkpoint_type:
                reading_str = f'{checkpoint_type[:-len("CHECKPOINT")]}READINGS'
                self.add_heading(doc, f'APPENDIX {appendix_letter} - {reading_str}', 2)
                self.add_blank_lines(doc, 1)
                appendix_letter = chr(ord(appendix_letter) + 1)
            # Prepare data for this checkpoint type
            checkpoint_list = []
            checkpoint_readings = {}
            threshold_values = {}
            dates_set = set()
            # Collect data
            header_data = {}
            for checkpoint_id, checkpoint_info in checkpoint_data.items():
                print(f'checkpoint id: {checkpoint_id}')
                # Store for summary
                all_checkpoints[checkpoint_id] = checkpoint_info
                checkpoint_list.append({'id': checkpoint_id, 'info': checkpoint_info})

                readings = checkpoint_info.get('readings', {})

                header_data[checkpoint_id]={}
                header_data[checkpoint_id]['initial_reading'] = str(checkpoint_info['initial_reading'])
                header_data[checkpoint_id]['preset_change'] = str(checkpoint_info['preset_change'])
                u1 = str(checkpoint_info['units']['reading'])
                u2 = str(checkpoint_info['units']['change'])
                u3 = str(checkpoint_info['units']['3A'])
                header_data[checkpoint_id]['units'] = (u1,u2,u3)
                a1 = str(checkpoint_info['3A_values']['Alert'])
                a2 = str(checkpoint_info['3A_values']['Alarm'])
                a3 = str(checkpoint_info['3A_values']['Action'])
                header_data[checkpoint_id]['AAA'] = (a1,a2,a3)
                threshold_values[checkpoint_id] = {
                                                    'Alert':checkpoint_info['3A_values']['Alert'],
                                                    'Alarm':checkpoint_info['3A_values']['Alarm'],
                                                    'Action':checkpoint_info['3A_values']['Action']
                                                    }
                remarks = ''
                remarks += f'Remarks:\n'
                for key, value in checkpoint_info['sign_notation'].items():
                    remarks += f'{key} : {value}\n'

                # Process readings
                checkpoint_readings[checkpoint_id] = {}
                for date_str, reading_data in readings.items():
                    dates_set.add(date_str)
                    current = 0
                    # Search for reading value key
                    for key in reading_data.keys():
                        if 'change' in key:
                            current = reading_data.get(key, 0)
                            break
                    if include_changes:
                        checkpoint_readings[checkpoint_id][date_str] = current
                    # else:
                    #     checkpoint_readings[checkpoint_id][date_str] = current
            # Sort dates
            sorted_dates = sorted(list(dates_set),
                                  key=lambda x: datetime.strptime(x, '%Y-%m-%d')) if dates_set else []
            if not sorted_dates:
                print(f"No readings for {checkpoint_type}, skipping tables...")
                continue
            # Calculate number of tables needed
            total_checkpoints = len(checkpoint_list)
            num_tables = math.ceil(total_checkpoints / checkpoints_per_table)
            # Calculate optimal column widths for this checkpoint type
            # We'll calculate based on the maximum content length
            column_widths = self._calculate_table_widths_advanced(
                checkpoint_list, sorted_dates, checkpoint_readings,
                include_changes, checkpoints_per_table
            )
            # Create tables
            for table_num in range(num_tables):
                start_idx = table_num * checkpoints_per_table
                end_idx = min(start_idx + checkpoints_per_table, total_checkpoints)
                table_checkpoints = checkpoint_list[start_idx:end_idx]
                # Add subheading for multi-table groups
                if num_tables > 1:
                    doc.add_heading(f"Part {table_num + 1} of {num_tables}", 2)

                # Create table
                num_rows = len(sorted_dates) + 2 + 5  # +2 for headers +3 for AAA
                num_cols = len(table_checkpoints) + 1  # +1 for date column

                table = doc.add_table(rows=num_rows, cols=num_cols)
                table.style = 'Table Grid'
                table.autofit = False
                table.allow_autofit = False  # Critical: disables autofit behavior

                # Set column widths - use pre-calculated widths for consistency
                # Date column (first column)
                date_col_width_emus = int(column_widths['date'] * 914400)
                data_col_width_emus = int(column_widths['data'] * 914400)

                # Apply widths
                for col_idx, col in enumerate(table.columns):
                    target_width = date_col_width_emus if col_idx == 0 else data_col_width_emus
                    col.width = target_width

                # Critical: Set EVERY cell width in each column
                for col_idx, col in enumerate(table.columns):
                    target_width = date_col_width_emus if col_idx == 0 else data_col_width_emus
                    for cell in col.cells:
                        cell.width = target_width

                # NEW: Set row heights
                self._set_table_row_height(table, row_height_cm)

                # Prevent text wrapping if requested
                if prevent_text_wrap:
                    self._prevent_text_wrapping(table)

                # Fill headers with controlled font size
                self._fill_table_headers(table, table_checkpoints, header_data, include_changes, font_size)

                # Fill data rows with controlled font size
                self._fill_table_data(table, sorted_dates, table_checkpoints, checkpoint_readings, threshold_values,
                                      include_changes, font_size)

                # Add note with controlled font size
                self._add_table_note(doc, include_changes, remarks, font_size)

                # Add space between tables
                if table_num < num_tables - 1:
                    doc.add_paragraph()

            # Add page break between checkpoint types
            if checkpoint_type_count < len(list_of_checkpoints_available):
                doc.add_page_break()
                checkpoint_type_count += 1

        # Add summary table if requested (with row height and font size controls)
        if include_summary and all_checkpoints:
            self._add_summary_table(doc, all_checkpoints, row_height_cm, font_size, prevent_text_wrap)

        # doc.save(report_docx_path)
        print(f"\nREPORT APPENDICES (SUMMARY TABLES OF READINGS)")
        print(f"\nSITE MONITORING REPORT HAS BEEN SAVED TO: {report_docx_path}")
        return doc, toc_section_mark

    def _set_table_row_height(self, table, row_height_cm):
        """Set the height for all rows in the table"""
        from docx.shared import Cm

        for row in table.rows:
            row.height = Cm(row_height_cm)
            # Ensure row height is exact (not "at least")
            tr = row._tr
            trPr = tr.get_or_add_trPr()
            # Remove any existing height settings
            for child in trPr:
                if child.tag.endswith('trHeight'):
                    trPr.remove(child)
            # Add exact height
            from docx.oxml import parse_xml
            trHeight = parse_xml(r'<w:trHeight {} w:val="{}" w:hRule="exact"/>'.format(
                'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
                int(row_height_cm * 567)  # Convert cm to twentieths of a point (1 cm = 567 twips)
            ))
            trPr.append(trHeight)

    def _prevent_text_wrapping(self, table):
        """Prevent text wrapping in table cells by setting noWrap property"""
        for row in table.rows:
            for cell in row.cells:
                tcPr = cell._tc.get_or_add_tcPr()
                # Add noWrap element
                noWrap = OxmlElement('w:noWrap')
                noWrap.set(qn('w:val'), 'true')
                tcPr.append(noWrap)

    def _calculate_column_widths_no_wrap(self, checkpoint_list, sorted_dates, checkpoint_readings,
                                         include_changes, checkpoints_per_table, font_size=9):
        """
        Calculate column widths to prevent text wrapping.
        More accurate calculation based on actual character widths.
        """
        # Character width estimates for different fonts at different sizes
        # Calibri approximate widths in inches per character at various point sizes
        font_widths = {
            8: 0.072,
            9: 0.081,
            10: 0.090,
            11: 0.099,
            12: 0.108
        }

        char_width_inch = font_widths.get(font_size, 0.081)  # Default to 9pt

        # Calculate maximum content widths
        max_date_width = 0
        max_checkpoint_width = 0
        max_data_width = 0

        # Find longest date string
        for date_str in sorted_dates:
            max_date_width = max(max_date_width, len(date_str))

        # Find longest checkpoint ID
        for checkpoint in checkpoint_list:
            max_checkpoint_width = max(max_checkpoint_width, len(checkpoint['id']))

        # Find longest data value
        for checkpoint in checkpoint_list:
            checkpoint_id = checkpoint['id']
            readings = checkpoint_readings[checkpoint_id]
            for date_str in sorted_dates:
                value = readings.get(date_str)
                if value is not None:
                    if include_changes:
                        text = f"{value:+.3f}"
                    else:
                        text = f"{value:.3f}"
                    max_data_width = max(max_data_width, len(text))

        # Add padding (2 characters for borders/spacing)
        date_width_inch = (max_date_width + 2) * char_width_inch
        checkpoint_width_inch = (max_checkpoint_width + 2) * char_width_inch
        data_width_inch = (max_data_width + 2) * char_width_inch

        # Use the maximum of checkpoint ID and data value widths
        data_col_width = max(checkpoint_width_inch, data_width_inch)

        # Ensure minimum widths
        date_width_inch = max(date_width_inch, 1.0)  # Minimum 1.0 inch for date
        data_col_width = max(data_col_width, 0.8)  # Minimum 0.8 inch for data

        # Check if table fits on page (A4 width ~6.5 inches with margins)
        max_checkpoints_in_table = min(len(checkpoint_list), checkpoints_per_table)
        required_width = date_width_inch + (max_checkpoints_in_table * data_col_width)

        if required_width > 6.5:  # Exceeds A4 width
            # Reduce data column width proportionally
            data_col_width = (6.5 - date_width_inch) / max_checkpoints_in_table
            data_col_width = max(data_col_width, 0.6)  # Ensure minimum

        return {
            'date': date_width_inch,
            'data': data_col_width
        }


    def _fill_table_headers(self, table, checkpoints, header_data, include_changes, font_size=9):
        """Fill table headers with checkpoint IDs and units."""
        from docx.shared import Pt

        # First header row
        header_cells = table.rows[0].cells
        header_cells[0].text = "Date"
        # ADD THIS: Apply font size to the "Date" cell too
        for run in header_cells[0].paragraphs[0].runs:
            run.font.size = Pt(font_size)
            run.bold = True

        for idx, checkpoint in enumerate(checkpoints, 1):
            cell = header_cells[idx]
            cell.text = checkpoint['id']
            paragraph = cell.paragraphs[0]
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            # Apply font size
            for run in paragraph.runs:
                run.font.size = Pt(font_size)
                run.bold = True
            self._apply_cell_shading(cell, "D9E1F2")

        # Second header row
        a1_cells = table.rows[1].cells
        a1_cells[0].text = 'Alert Value'
        # ADD THIS: Apply font size to the "Alert Value" cell
        for run in a1_cells[0].paragraphs[0].runs:
            run.font.size = Pt(font_size)
        for idx, checkpoint in enumerate(checkpoints, 1):
            cell = a1_cells[idx]
            v = header_data[checkpoint['id']]['AAA'][0]
            u = header_data[checkpoint['id']]['units'][2]
            cell.text = f'{v} {u}'
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            # Apply font size
            for run in cell.paragraphs[0].runs:
                run.font.size = Pt(font_size)
            self._apply_cell_shading(cell, "F0F0F0")

        # Third header row
        a2_cells = table.rows[2].cells
        a2_cells[0].text = 'Alarm Value'
        # ADD THIS: Apply font size to the "Alarm Value" cell
        for run in a2_cells[0].paragraphs[0].runs:
            run.font.size = Pt(font_size)
        for idx, checkpoint in enumerate(checkpoints, 1):
            cell = a2_cells[idx]
            v = header_data[checkpoint['id']]['AAA'][1]
            u = header_data[checkpoint['id']]['units'][2]
            cell.text = f'{v} {u}'
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            # Apply font size
            for run in cell.paragraphs[0].runs:
                run.font.size = Pt(font_size)
            self._apply_cell_shading(cell, "F0F0F0")

        # Fourth header row
        a3_cells = table.rows[3].cells
        a3_cells[0].text = 'Action Value'
        # ADD THIS: Apply font size to the "Action Value" cell
        for run in a3_cells[0].paragraphs[0].runs:
            run.font.size = Pt(font_size)
        for idx, checkpoint in enumerate(checkpoints, 1):
            cell = a3_cells[idx]
            v = header_data[checkpoint['id']]['AAA'][2]
            u = header_data[checkpoint['id']]['units'][2]
            cell.text = f'{v} {u}'
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            # Apply font size
            for run in cell.paragraphs[0].runs:
                run.font.size = Pt(font_size)
            self._apply_cell_shading(cell, "F0F0F0")

        # Fifth header row
        a3_cells = table.rows[4].cells
        a3_cells[0].text = 'Initial Value'
        # ADD THIS: Apply font size to the "Action Value" cell
        for run in a3_cells[0].paragraphs[0].runs:
            run.font.size = Pt(font_size)
        for idx, checkpoint in enumerate(checkpoints, 1):
            cell = a3_cells[idx]
            v = header_data[checkpoint['id']]['initial_reading']
            u = header_data[checkpoint['id']]['units'][0]
            cell.text = f'{v} {u}'
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            # Apply font size
            for run in cell.paragraphs[0].runs:
                run.font.size = Pt(font_size)
            self._apply_cell_shading(cell, "F0F0F0")

        # sixth header row
        a3_cells = table.rows[5].cells
        a3_cells[0].text = 'Pre-exist Δ'
        # ADD THIS: Apply font size to the "Action Value" cell
        for run in a3_cells[0].paragraphs[0].runs:
            run.font.size = Pt(font_size)
        for idx, checkpoint in enumerate(checkpoints, 1):
            cell = a3_cells[idx]
            v = header_data[checkpoint['id']]['preset_change']
            u = header_data[checkpoint['id']]['units'][1]
            cell.text = f'{v} {u}'
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            # Apply font size
            for run in cell.paragraphs[0].runs:
                run.font.size = Pt(font_size)
            self._apply_cell_shading(cell, "F0F0F0")

        # seventh header row
        subheader_cells = table.rows[6].cells
        subheader_cells[0].text = "Date" if include_changes else " "
        # ADD THIS: Apply font size to the "changes"/"Level" cell
        for run in subheader_cells[0].paragraphs[0].runs:
            run.font.size = Pt(font_size)
        for idx in range(1, len(checkpoints) + 1):
            cell = subheader_cells[idx]
            u = header_data[checkpoints[idx - 1]['id']]['units'][1]
            st = f"{u}"
            cell.text = f"Δ ({st})" if include_changes else " "
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            # Apply font size
            for run in cell.paragraphs[0].runs:
                run.font.size = Pt(font_size)
            self._apply_cell_shading(cell, "E2EFDA")

    def _calculate_column_widths(self, checkpoint_list, sorted_dates, checkpoint_readings,
                                 include_changes, checkpoints_per_table):
        """
        Calculate optimal column widths for tables.

        Returns:
            Dictionary with 'date' and 'data' column widths in inches
        """
        # Calculate maximum content lengths
        max_date_width = 0
        max_checkpoint_id_width = 0
        max_data_width = 0

        # Find longest date string (formatted as "YYYY-MM-DD")
        for date_str in sorted_dates:
            max_date_width = max(max_date_width, len(date_str))

        # Find longest checkpoint ID
        for checkpoint in checkpoint_list:
            max_checkpoint_id_width = max(max_checkpoint_id_width, len(checkpoint['id']))

        # Find longest data value (reading or change)
        for checkpoint in checkpoint_list:
            checkpoint_id = checkpoint['id']
            readings = checkpoint_readings[checkpoint_id]
            for date_str in sorted_dates:
                value = readings.get(date_str)
                if value is not None:
                    if include_changes:
                        text = f"{value:+.3f}"
                    else:
                        text = f"{value:.3f}"
                    max_data_width = max(max_data_width, len(text))
                else:
                    max_data_width = max(max_data_width, 3)  # "N/A"

        # Add padding for readability
        date_padding = 2
        id_padding = 3
        data_padding = 2

        # Convert character count to approximate inches
        # Approx: 1 character = 0.1 inch in typical table font (Calibri 10)
        char_to_inch = 0.1

        # Calculate widths in inches
        date_width_inches = max((max_date_width + date_padding) * char_to_inch, 1.0)  # Minimum 1 inch
        checkpoint_id_width_inches = max((max_checkpoint_id_width + id_padding) * char_to_inch, 0.8)  # Minimum 0.8 inch
        data_width_inches = max((max_data_width + data_padding) * char_to_inch, 0.7)  # Minimum 0.7 inch

        # The actual column width should be the maximum of checkpoint ID and data value widths
        data_col_width = max(checkpoint_id_width_inches, data_width_inches)

        # Ensure total width doesn't exceed A4 width (6.5 inches for margins)
        total_available_width = 6.5  # Inches for A4 with margins

        # Calculate how many checkpoints we can fit in first table
        max_checkpoints_in_first_table = min(len(checkpoint_list), checkpoints_per_table)

        # Calculate required width for first table
        required_width = date_width_inches + (max_checkpoints_in_first_table * data_col_width)

        # If required width exceeds available width, adjust data column width
        if required_width > total_available_width:
            # Reduce data column width proportionally
            data_col_width = (total_available_width - date_width_inches) / max_checkpoints_in_first_table
            # Ensure minimum width
            data_col_width = max(data_col_width, 0.6)  # Minimum 0.6 inch

        return {
            'date': date_width_inches,
            'data': data_col_width
        }

    def _add_summary_table(self, doc, all_checkpoints):
        """Add summary table of all checkpoints."""
        doc.add_page_break()
        doc.add_heading('SUMMARY OF MONITORING CHECKPOINTS', 1)

        # Create table
        num_rows = len(all_checkpoints) + 1
        table = doc.add_table(rows=num_rows, cols=7)
        table.style = 'Table Grid'

        # Calculate optimal column widths for summary table
        col_widths_inches = self._calculate_summary_column_widths(all_checkpoints)

        # Apply widths
        for idx, col in enumerate(table.columns):
            col.width = int(col_widths_inches[idx] * 914400)  # Convert inches to EMUs

        # Headers
        headers = ['Checkpoint ID', 'Type', 'Easting (m)', 'Northing (m)',
                   'Installed On', 'Initial (mPD)', '3A Limits']

        header_cells = table.rows[0].cells
        for i, header in enumerate(headers):
            cell = header_cells[i]
            cell.text = header
            cell.paragraphs[0].runs[0].bold = True
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            self._apply_cell_shading(cell, "D9E1F2")

        # Fill data
        sorted_checkpoints = sorted(all_checkpoints.items())
        for row_idx, (checkpoint_id, info) in enumerate(sorted_checkpoints, 1):
            cells = table.rows[row_idx].cells

            # Basic info
            cells[0].text = checkpoint_id
            cells[1].text = info.get('type', 'N/A')
            cells[2].text = str(info.get('easting(m)', 'N/A'))
            cells[3].text = str(info.get('northing(m)', 'N/A'))
            cells[4].text = info.get('installed_on', 'N/A')

            # Initial reading - find the correct key
            initial = 'N/A'
            for key in info.keys():
                if 'initial_reading' in key:
                    initial = info.get(key, 'N/A')
                    break

            if isinstance(initial, (int, float)):
                cells[5].text = f"{initial:.3f}"
            else:
                cells[5].text = str(initial)

            # 3A limits - find the correct key
            threeA = {}
            for key in info.keys():
                if '3A' in key:
                    threeA = info.get(key, {})
                    break

            a1 = threeA.get('A1', 0)
            a2 = threeA.get('A2', 0)
            a3 = threeA.get('A3', 0)
            cells[6].text = f"A1={a1:.3f}, A2={a2:.3f}, A3={a3:.3f}"

            # Formatting
            for cell in cells:
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

            if row_idx % 2 == 0:
                for cell in cells:
                    self._apply_cell_shading(cell, "F8F8F8")

    def _calculate_summary_column_widths(self, all_checkpoints, font_size=9):
        """
        Calculate optimal column widths for summary table to prevent text wrapping.
        """
        # Character width estimates
        font_widths = {
            8: 0.072,
            9: 0.081,
            10: 0.090,
            11: 0.099,
            12: 0.108
        }
        char_width_inch = font_widths.get(font_size, 0.081)

        # Initialize maximum lengths for each column
        max_lengths = [0] * 7

        # Checkpoint ID
        if all_checkpoints:
            max_lengths[0] = max(len(cp_id) for cp_id in all_checkpoints.keys())

        # For each checkpoint, check content lengths
        for checkpoint_id, info in all_checkpoints.items():
            # Type
            cp_type = info.get('type', 'N/A')
            max_lengths[1] = max(max_lengths[1], len(cp_type))

            # Easting
            easting = str(info.get('easting(m)', 'N/A'))
            max_lengths[2] = max(max_lengths[2], len(easting))

            # Northing
            northing = str(info.get('northing(m)', 'N/A'))
            max_lengths[3] = max(max_lengths[3], len(northing))

            # Installed On
            installed = info.get('installed_on', 'N/A')
            max_lengths[4] = max(max_lengths[4], len(installed))

            # Initial reading
            initial = 'N/A'
            for key in info.keys():
                if 'initial_reading' in key:
                    initial_val = info.get(key, 'N/A')
                    if isinstance(initial_val, (int, float)):
                        initial = f"{initial_val:.3f}"
                    else:
                        initial = str(initial_val)
                    break
            max_lengths[5] = max(max_lengths[5], len(initial))

            # 3A Limits
            threeA = {}
            for key in info.keys():
                if '3A' in key:
                    threeA = info.get(key, {})
                    break
            a1 = threeA.get('A1', 0)
            a2 = threeA.get('A2', 0)
            a3 = threeA.get('A3', 0)
            limits_text = f"A1={a1:.3f}, A2={a2:.3f}, A3={a3:.3f}"
            max_lengths[6] = max(max_lengths[6], len(limits_text))

        # Add padding (2 characters for borders/spacing)
        padding = [2, 2, 2, 2, 2, 2, 2]

        # Minimum widths for readability (in inches)
        min_widths = [1.2, 1.5, 1.0, 1.0, 1.0, 1.0, 2.0]

        # Calculate widths
        widths = []
        for i in range(7):
            calculated_width = (max_lengths[i] + padding[i]) * char_width_inch
            widths.append(max(calculated_width, min_widths[i]))

        # Ensure total width doesn't exceed A4 width (6.5 inches for margins)
        total_width = sum(widths)
        max_total_width = 6.5

        if total_width > max_total_width:
            # Scale down proportionally
            scale_factor = max_total_width / total_width
            widths = [w * scale_factor for w in widths]
            widths = [max(w, min_widths[i] * 0.8) for i, w in enumerate(widths)]  # Keep reasonable minimum
        return widths

    def _fill_table_data(self, table, dates, checkpoints, readings_dict, thresholds_dict,
                         include_changes, font_size=9):
        """Fill table with data rows."""
        from docx.shared import Pt
        for row_idx, date_str in enumerate(dates, 2):
            adjusted_row_idx = row_idx + 5
            cells = table.rows[adjusted_row_idx].cells
            # Date cell
            # date_cell = cells[0]
            date_cell = cells[0]
            date_cell.text = date_str
            date_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            # Apply font size
            for paragraph in date_cell.paragraphs:
                for run in paragraph.runs:
                    run.font.size = Pt(font_size)
            if adjusted_row_idx % 2 == 0:
                self._apply_cell_shading(date_cell, "F0F0F0")
            # Data cells
            for col_idx, checkpoint in enumerate(checkpoints, 1):
                checkpoint_id = checkpoint['id']
                cell = cells[col_idx]
                value = readings_dict[checkpoint_id].get(date_str)
                if value is not None:
                    if include_changes:
                        cell.text = f"{value:+.3f}"
                        # Color coding based on thresholds
                        abs_value = abs(value)
                        thresholds = thresholds_dict[checkpoint_id]

                        if abs_value >= thresholds['Action']:
                            self._apply_text_color(cell, RGBColor(255, 0, 0))
                        elif abs_value >= thresholds['Alarm']:
                            self._apply_text_color(cell, RGBColor(255, 140, 0))
                        elif abs_value >= thresholds['Alert']:
                            self._apply_text_color(cell, RGBColor(255, 192, 0))
                    else:
                        cell.text = f"{value:.3f}"
                else:
                    cell.text = "N/A"

                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                # Apply font size
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.font.size = Pt(font_size)

                if adjusted_row_idx % 2 == 0:
                    self._apply_cell_shading(cell, "F8F8F8")

    def _add_table_note(self, doc, include_changes, remarks, font_size=9):
        """Add explanatory note below table."""
        from docx.shared import Pt

        if include_changes:
            note = "Note: Δ = Change from initial reading. Color coding: Yellow ≥ A1, Orange ≥ A2, Red ≥ A3."
        else:
            note = "Note: Values shown are current readings in meters Principal Datum (mPD)."
        para = doc.add_paragraph(note)
        para.runs[0].font.size = Pt(font_size - 1)  # Slightly smaller for notes
        para.runs[0].italic = True
        self.add_blank_lines(doc,1)

        para = doc.add_paragraph(remarks)
        para.runs[0].font.size = Pt(font_size - 1)  # Slightly smaller for notes
        para.runs[0].italic = True

    def _add_summary_table(self, doc, all_checkpoints, row_height_cm=0.8, font_size=9, prevent_text_wrap=True):
        """Add summary table of all checkpoints."""
        from docx.shared import Cm, Pt

        doc.add_page_break()
        doc.add_heading('SUMMARY OF MONITORING CHECKPOINTS', 1)

        # Create table
        num_rows = len(all_checkpoints) + 1
        table = doc.add_table(rows=num_rows, cols=7)
        table.style = 'Table Grid'
        table.autofit = False
        table.allow_autofit = False

        # Set row height
        self._set_table_row_height(table, row_height_cm)

        # Prevent text wrapping if requested
        if prevent_text_wrap:
            self._prevent_text_wrapping(table)

        # Calculate column widths for summary table
        col_widths_inches = self._calculate_summary_column_widths(all_checkpoints, font_size)

        # Apply widths
        for idx, col in enumerate(table.columns):
            col.width = int(col_widths_inches[idx] * 914400)
            for cell in col.cells:
                cell.width = int(col_widths_inches[idx] * 914400)

        # Headers
        headers = ['Checkpoint ID', 'Type', 'Easting (m)', 'Northing (m)',
                   'Installed On', 'Initial (mPD)', '3A Limits']

        header_cells = table.rows[0].cells
        for i, header in enumerate(headers):
            cell = header_cells[i]
            cell.text = header
            paragraph = cell.paragraphs[0]
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            # Apply font size
            for run in paragraph.runs:
                run.font.size = Pt(font_size)
                run.bold = True
            self._apply_cell_shading(cell, "D9E1F2")

        # Fill data
        sorted_checkpoints = sorted(all_checkpoints.items())
        for row_idx, (checkpoint_id, info) in enumerate(sorted_checkpoints, 1):
            cells = table.rows[row_idx].cells

            # Basic info
            cells[0].text = checkpoint_id
            cells[1].text = info.get('type', 'N/A')
            cells[2].text = str(info.get('easting(m)', 'N/A'))
            cells[3].text = str(info.get('northing(m)', 'N/A'))
            cells[4].text = info.get('installed_on', 'N/A')

            # Initial reading - find the correct key
            initial = 'N/A'
            for key in info.keys():
                if 'initial_reading' in key:
                    initial = info.get(key, 'N/A')
                    break

            if isinstance(initial, (int, float)):
                cells[5].text = f"{initial:.3f}"
            else:
                cells[5].text = str(initial)

            # 3A limits - find the correct key
            threeA = {}
            for key in info.keys():
                if '3A' in key:
                    threeA = info.get(key, {})
                    break

            a1 = threeA.get('A1', 0)
            a2 = threeA.get('A2', 0)
            a3 = threeA.get('A3', 0)
            cells[6].text = f"A1={a1:.3f}, A2={a2:.3f}, A3={a3:.3f}"

            # Formatting and font size
            for cell in cells:
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.font.size = Pt(font_size)

            if row_idx % 2 == 0:
                for cell in cells:
                    self._apply_cell_shading(cell, "F8F8F8")

    def _apply_cell_shading(self, cell, color_hex):
        """Apply background shading to a cell."""
        try:
            shading_elm = parse_xml(f'<w:shd {{}} w:fill="{color_hex}"/>'.format(nsdecls('w')))
            cell._tc.get_or_add_tcPr().append(shading_elm)
        except Exception as e:
            print(f"Warning: Could not apply cell shading to {cell.text}: {e}")

    def _apply_text_color(self, cell, color):
        """Apply text color to all text in a cell."""
        try:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.font.color.rgb = color
        except Exception as e:
            print(f"Warning: Could not apply text color to {cell.text}: {e}")


    def _add_project_info_page(self, doc, project_info):
        """Add project information page."""
        # Title
        doc.add_heading('MONITORING DATA APPENDICES', 0)

        # Project details
        details = [
            ("Project", project_info.get('title', 'Construction Project')),
            ("Contract No.", project_info.get('contract_no', 'N/A')),
            ("Reporting Period", project_info.get('reporting_period', 'N/A')),
            ("Contractor", project_info.get('contractor', 'N/A')),
            ("Report Date", project_info.get('report_date', 'N/A')),
            ("Consultant", project_info.get('consultant', '')),
            ("Location", project_info.get('site_location', ''))
        ]

        for label, value in details:
            if value:  # Only add if value exists
                doc.add_paragraph(f"{label}: {value}")

        doc.add_page_break()

    def _calculate_table_widths_advanced(self, checkpoint_list, sorted_dates, checkpoint_readings,
                                         include_changes, checkpoints_per_table):
        # Measure actual text widths more accurately
        # Use a more accurate character width estimation
        char_width_inch = 0.08  # More accurate for typical table font (Calibri 10pt)
        # Calculate maximum widths
        max_content_widths = []
        # For each checkpoint, calculate maximum content width
        for checkpoint in checkpoint_list:
            checkpoint_id = checkpoint['id']
            readings = checkpoint_readings[checkpoint_id]
            # Checkpoint ID width
            id_width = len(checkpoint_id) * char_width_inch
            # Maximum data value width
            max_data_width = 0
            for date_str in sorted_dates:
                value = readings.get(date_str)
                if value is not None:
                    if include_changes:
                        text = f"{value:+.3f}"
                    else:
                        text = f"{value:.3f}"
                    data_width = len(text) * char_width_inch
                    max_data_width = max(max_data_width, data_width)
                else:
                    data_width = 3 * char_width_inch  # "N/A"
                    max_data_width = max(max_data_width, data_width)
            # Use the wider of ID or data
            max_content_widths.append(max(id_width, max_data_width))
        # Sort content widths and find optimal distribution
        max_content_widths.sort(reverse=True)
        # Date column width
        if sorted_dates:
            max_date_len = max(len(date) for date in sorted_dates)
            date_width = max_date_len * char_width_inch
        else:
            date_width = 10 * char_width_inch  # Default
        # Add padding
        date_width += 0.3  # 0.3 inch padding for dates
        max_content_widths = [w + 0.2 for w in max_content_widths]  # 0.2 inch padding per column
        # Total available width for A4 with margins
        total_available = 6.5
        # Calculate maximum columns needed in any table
        max_cols = min(len(checkpoint_list), checkpoints_per_table)
        # Find the optimal data column width that works for ALL tables
        # We want to find a width that fits even when table has max_cols columns
        data_col_width = 0.8  # Start with a reasonable default
        # Try to find the maximum width that fits in a full table
        if max_content_widths:
            # Start with the widest content
            max_content = max_content_widths[0]
            # Calculate if this fits in a full table
            total_width_needed = date_width + (max_cols * max_content)
            if total_width_needed <= total_available:
                # If the widest content fits, use it
                data_col_width = max_content
            else:
                # Calculate maximum width that fits
                data_col_width = (total_available - date_width) / max_cols
                # Ensure it's not smaller than the minimum needed for content
                min_needed = max(max_content_widths)
                if data_col_width < min_needed:
                    # If we can't fit all content, we need to either:
                    # 1. Reduce checkpoints_per_table
                    # 2. Accept that content might wrap
                    # For now, use min_needed and let the table be wider (Word will handle it)
                    data_col_width = min_needed
                    print(f"  Warning: Table may exceed page width. Consider reducing checkpoints_per_table.")
        # Ensure minimum and maximum constraints
        data_col_width = max(data_col_width, 0.6)  # Minimum 0.6 inch
        data_col_width = min(data_col_width, 2.0)  # Maximum 2.0 inch
        # Ensure date column has reasonable width
        date_width = max(date_width, 1.0)
        date_width = min(date_width, 1.5)
        return {'date': date_width,'data': data_col_width}

    def add_appendix_page(self, doc, toc_section_mark, list_cp):
        doc.add_page_break()
        # Add appendix heading
        self.add_blank_lines(doc, 4)
        self.add_heading(doc, "APPENDICES", level=1)
        # toc_section_mark['APPENDICES'] = ''
        self.add_blank_lines(doc, 1)
        appendix_letter = 'A'
        for cp_type in list_cp:
            appendix_text = f"APPENDIX {appendix_letter} : {cp_type[:-len('CHECKPOINT')].upper()}READINGS"
            para = doc.add_paragraph()
            run = para.add_run(appendix_text)
            run.font.size = Pt(11)
            run.bold = False
            self.add_blank_lines(doc,1)
            appendix_letter = chr(ord(appendix_letter) + 1)
        doc.add_page_break()
        return toc_section_mark

    def add_auto_page_numbers(self, doc):
        """
        Add page numbers starting from 1 after TOC using PAGE field and section restart.
        Page numbers in Calibri 9pt, centered.
        Assumes 3 sections: 0=Cover (no numbers), 1=TOC (no numbers), 2+=Content (Page 1+).
        """
        sections = doc.sections
        for idx, section in enumerate(sections):
            footer = section.footer
            for para in footer.paragraphs:
                para.clear()
            sectPr = section._sectPr
            if idx == 0 or idx == 1:
                # Cover and TOC: No page numbers, unlink footers
                section.footer.is_linked_to_previous = False
                section.different_first_page_header_footer = True
                continue
            # Content sections (idx >= 2): Page numbers starting at 1
            # Add pgNumType to restart at 1
            pg_num_type = OxmlElement('w:pgNumType')
            pg_num_type.set(qn('w:start'), '1')
            pg_num_type.set(qn('w:fmt'), 'decimal')
            if sectPr is None:
                sectPr = OxmlElement('w:sectPr')  # Fixed: was w:pPr
            sectPr.append(pg_num_type)
            # Unlink from previous
            section.footer.is_linked_to_previous = False
            # Add "Page X" field with Calibri 9pt
            footer_para = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
            footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            # "Page " text - Calibri 9pt
            page_run = footer_para.add_run("Page ")
            page_run.font.name = 'Calibri'
            page_run.font.size = Pt(9)
            # PAGE field run - Calibri 9pt
            run = footer_para.add_run()
            run.font.name = 'Calibri'
            run.font.size = Pt(9)
            fld_char1 = OxmlElement('w:fldChar')
            fld_char1.set(qn('w:fldCharType'), 'begin')
            instr_text = OxmlElement('w:instrText')
            instr_text.text = 'PAGE'
            instr_text.set(qn('xml:space'), 'preserve')
            fld_char2 = OxmlElement('w:fldChar')
            fld_char2.set(qn('w:fldCharType'), 'end')
            run._r.append(fld_char1)
            run._r.append(instr_text)
            run._r.append(fld_char2)
        return doc

    def extract_page_numbers_win32com(self, doc_file, section_names):
        # print("Starting Word automation...")
        # Initialize COM
        pythoncom.CoInitialize()
        # Create Word application
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False  # Run in background
        try:
            # Open the document
            doc = word.Documents.Open(os.path.abspath(doc_file))
            section_page_map = {}
            # Search for each section name
            for section_name in section_names:
                # Create a range object for searching
                find_range = doc.Content
                # Find the section heading
                find_range.Find.Execute(
                    FindText=section_name,
                    Forward=True,
                    MatchCase=False
                )
                if find_range.Find.Found:
                    # Get the page number of this range
                    page_num = find_range.Information(3)  # 3 = wdActiveEndPageNumber
                    # Also check if it's actually a heading style
                    if find_range.Style.NameLocal.startswith("Heading"):
                        section_page_map[section_name] = page_num
                        print(f"Found '{section_name}' on page {page_num}")
                    else:
                        print(f"Found '{section_name}' but not as heading (style: {find_range.Style.NameLocal})")
                else:
                    print(f"Section '{section_name}' not found in document")
            # Close document
            doc.Close(SaveChanges=False)
            return section_page_map

        except Exception as e:
            print(f"Error: {e}")
            return {}
        finally:
            # Quit Word
            word.Quit()
            pythoncom.CoUninitialize()

    def update_toc(self, doc_file, section_names):
        # Extract page numbers using Word automation
        toc_data = self.extract_page_numbers_win32com(doc_file, section_names)
        print(f"Extracted TOC data: {toc_data}")
        return toc_data

    def fill_toc_table_placeholders(self, input_file, output_file, toc_data):
        doc = Document(input_file)
        replacements_made = 0
        # Process paragraphs with tab stops
        for paragraph in doc.paragraphs:
            # Check if paragraph has tab stops
            if paragraph.paragraph_format.tab_stops:
                # Process each run in the paragraph
                for run in paragraph.runs:
                    run_text = run.text
                    # Replace section placeholders
                    for key, value in toc_data.items():
                        if key.startswith("section_") and f"{{{key}}}" in run_text:
                            run.text = run_text.replace(f"{{{key}}}", value)
                            replacements_made += 1
                        # Replace page placeholders
                        elif key.startswith("page_") and f"{{{key}}}" in run_text:
                            run.text = run_text.replace(f"{{{key}}}", value)
                            run.font.bold = False # Ensure page numbers are not bold
                            replacements_made += 1
        doc.save(output_file)

        # print(f"\nTOC filled successfully! Saved as '{output_file}'")
        # print(f"Made {replacements_made} replacements")

        # Print the TOC data that was used
        # print("\nTable of Contents:")
        # print("-" * 60)
        for i in range(1, 22): # Assuming max 21 sections
            section_key = f"section_{i}"
            page_key = f"page_{i}"
            if section_key in toc_data and page_key in toc_data:
                # Calculate dots for display
                section_len = len(toc_data[section_key])
                max_len = 40
                dots_needed = max(1, max_len - section_len)
                dots = "." * dots_needed
                # print(f"{toc_data[section_key]} {dots} {toc_data[page_key]}")
        return doc

    def fill_toc_with_table_template(self, input_file, output_file, custom_data=None):
        max_number_of_sections = 22
        # set all section names and page number to null
        toc_data = {}
        for idx in range(max_number_of_sections):
            toc_data[f"section_{idx}"] = ''
            toc_data[f"page_{idx}"] = ''
        # adding the cover page and TOC page
        toc_data['section_1'] = 'Cover Page'
        toc_data['page_1'] = ' '
        toc_data['section_2'] = 'Table of Contents'
        toc_data['page_2'] = ' '
        # when detect appendix sections, ass in the appendix reference, eg Appendix A, B, C...so on
        prefix_value = 65 # represents the ord value of 'A'
        for idx, section_name in enumerate(custom_data):
            if section_name[0] == '-':
                sec_name = f"Appendix {chr(prefix_value)} {section_name}"
                prefix_value += 1
            else:
                sec_name = section_name
            toc_data[f"section_{idx+3}"] = sec_name
            toc_data[f"page_{idx+3}"] = str(custom_data[section_name]-2)
        self.fill_toc_table_placeholders(input_file, output_file, toc_data)
        return toc_data

    def find_latest_file(self, directory: str, base_name: str, extension: str) -> Optional[str]:
        pattern = re.compile(rf"{re.escape(base_name)}\((\d{{8}})\)\.{extension}")
        latest_file = None
        latest_date = None
        for filename in os.listdir(directory):
            match = pattern.match(filename)
            if match:
                file_date = match.group(1)
                try:
                    date_obj = datetime.strptime(file_date, '%Y%m%d')

                    if latest_date is None or date_obj > latest_date:
                        latest_date = date_obj
                        latest_file = filename
                except ValueError:
                    # Skip files with invalid date format
                    continue
        if latest_file:
            return os.path.join(directory, latest_file)
        return None

    def split_readings_by_checkpoint_type(self, report_folder):
        checkpoint_names = {'gscp': 'GROUND SETTLEMENT CHECKPOINT',
                            'bscp': 'BUILDING SETTLEMENT CHECKPOINT',
                            'uscp': 'UTILITY SETTLEMENT CHECKPOINT',
                            'gwcp': 'GROUNDWATER LEVEL CHECKPOINT',
                            'tmcp': 'TILTING MONITORING CHECKPOINT',
                            'cwcp': 'CRACK-WIDTH MONITORING CHECKPOINT',
                            'vmcp': 'VIBRATION MONITORING CHECKPOINT'}
        reading_file = os.path.join(report_folder, 'readings.json')
        readings = self.read_json_file(reading_file)
        # First reverse the checkpoint_names mapping for easier lookup
        type_to_key = {name: key for key, name in checkpoint_names.items()}
        split_output = {}
        for key, data in readings['data'].items():
            cp_key = type_to_key[data['type']]
            split_output.setdefault(cp_key, {})[key] = data
        for fn in split_output.keys():
            output_file = os.path.join(report_folder, f'{fn}.json')
            self.save_json_file(output_file, split_output[fn])

def unzip_folder(folder_a, folder_b):
    # Convert to Path objects
    src_folder = Path(folder_a)
    dest_folder = Path(folder_b)
    # Validate source folder
    if not src_folder.exists():
        raise FileNotFoundError(f"Source folder '{folder_a}' does not exist")
    if not src_folder.is_dir():
        raise NotADirectoryError(f"'{folder_a}' is not a directory")
    # Create destination folder if it doesn't exist
    dest_folder.mkdir(parents=True, exist_ok=True)
    # Find all .zip files in the source folder
    zip_files = list(src_folder.glob("*.zip"))
    # Check if no .zip files found
    if not zip_files:
        raise FileNotFoundError(f"No .zip files found in '{folder_a}'")
    # Check if multiple .zip files found
    if len(zip_files) > 1:
        zip_names = [z.name for z in zip_files]
        raise ValueError(
            f"Multiple .zip files found in '{folder_a}': {zip_names}\n"
            f"This function expects only one .zip file."
        )
    # Get the single zip file
    zip_file = zip_files[0]
    # Extract information
    extraction_info = {
        'zip_file': str(zip_file),
        'destination': str(dest_folder),
        'files_extracted': 0,
        'folders_created': 0,
        'extracted_files': [],
        'error_files': []
    }
    try:
        # Open and extract the zip file
        with zipfile.ZipFile(zip_file, 'r') as zip_ref:
            # Get list of all files in the zip
            file_list = zip_ref.namelist()
            print(f"Zip contains {len(file_list)} items")
            print(f"Extracting to: {dest_folder}")
            print("-" * 50)
            # Extract all files
            for file_info in zip_ref.infolist():
                try:
                    # Extract file
                    zip_ref.extract(file_info, dest_folder)
                    # Update counters
                    if file_info.is_dir():
                        extraction_info['folders_created'] += 1
                    else:
                        extraction_info['files_extracted'] += 1
                        extraction_info['extracted_files'].append(file_info.filename)
                    print(f"✓ Extracted: {file_info.filename}")
                except Exception as e:
                    error_msg = f"Error extracting {file_info.filename}: {str(e)}"
                    extraction_info['error_files'].append(error_msg)
                    print(f"✗ {error_msg}")
            # Print summary
            print(f"\n{'=' * 50}")
            print("EXTRACTION COMPLETE")
            print(f"{'=' * 50}")
            print(f"Source zip:      {zip_file.name}")
            print(f"Destination:     {dest_folder}")
            print(f"Files extracted: {extraction_info['files_extracted']}")
            print(f"Folders created: {extraction_info['folders_created']}")
            if extraction_info['error_files']:
                print(f"Errors:          {len(extraction_info['error_files'])}")
    except zipfile.BadZipFile:
        raise zipfile.BadZipFile(f"'{zip_file}' is not a valid zip file or is corrupted")
    except Exception as e:
        raise Exception(f"Error extracting zip file: {str(e)}")
    return extraction_info

def generating_report(report_folder):
    reviewer = DeepSeekMonitoringReview()
    section_no = 1.0
    docx_path = os.path.join(report_folder, 'review_report.docx')
    doc = reviewer.add_cover(report_folder)
    doc = reviewer.add_TOC(doc)
    toc_section_mark = {}
    doc, toc_section_mark, section_no = reviewer.add_intro(doc, report_folder, toc_section_mark, section_no)
    doc, toc_section_mark, section_no = reviewer.add_site_plans(doc, report_folder, toc_section_mark, section_no, False)
    doc, toc_section_mark, section_no = reviewer.add_site_photos(doc, report_folder, toc_section_mark,
                                                                          section_no, add_descriptions = True,
                                                                          max_images_per_page=None,
                                                                          min_page_height_cm=25)
    reviewer.split_readings_by_checkpoint_type(report_folder)
    doc, toc_section_mark = reviewer.process_all_checkpoints(doc, report_folder, toc_section_mark, section_no)
    doc, toc_section_mark = reviewer.add_reading_tables(
        doc,
        report_folder,
        toc_section_mark,
        8,  # checkpoints_per_table
        True,  # include_changes
        False,  # include_summary
        0.4,  # row_height_cm (default 0.8)
        8,  # font_size (default 9)
        True  # prevent_text_wrap (default True)
    )
    doc = reviewer.add_auto_page_numbers(doc)
    doc.save(docx_path)
    section_names = [
        "INTRODUCTION",
        "SITE PLANS",
        "SITE PHOTOGRAPHS",
        "MONITORING CHECKPOINT REVIEW",
        "BUILDING SETTLEMENT CHECKPOINT",
        "GROUND SETTLEMENT CHECKPOINT",
        "UTILITY SETTLEMENT CHECKPOINT",
        "GROUNDWATER LEVEL CHECKPOINT",
        "TILTING MONITORING CHECKPOINT",
        "CRACK-WIDTH MONITORING CHECKPOINT",
        "VIBRATION MONITORING CHECKPOINT",
        "SUMMARY",
        "APPENDICES",
        "- BUILDING SETTLEMENT READINGS",
        "- GROUND SETTLEMENT READINGS",
        "- UTILITY SETTLEMENT READINGS",
        "- GROUNDWATER LEVEL READINGS",
        "- TILTING MONITORING READINGS",
        "- CRACK-WIDTH MONITORING READINGS",
        "- VIBRATION MONITORING READINGS"
    ]
    sn = []
    for name in section_names:
        if name in toc_section_mark:
            sn.append(f'{toc_section_mark[name]} {name}')
        elif name.startswith('- '):
            sn.append(name)
    print(f'sn is {sn}')
    section_page_map = reviewer.update_toc(docx_path, sn)
    toc_data = reviewer.fill_toc_with_table_template(docx_path, docx_path, section_page_map)
    return docx_path