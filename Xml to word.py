import streamlit as st
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
import xml.etree.ElementTree as ET
import io
from typing import Dict, List, Any

st.set_page_config(
    page_title="XML to Word Converter",
    page_icon="📄",
    layout="wide"
)

st.title("📄 XML to Word Document Converter")
st.markdown("Convert XML survey/questionnaire data into formatted Word documents")

def parse_xml(xml_content: str) -> ET.Element:
    """Parse XML string and return root element."""
    try:
        root = ET.fromstring(xml_content)
        return root
    except ET.ParseError as e:
        st.error(f"XML Parse Error: {e}")
        return None

def add_styled_heading(doc: Document, text: str, level: int = 1):
    """Add a styled heading to the document."""
    heading = doc.add_heading(text, level=level)
    heading.alignment = WD_ALIGN_PARAGRAPH.LEFT
    return heading

def add_styled_paragraph(doc: Document, text: str, bold: bool = False, italic: bool = False):
    """Add a styled paragraph to the document."""
    para = doc.add_paragraph()
    run = para.add_run(text)
    run.font.size = Pt(11)
    if bold:
        run.bold = True
    if italic:
        run.italic = True
    return para

def create_table_from_data(doc: Document, headers: List[str], rows: List[List[str]]):
    """Create a formatted table in the document."""
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = 'Light Grid Accent 1'
    
    # Header row
    header_cells = table.rows[0].cells
    for i, header in enumerate(headers):
        header_cells[i].text = header
        for paragraph in header_cells[i].paragraphs:
            for run in paragraph.runs:
                run.bold = True
                run.font.size = Pt(11)
    
    # Data rows
    for row_idx, row_data in enumerate(rows, start=1):
        cells = table.rows[row_idx].cells
        for col_idx, cell_data in enumerate(row_data):
            cells[col_idx].text = str(cell_data)
            for paragraph in cells[col_idx].paragraphs:
                for run in paragraph.runs:
                    run.font.size = Pt(10)
    
    return table

def xml_to_doc_generic(root: ET.Element, doc: Document, structure: str = "auto"):
    """
    Convert XML to Word document with flexible structure detection.
    """
    # Try to detect structure type
    if structure == "auto":
        # Check for common survey XML patterns
        if root.findall(".//question") or root.findall(".//Question"):
            structure = "survey"
        elif root.findall(".//item") or root.findall(".//record"):
            structure = "data"
        else:
            structure = "generic"
    
    if structure == "survey":
        convert_survey_xml(root, doc)
    elif structure == "data":
        convert_data_xml(root, doc)
    else:
        convert_generic_xml(root, doc)
    
    return doc

def convert_survey_xml(root: ET.Element, doc: Document):
    """Convert survey-style XML to formatted Word document."""
    
    # Add title if present
    title = root.find(".//title") or root.find(".//Title")
    if title is not None and title.text:
        add_styled_heading(doc, title.text, level=1)
        doc.add_paragraph()
    
    # Process questions
    questions = root.findall(".//question") or root.findall(".//Question")
    
    for idx, question in enumerate(questions, 1):
        # Question ID/Number
        q_id = question.get('id') or question.get('ID') or str(idx)
        q_type = question.get('type') or question.get('Type') or 'Unknown'
        
        # Question text
        q_text_elem = question.find('.//text') or question.find('.//Text') or question.find('.//content')
        q_text = q_text_elem.text if q_text_elem is not None else f"Question {idx}"
        
        # Add question heading
        add_styled_heading(doc, f"Q{idx}: {q_text}", level=2)
        
        # Add type info
        type_para = doc.add_paragraph()
        type_run = type_para.add_run(f"Type: {q_type}")
        type_run.italic = True
        type_run.font.size = Pt(10)
        type_run.font.color.rgb = RGBColor(128, 128, 128)
        
        # Process options/choices
        options = question.findall(".//option") or question.findall(".//Option") or question.findall(".//choice")
        if options:
            doc.add_paragraph()
            options_para = doc.add_paragraph("Options:")
            options_para.runs[0].bold = True
            
            for opt_idx, option in enumerate(options, 1):
                opt_text = option.text or option.get('value') or option.get('label') or f"Option {opt_idx}"
                opt_para = doc.add_paragraph(opt_text, style='List Bullet')
                opt_para.paragraph_format.left_indent = Inches(0.5)
        
        # Add spacing
        doc.add_paragraph()

def convert_data_xml(root: ET.Element, doc: Document):
    """Convert data/record-style XML to formatted Word document with table."""
    
    # Add title
    add_styled_heading(doc, "Data Records", level=1)
    doc.add_paragraph()
    
    # Find all records
    records = root.findall(".//record") or root.findall(".//item") or root.findall(".//row")
    
    if not records:
        add_styled_paragraph(doc, "No records found in XML", italic=True)
        return
    
    # Extract headers from first record
    first_record = records[0]
    headers = [child.tag for child in first_record]
    
    # Extract data rows
    rows = []
    for record in records:
        row = [child.text or "" for child in record]
        rows.append(row)
    
    # Create table
    create_table_from_data(doc, headers, rows)

def convert_generic_xml(root: ET.Element, doc: Document, element: ET.Element = None, level: int = 1):
    """
    Convert generic XML to Word document with hierarchical structure.
    """
    if element is None:
        element = root
        # Add root as title
        add_styled_heading(doc, f"Document: {root.tag}", level=1)
        doc.add_paragraph()
    
    # Process current element
    if element.text and element.text.strip():
        if level <= 3:
            add_styled_heading(doc, f"{element.tag}: {element.text.strip()}", level=min(level, 3))
        else:
            para = doc.add_paragraph()
            run = para.add_run(f"{element.tag}: ")
            run.bold = True
            para.add_run(element.text.strip())
    
    # Process attributes
    if element.attrib:
        attr_para = doc.add_paragraph()
        attr_run = attr_para.add_run("Attributes: ")
        attr_run.bold = True
        attr_run.font.size = Pt(10)
        for key, value in element.attrib.items():
            attr_para.add_run(f"{key}={value}, ")
        attr_para.runs[0].font.color.rgb = RGBColor(100, 100, 100)
    
    # Process children
    for child in element:
        convert_generic_xml(root, doc, child, level + 1)
    
    # Add spacing after major sections
    if level <= 2:
        doc.add_paragraph()

# Sidebar configuration
with st.sidebar:
    st.header("Configuration")
    
    conversion_mode = st.selectbox(
        "XML Structure Type",
        options=["Auto-detect", "Survey/Questionnaire", "Data/Records", "Generic Hierarchy"],
        help="Choose how to interpret your XML structure"
    )
    
    mode_map = {
        "Auto-detect": "auto",
        "Survey/Questionnaire": "survey",
        "Data/Records": "data",
        "Generic Hierarchy": "generic"
    }
    
    structure_type = mode_map[conversion_mode]
    
    st.markdown("---")
    st.markdown("### Structure Types")
    st.markdown("""
    **Survey/Questionnaire**: For survey XML with questions, options, and responses
    
    **Data/Records**: For XML with repeated data records (converts to table)
    
    **Generic Hierarchy**: For any XML structure (preserves full hierarchy)
    """)

# Main content
tab1, tab2 = st.tabs(["📁 Upload XML File", "✍️ Paste XML"])

with tab1:
    uploaded_file = st.file_uploader("Upload XML file", type=['xml'])
    
    if uploaded_file:
        xml_content = uploaded_file.read().decode('utf-8')
        
        with st.expander("📄 Preview XML Content", expanded=False):
            st.code(xml_content[:1000] + ("..." if len(xml_content) > 1000 else ""), language="xml")
        
        if st.button("🔄 Convert to Word", type="primary", key="file_convert"):
            root = parse_xml(xml_content)
            
            if root is not None:
                with st.spinner("Converting XML to Word document..."):
                    doc = Document()
                    xml_to_doc_generic(root, doc, structure_type)
                    
                    # Save to bytes
                    output = io.BytesIO()
                    doc.save(output)
                    output.seek(0)
                    
                    st.success("✅ Conversion complete!")
                    
                    # Download button
                    st.download_button(
                        label="📥 Download Word Document",
                        data=output,
                        file_name=f"{uploaded_file.name.replace('.xml', '')}_converted.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                    )

with tab2:
    xml_text = st.text_area(
        "Paste XML content here",
        height=300,
        placeholder="<root>\n  <question id='1'>\n    <text>What is your name?</text>\n  </question>\n</root>"
    )
    
    if xml_text:
        if st.button("🔄 Convert to Word", type="primary", key="text_convert"):
            root = parse_xml(xml_text)
            
            if root is not None:
                with st.spinner("Converting XML to Word document..."):
                    doc = Document()
                    xml_to_doc_generic(root, doc, structure_type)
                    
                    # Save to bytes
                    output = io.BytesIO()
                    doc.save(output)
                    output.seek(0)
                    
                    st.success("✅ Conversion complete!")
                    
                    # Download button
                    st.download_button(
                        label="📥 Download Word Document",
                        data=output,
                        file_name="converted_document.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                    )

# Help section
with st.expander("ℹ️ How to Use", expanded=False):
    st.markdown("""
    ### Quick Start
    1. Choose your XML structure type in the sidebar (or use Auto-detect)
    2. Upload an XML file or paste XML content
    3. Click "Convert to Word"
    4. Download your formatted Word document
    
    ### Structure Types
    
    **Survey/Questionnaire** is best for:
    ```xml
    <survey>
      <question id="1" type="single">
        <text>What is your favorite color?</text>
        <option>Red</option>
        <option>Blue</option>
      </question>
    </survey>
    ```
    
    **Data/Records** is best for:
    ```xml
    <data>
      <record>
        <name>John</name>
        <age>30</age>
        <city>London</city>
      </record>
    </data>
    ```
    
    **Generic Hierarchy** works for any XML structure and preserves the full hierarchy.
    
    ### Tips
    - Auto-detect works well for most common formats
    - Survey mode creates formatted questions with headings
    - Data mode creates tables for structured records
    - Generic mode preserves all XML elements and attributes
    """)

# Examples section
with st.expander("📚 Example XML Formats", expanded=False):
    st.markdown("### Survey Example")
    st.code("""
<survey>
  <title>Customer Satisfaction Survey</title>
  <question id="1" type="single">
    <text>How satisfied are you with our service?</text>
    <option>Very Satisfied</option>
    <option>Satisfied</option>
    <option>Neutral</option>
    <option>Dissatisfied</option>
  </question>
  <question id="2" type="open">
    <text>Please provide additional comments</text>
  </question>
</survey>
    """, language="xml")
    
    st.markdown("### Data Records Example")
    st.code("""
<data>
  <record>
    <name>Alice</name>
    <department>Engineering</department>
    <salary>85000</salary>
  </record>
  <record>
    <name>Bob</name>
    <department>Marketing</department>
    <salary>72000</salary>
  </record>
</data>
    """, language="xml")
