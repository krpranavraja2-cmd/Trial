import gradio as gr
import xml.etree.ElementTree as ET
import pandas as pd
import re
import tempfile
import os
from datetime import datetime


def extract_all_text_from_jasper_xml(xml_file_path):
    """
    Extract ALL text elements from JasperReports XML in order.
    """
    ns = {'jr': 'http://jasperreports.sourceforge.net/jasperreports/print'}

    tree = ET.parse(xml_file_path)
    root = tree.getroot()

    all_texts = []

    for text_elem in root.findall('.//jr:text', namespaces=ns):
        for child in text_elem:
            if child.tag.endswith('textContent') and child.text:
                text_content = child.text.strip()
                if text_content:
                    all_texts.append(text_content)

    return all_texts


def extract_deductions_from_sequential_text(text_elements):
    """
    Extract deductions by processing text elements sequentially.
    """
    deductions = []

    # Find indices where dates appear (MM/DD/YYYY pattern)
    date_indices = []
    for i, text in enumerate(text_elements):
        if re.match(r'\d{2}/\d{2}/\d{4}', text):
            date_indices.append(i)

    # Process each date entry
    for idx in date_indices:
        date = text_elements[idx]

        task = ''
        tk = ''
        narrative_parts = []
        units = 0
        rate = 0
        amount = 0

        pos = idx + 1
        while pos < len(text_elements) and pos < idx + 20:
            current = text_elements[pos]

            if re.match(r'^[A-Z]\d{3}$', current):
                task = current
            elif re.match(r'^\d{4}$', current) and not tk:
                tk = current
            elif re.match(r'^\d+\.?\d*$', current) and len(current) > 3:
                if units == 0:
                    units = float(current)
                elif rate == 0:
                    rate = float(current)
                elif amount == 0:
                    amount = float(current)
                    break
            elif len(current) > 1 and not re.match(r'^\d', current):
                narrative_parts.append(current)

            pos += 1

        narrative = ' '.join(narrative_parts)

        # Look for deduction block after this entry
        deduction_amount = None
        deduction_reason_parts = []
        pos2 = pos
        found_deduction = False

        while pos2 < len(text_elements) and pos2 < idx + 40:
            current = text_elements[pos2]

            if 'Deduction:' in current:
                found_deduction = True
                ded_match = re.search(r'-\$?([\d,]+\.?\d*)', current)
                if ded_match:
                    deduction_amount = float(ded_match.group(1).replace(',', ''))
                deduction_reason_parts.append(current)

            elif found_deduction:
                if re.match(r'\d{2}/\d{2}/\d{4}', current):
                    break
                if 'Deduction:' in current:
                    break
                if re.match(r'^\d+\.?\d*$', current) and len(current) > 3:
                    break
                if current and len(current) > 2:
                    deduction_reason_parts.append(current)

            pos2 += 1

        if found_deduction and deduction_amount and amount > 0:
            deductions.append({
                'Date': date,
                'Task': task,
                'TK': tk,
                'Narrative': narrative[:500],
                'Units': units,
                'Rate': rate,
                'Original Amount': amount,
                'Deduction Amount': deduction_amount,
                'Full Deduction Reason': ' '.join(deduction_reason_parts)[:1000]
            })

    return deductions


def extract_by_line_reconstruction(text_elements):
    """
    Reconstruct lines by grouping text elements that belong together.
    """
    full_text = ' '.join(text_elements)

    date_pattern = r'(\d{2}/\d{2}/\d{4})\s+([A-Z]\d{3})\s+(\d{4})'
    matches = list(re.finditer(date_pattern, full_text))

    deductions = []

    for match in matches:
        date = match.group(1)
        task = match.group(2)
        tk = match.group(3)

        start = match.start()
        end = matches[matches.index(match) + 1].start() if matches.index(match) + 1 < len(matches) else len(full_text)

        entry_text = full_text[start:end]

        ura_pattern = r'(\d+\.?\d*)\s+(\d+\.\d{2,4})\s+(\d+\.\d{2})'
        ura_match = re.search(ura_pattern, entry_text)

        if ura_match:
            units = float(ura_match.group(1))
            rate = float(ura_match.group(2))
            amount = float(ura_match.group(3))

            narrative_match = re.search(rf'{tk}\s+(.+?)\s+{ura_match.group(1)}', entry_text)
            narrative = narrative_match.group(1).strip() if narrative_match else ''

            deduction_match = re.search(r'Deduction:(.*?)(?=\d{2}/\d{2}/\d{4}|$)', entry_text, re.DOTALL)

            if deduction_match:
                deduction_text = 'Deduction:' + deduction_match.group(1)
                ded_amount_match = re.search(r'-\$?([\d,]+\.?\d*)', deduction_text)
                deduction_amount = float(ded_amount_match.group(1).replace(',', '')) if ded_amount_match else 0

                if deduction_amount > 0:
                    deductions.append({
                        'Date': date,
                        'Task': task,
                        'TK': tk,
                        'Narrative': narrative[:500],
                        'Units': units,
                        'Rate': rate,
                        'Original Amount': amount,
                        'Deduction Amount': deduction_amount,
                        'Full Deduction Reason': deduction_text[:1000]
                    })

    return deductions


def process_xml_file(xml_file):
    """
    Main function to process uploaded XML file and return Excel file for download.
    Fixed to handle Gradio's file upload object.
    """
    try:
        # Check if xml_file is a file path or content
        if hasattr(xml_file, 'name'):
            # It's a file object with name attribute
            file_path = xml_file.name
        elif hasattr(xml_file, 'read'):
            # It's a file-like object, save it temporarily
            with tempfile.NamedTemporaryFile(delete=False, suffix='.xml') as tmp_file:
                tmp_file.write(xml_file.read())
                file_path = tmp_file.name
        elif isinstance(xml_file, str):
            # It's a file path string
            file_path = xml_file
        else:
            # Try to treat as string content
            with tempfile.NamedTemporaryFile(delete=False, suffix='.xml', mode='w') as tmp_file:
                tmp_file.write(str(xml_file))
                file_path = tmp_file.name

        # Extract text elements
        text_elements = extract_all_text_from_jasper_xml(file_path)

        # Clean up temp file if we created one
        if hasattr(xml_file, 'read') or isinstance(xml_file, str):
            try:
                os.unlink(file_path)
            except:
                pass

        if not text_elements:
            return None, "❌ Error: No text elements found in the XML file. Please ensure it's a valid JasperReports XML."

        # Try sequential parsing first
        deductions = extract_deductions_from_sequential_text(text_elements)

        # If that fails, try line reconstruction
        if not deductions:
            deductions = extract_by_line_reconstruction(text_elements)

        if not deductions:
            return None, "⚠️ No deductions found in the XML file. The file may not contain any deduction entries or the format is different."

        # Create DataFrame
        df = pd.DataFrame(deductions)

        # Reorder columns
        column_order = ['Date', 'Task', 'TK', 'Narrative', 'Units', 'Rate',
                        'Original Amount', 'Deduction Amount', 'Full Deduction Reason']
        df = df[column_order]

        # Sort by date
        df = df.sort_values('Date')

        # Create Excel file in memory
        output_file = tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx')

        with pd.ExcelWriter(output_file.name, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Deductions', index=False)

            # Adjust column widths
            worksheet = writer.sheets['Deductions']
            for column in worksheet.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 60)
                worksheet.column_dimensions[column_letter].width = adjusted_width

        # Create summary message
        total_deductions = df['Deduction Amount'].sum()
        summary = f"""✅ **Successfully Processed!**

📊 **Statistics:**
- Total deduction entries: {len(deductions)}
- Total deduction amount: ${total_deductions:,.2f}
- Date range: {df['Date'].min()} to {df['Date'].max()}

💾 **Click the download button below to save your Excel file.**"""

        return output_file.name, summary

    except ET.ParseError as e:
        return None, f"❌ XML Parsing Error: {str(e)}. Please ensure the file is a valid XML."
    except Exception as e:
        return None, f"❌ Error processing file: {str(e)}"


# Custom CSS for dark theme with WHITE TEXT
dark_theme_css = """
    :root {
        --primary-color: #6366f1;
        --primary-hover: #818cf8;
        --background: #0f172a;
        --surface: #1e293b;
        --surface-light: #334155;
        --text: #ffffff;
        --text-secondary: #cbd5e1;
        --border: #334155;
        --success: #10b981;
        --error: #ef4444;
    }

    * {
        color: #ffffff !important;
    }

    .gradio-container {
        background: linear-gradient(135deg, #0f172a 0%, #1e1b4b 100%) !important;
        min-height: 100vh !important;
    }

    body {
        background: #0f172a !important;
        color: #ffffff !important;
    }

    .main-header {
        text-align: center;
        padding: 2rem 1rem;
        background: linear-gradient(135deg, rgba(99, 102, 241, 0.1) 0%, rgba(139, 92, 246, 0.1) 100%);
        border-radius: 1rem;
        margin-bottom: 2rem;
        border: 1px solid var(--border);
    }

    .main-header h1 {
        font-size: 2.5rem;
        font-weight: 700;
        background: linear-gradient(135deg, #6366f1, #a855f7);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        background-clip: text;
        margin-bottom: 0.5rem;
    }

    .main-header p {
        color: #cbd5e1 !important;
        font-size: 1.1rem;
    }

    .stats-card {
        background: var(--surface);
        border-radius: 0.75rem;
        padding: 1.5rem;
        border: 1px solid var(--border);
        margin-top: 1rem;
        color: #ffffff !important;
    }

    /* Fix for white background regions - make text black only where background is white */
    /* Upload file region - the file preview area has white background */
    .file-preview, 
    .file-preview *,
    .file-preview-container,
    .file-preview-container *,
    [data-testid="file-preview"],
    [data-testid="file-preview"] *,
    .upload-file-preview,
    .upload-file-preview *,
    .gr-file-preview,
    .gr-file-preview * {
        color: #000000 !important;
    }

    /* Make the success message text white */
    .stats-card,
    .stats-card p,
    .stats-card strong,
    .stats-card li,
    .stats-card .prose,
    .stats-card .markdown,
    .stats-card [data-testid="markdown"] {
        color: #ffffff !important;
    }

    gr.Button {
        background: linear-gradient(135deg, #6366f1, #8b5cf6) !important;
        border: none !important;
        border-radius: 0.5rem !important;
        padding: 0.75rem 1.5rem !important;
        font-weight: 600 !important;
        transition: all 0.3s ease !important;
        color: #ffffff !important;
    }

    gr.Button:hover {
        transform: translateY(-2px) !important;
        box-shadow: 0 10px 20px rgba(99, 102, 241, 0.3) !important;
    }

    gr.Markdown {
        color: #ffffff !important;
    }

    gr.Markdown p, gr.Markdown li, gr.Markdown h1, gr.Markdown h2, gr.Markdown h3 {
        color: #ffffff !important;
    }

    label, span, .label-text {
        color: #ffffff !important;
    }

    footer {
        display: none !important;
    }

    .gr-box, .gr-form, .gr-panel {
        color: #ffffff !important;
    }

    input, textarea, .gr-textbox {
        color: #ffffff !important;
        background: var(--surface) !important;
        border-color: var(--border) !important;
    }

    input::placeholder, textarea::placeholder {
        color: #94a3b8 !important;
    }
"""

# Create Gradio interface
with gr.Blocks(css=dark_theme_css, title="Scan Logic Deduction Extractor") as demo:
    gr.HTML("""
        <div class="main-header">
            <h1>📄 Scan Logic's Deduction Extractor</h1>
            <p>Upload your JasperReports XML file to extract all deduction entries with full reasons</p>
            <p style="font-size: 0.9rem; margin-top: 0.5rem;">
                ⚡ Automatically detects and extracts billing entries with deductions | Exports to Excel
            </p>
        </div>
    """)

    with gr.Row():
        with gr.Column(scale=1):
            gr.Markdown("### 📁 Upload File")
            xml_input = gr.File(
                label="Upload XML File",
                file_types=[".xml"],
                file_count="single"
            )

            process_btn = gr.Button("🚀 Process XML File", variant="primary", size="lg")

            gr.Markdown("""
            ---
            ### 📋 Instructions
            1. Upload your JasperReports XML file
            2. Click "Process XML File"
            3. Download the Excel file with deductions
            4. The file includes:
               - Date, Task, Timekeeper
               - Original narrative
               - Original amount & deduction amount
               - Full deduction reason
            """)

        with gr.Column(scale=1):
            gr.Markdown("### 📊 Results")
            status_output = gr.Markdown(
                "✨ *Ready to process your XML file*",
                elem_classes=["stats-card"]
            )

            download_output = gr.File(
                label="💾 Download Excel File",
                visible=False
            )


    # Handle processing
    def handle_process(file):
        if file is None:
            return None, "⚠️ Please upload an XML file first.", gr.update(visible=False)

        excel_path, message = process_xml_file(file)

        if excel_path and os.path.exists(excel_path):
            return gr.update(value=excel_path, visible=True), message, gr.update(visible=True)
        else:
            return None, message, gr.update(visible=False)


    process_btn.click(
        handle_process,
        inputs=[xml_input],
        outputs=[download_output, status_output, download_output]
    )

    # Example footer
    gr.HTML("""
        <div style="text-align: center; padding: 2rem; margin-top: 2rem; border-top: 1px solid #334155;">
            <p style="color: #cbd5e1;">
                🔒 Your file is processed locally and not stored on any server
            </p>
        </div>
    """)

# Launch the app
if __name__ == "__main__":
    demo.launch(server_name="127.0.0.1", share=False)  # Gradio will find a free port