"""
Streamlined Generator for COMM502 Final Lab Project W26
Generates:
1. COMM502_Final_Project_Report_Mazen_Altelbany.docx (Reduced to needed stuff only)
2. COMM502_Final_Project_Report_Mazen_Altelbany.pdf  (Reduced to needed stuff only)
3. Project_Explanation.pdf
4. Code_Step_by_Step_Explanation.pdf
5. Report_Explanation.pdf
"""

import os
import sys
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

from reportlab.lib.pagesizes import letter
from reportlab.lib import colors
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image, Preformatted, PageBreak, KeepTogether, HRFlowable
)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.pdfgen import canvas

BASE_DIR = r"e:\University\comm theory\part 2"
os.chdir(BASE_DIR)

# ----------------------------------------------------------------------
# Canvases for PDF headers / footers
# ----------------------------------------------------------------------
class SimpleStudentCanvas(canvas.Canvas):
    def __init__(self, *args, **kwargs):
        super(SimpleStudentCanvas, self).__init__(*args, **kwargs)
        self._saved_page_states = []

    def showPage(self):
        self._saved_page_states.append(dict(self.__dict__))
        self._startPage()

    def save(self):
        num_pages = len(self._saved_page_states)
        for state in self._saved_page_states:
            self.__dict__.update(state)
            self.draw_page_number(num_pages)
            canvas.Canvas.showPage(self)
        canvas.Canvas.save(self)

    def draw_page_number(self, page_count):
        self.saveState()
        self.setFont("Times-Roman", 9)
        self.setFillColor(colors.HexColor("#333333"))
        page_text = f"Page {self._pageNumber} of {page_count}"
        self.drawRightString(612 - 54, 30, page_text)
        self.drawString(54, 30, "COMM502 Final Lab Project Report - Group 12371")
        self.setStrokeColor(colors.HexColor("#888888"))
        self.setLineWidth(0.5)
        self.line(54, 40, 612 - 54, 40)
        self.restoreState()


class GuideCanvas(canvas.Canvas):
    def __init__(self, *args, **kwargs):
        self.guide_title = kwargs.pop('guide_title', "COMM502 Study Guide")
        super(GuideCanvas, self).__init__(*args, **kwargs)
        self._saved_page_states = []

    def showPage(self):
        self._saved_page_states.append(dict(self.__dict__))
        self._startPage()

    def save(self):
        num_pages = len(self._saved_page_states)
        for state in self._saved_page_states:
            self.__dict__.update(state)
            self.draw_page_number(num_pages)
            canvas.Canvas.showPage(self)
        canvas.Canvas.save(self)

    def draw_page_number(self, page_count):
        self.saveState()
        self.setFont("Helvetica", 9)
        self.setFillColor(colors.HexColor("#444444"))
        page_text = f"Page {self._pageNumber} of {page_count}"
        self.drawRightString(612 - 54, 30, page_text)
        self.drawString(54, 30, self.guide_title)
        self.setStrokeColor(colors.HexColor("#003366"))
        self.setLineWidth(0.75)
        self.line(54, 40, 612 - 54, 40)
        self.restoreState()


def make_guide_canvas_class(title_str):
    class CustomGuideCanvas(GuideCanvas):
        def __init__(self, *args, **kwargs):
            kwargs['guide_title'] = title_str
            super(CustomGuideCanvas, self).__init__(*args, **kwargs)
    return CustomGuideCanvas


# ----------------------------------------------------------------------
# 1. STREAMLINED STUDENT REPORT (.docx)
# ----------------------------------------------------------------------
def build_report_docx():
    print("Building streamlined Word document (.docx)...")
    doc = docx.Document()
    
    for s in doc.sections:
        s.top_margin = Inches(0.8)
        s.bottom_margin = Inches(0.8)
        s.left_margin = Inches(0.8)
        s.right_margin = Inches(0.8)

    style = doc.styles['Normal']
    font = style.font
    font.name = 'Times New Roman'
    font.size = Pt(11)
    font.color.rgb = RGBColor(0, 0, 0)

    def add_p(text="", bold=False, italic=False, align=WD_ALIGN_PARAGRAPH.LEFT, space_after=4, font_size=11):
        p = doc.add_paragraph()
        p.alignment = align
        p.paragraph_format.space_after = Pt(space_after)
        p.paragraph_format.line_spacing = 1.15
        if text:
            run = p.add_run(text)
            run.bold = bold
            run.italic = italic
            run.font.size = Pt(font_size)
            run.font.name = 'Times New Roman'
        return p

    def add_h1(text):
        return add_p(text, bold=True, space_after=6, font_size=12.5)

    def add_h2(text):
        return add_p(text, bold=True, space_after=4, font_size=11.5)

    # Title & Header
    add_p("COMM502 - Communication Theory", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=2, font_size=15)
    add_p("Final Lab Project Report (Winter 2026)", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=2, font_size=13)
    add_p("Simulation of Digital Communication Block", italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=10, font_size=12)

    # Group Members Table
    members_data = [
        ["Group Member Name", "Student ID"],
        ["Mazen Altelbany", "64-12371"],
        ["Suhad Eyhab Rasheed", "64-31506"],
        ["Sama Ismael Ahel", "64-19880"]
    ]
    t_mem = doc.add_table(rows=len(members_data), cols=2)
    t_mem.alignment = WD_TABLE_ALIGNMENT.CENTER
    for r_idx, row in enumerate(members_data):
        for c_idx, cell_value in enumerate(row):
            cell = t_mem.rows[r_idx].cells[c_idx]
            cell.text = cell_value
            p_cell = cell.paragraphs[0]
            p_cell.paragraph_format.space_after = Pt(2)
            run = p_cell.runs[0]
            run.font.name = 'Times New Roman'
            run.font.size = Pt(10)
            if r_idx == 0:
                run.bold = True
    add_p("", space_after=6)

    # 1. Given & Parameters
    add_h1("1. Given Parameters & Input Signal")
    add_p("From the group members' IDs:")
    add_p("- a = largest non-zero digit = 9  (from ID 64-19880)")
    add_p("- b = smallest non-zero digit = 1  (present in all three IDs)")
    add_p("Input sinusoidal signal formula:")
    add_p("x(t) = 9*sin(0.5*pi*t) + 9*cos(0.3*pi*t),   for t = 0 : 0.1 : 30 sec", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6)
    add_p("Sampling factor: Ns = 3 (taking 1 sample every 3 samples, giving 101 samples from 301 continuous points).")
    add_p("Quantization levels tested: L = 2, 4, and 16 using uniform quantizer.")
    add_p("Channel: Noiseless channel.")

    # 2. Values & Calculations (Requirements 11 & 12)
    add_h1("2. Simulation Results & Calculations (Requirements 11 & 12)")
    add_p("The table below presents the simulation results for L = 2, 4, and 16:")

    results_data = [
        ["L", "Step (delta)", "Fixed Bits (R)", "Entropy (H)", "Avg Length (L_avg)", "Efficiency (eta)", "Compression Rate (Savings)", "Compression Ratio (CR)"],
        ["2", "17.6724", "1 bit", "0.9965 b/s", "1.0000 b/s", "99.65 %", "0.00 %", "1.0000"],
        ["4", "8.8362", "2 bits", "1.9758 b/s", "2.0000 b/s", "98.79 %", "0.00 %", "1.0000"],
        ["16", "2.2091", "4 bits", "3.8548 b/s", "3.8911 b/s", "99.07 %", "2.72 %", "1.0280"]
    ]
    t_res = doc.add_table(rows=len(results_data), cols=8)
    t_res.alignment = WD_TABLE_ALIGNMENT.CENTER
    for r_idx, row in enumerate(results_data):
        for c_idx, cell_value in enumerate(row):
            cell = t_res.rows[r_idx].cells[c_idx]
            cell.text = cell_value
            p_cell = cell.paragraphs[0]
            p_cell.paragraph_format.space_after = Pt(2)
            run = p_cell.runs[0]
            run.font.name = 'Times New Roman'
            run.font.size = Pt(9.5)
            if r_idx == 0:
                run.bold = True
    add_p("", space_after=6)

    add_p("Requirement 11 - Efficiency Calculation:", bold=True)
    add_p("Efficiency eta = (H / L_avg) * 100%")
    add_p("- L = 2:  eta = (0.9965 / 1.0000) * 100% = 99.65 %")
    add_p("- L = 4:  eta = (1.9758 / 2.0000) * 100% = 98.79 %")
    add_p("- L = 16: eta = (3.8548 / 3.8911) * 100% = 99.07 %")

    add_p("Requirement 12 - Compression Rate Calculation:", bold=True)
    add_p("Compression Rate (Percentage Space Savings) = [1 - (L_avg / R)] * 100%")
    add_p("Compression Ratio (CR) = R / L_avg")
    add_p("- L = 2:  R = 1, L_avg = 1.0000  -->  Rate = 0.00 %,  CR = 1.0000")
    add_p("- L = 4:  R = 2, L_avg = 2.0000  -->  Rate = 0.00 %,  CR = 1.0000")
    add_p("- L = 16: R = 4, L_avg = 3.8911  -->  Rate = 2.72 %,  CR = 1.0280 (saving 11 bits: 393 bits vs 404 bits)")
    add_p("Note: At the sampling stage, downsampling with Ns = 3 reduces samples from 301 to 101, giving a 3:1 (66.4%) data compression.")

    # 3. Output Figures (Requirements 8 & 9)
    doc.add_page_break()
    add_h1("3. Output Figures (Requirements 8 & 9)")
    
    add_p("Requirement 8: Plot of input and output signals on the same figure for each quantization level:", bold=True)
    
    p_l2 = os.path.join(BASE_DIR, "input_vs_output_L2.png")
    if os.path.exists(p_l2):
        doc.add_picture(p_l2, width=Inches(5.6))
        add_p("Figure 1: Input signal x(t) and Reconstructed Output x_out(t) for L = 2 (Ns = 3).", italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8, font_size=9.5)

    p_l4 = os.path.join(BASE_DIR, "input_vs_output_L4.png")
    if os.path.exists(p_l4):
        doc.add_picture(p_l4, width=Inches(5.6))
        add_p("Figure 2: Input signal x(t) and Reconstructed Output x_out(t) for L = 4 (Ns = 3).", italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8, font_size=9.5)

    p_l16 = os.path.join(BASE_DIR, "input_vs_output_L16.png")
    if os.path.exists(p_l16):
        doc.add_picture(p_l16, width=Inches(5.6))
        add_p("Figure 3: Input signal x(t) and Reconstructed Output x_out(t) for L = 16 (Ns = 3).", italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8, font_size=9.5)

    p_all = os.path.join(BASE_DIR, "input_vs_output_all_levels.png")
    if os.path.exists(p_all):
        doc.add_picture(p_all, width=Inches(5.6))
        add_p("Figure 4: Comparative 3-panel display of Input x(t) and Reconstructed Output x_out(t) for all levels (L = 2, 4, 16).", italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8, font_size=9.5)

    add_p("Requirement 9: Plot of Huffman coding efficiency versus number of quantization levels:", bold=True)
    p_eff = os.path.join(BASE_DIR, "efficiency_vs_levels.png")
    if os.path.exists(p_eff):
        doc.add_picture(p_eff, width=Inches(5.6))
        add_p("Figure 5: Huffman Coding Efficiency (%) vs Number of Quantization Levels (L).", italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=10, font_size=9.5)

    # 4. Comments & Questions (Requirement 10)
    doc.add_page_break()
    add_h1("4. Discussion & Comments (Requirement 10)")
    
    add_p("10.1 Why is there a difference between the input and output signals?", bold=True)
    add_p("The difference between input x(t) and reconstructed output x_out(t) is caused by two operations:")
    add_p("1. Sampling (Time Discretization): Downsampling by Ns = 3 records values only once every 0.3 s. Intermediate continuous values between sampling points are omitted. Zero-Order Hold (ZOH) holds the sample value constant, creating a staircase shape instead of a smooth curve.")
    add_p("2. Quantization (Amplitude Discretization): Uniform quantization rounds continuous amplitudes into L discrete representation levels. The rounding difference e(t) = x(t) - x_q(t) is quantization noise. For L = 2, the step size delta = 17.67 is very large, causing large error (MSE = 29.91). For L = 16, delta = 2.21 is small, so the error drops significantly (MSE = 0.42).")
    add_p("Note: Huffman source coding and the noiseless channel are completely lossless and introduce zero difference between input and output.")

    add_p("10.2 Multiple ways to enhance the approximation of the output figure:", bold=True)
    add_p("1. Increase the number of quantization levels (L): For example L = 32 or 64. This reduces the step size delta, cutting quantization noise variance (proportional to delta^2 / 12) by a factor of 4 for each additional bit.")
    add_p("2. Decrease the sampling factor Ns (Increase sampling rate): For example using Ns = 1 (sampling at 0.1 s) or higher oversampling captures more points per cycle and reduces tracking error.")
    add_p("3. Use an analog low-pass reconstruction filter (Sinc interpolation): Passing the discrete samples through an ideal low-pass filter eliminates the staircase steps and smoothly reconstructs the sinusoidal curve.")
    add_p("4. Use Non-Uniform Quantization (e.g. Lloyd-Max): Sinusoidal signals spend more time near the peaks. Placing more quantization levels in high-density regions minimizes the mean squared error for the same number of bits.")

    # 5. MATLAB Code
    doc.add_page_break()
    add_h1("5. MATLAB Code (Mazen_Altelbany.m)")
    add_p("Complete single-file MATLAB code (includes main script and all local functions at the bottom):")
    
    code_file = "Mazen_Altelbany.m"
    if os.path.exists(code_file):
        with open(code_file, 'r', encoding='utf-8') as f:
            code_text = f.read()
        p_code = doc.add_paragraph()
        p_code.paragraph_format.space_after = Pt(2)
        run_code = p_code.add_run(code_text)
        run_code.font.name = 'Consolas'
        run_code.font.size = Pt(7.5)

    docx_path = os.path.join(BASE_DIR, "COMM502_Final_Project_Report_Mazen_Altelbany.docx")
    doc.save(docx_path)
    print(f"Successfully saved streamlined Word report: {docx_path}")
    return docx_path


# ----------------------------------------------------------------------
# 2. STREAMLINED STUDENT REPORT PDF
# ----------------------------------------------------------------------
def build_report_pdf():
    print("Building streamlined student report PDF...")
    pdf_path = os.path.join(BASE_DIR, "COMM502_Final_Project_Report_Mazen_Altelbany.pdf")
    doc = SimpleDocTemplate(
        pdf_path,
        pagesize=letter,
        leftMargin=50, rightMargin=50,
        topMargin=46, bottomMargin=46
    )
    
    styles = getSampleStyleSheet()
    
    p_title = ParagraphStyle('RepTitle', fontName='Times-Bold', fontSize=14, leading=17, alignment=1, spaceAfter=2)
    p_sub = ParagraphStyle('RepSub', fontName='Times-Bold', fontSize=12, leading=15, alignment=1, spaceAfter=2)
    p_sub_it = ParagraphStyle('RepSubIt', fontName='Times-Italic', fontSize=10.5, leading=13.5, alignment=1, spaceAfter=8)
    
    h1 = ParagraphStyle('RepH1', fontName='Times-Bold', fontSize=11.5, leading=14.5, spaceBefore=8, spaceAfter=4, keepWithNext=True)
    body = ParagraphStyle('RepBody', fontName='Times-Roman', fontSize=9.5, leading=13, spaceAfter=4)
    body_bold = ParagraphStyle('RepBodyBold', fontName='Times-Bold', fontSize=9.5, leading=13, spaceAfter=2)
    body_center = ParagraphStyle('RepBodyCenter', fontName='Times-Bold', fontSize=9.5, leading=13, alignment=1, spaceAfter=4)
    caption = ParagraphStyle('RepCaption', fontName='Times-Italic', fontSize=8.5, leading=11.5, alignment=1, spaceAfter=6)
    code_style = ParagraphStyle('RepCode', fontName='Courier', fontSize=5.5, leading=6.4, spaceAfter=2)
    
    th_style = ParagraphStyle('RepTH', fontName='Times-Bold', fontSize=8.5, leading=10.5, alignment=1)
    td_style = ParagraphStyle('RepTD', fontName='Times-Roman', fontSize=8.5, leading=10.5, alignment=1)

    story = []

    # Title & Header
    story.append(Paragraph("COMM502 - Communication Theory", p_title))
    story.append(Paragraph("Final Lab Project Report (Winter 2026)", p_sub))
    story.append(Paragraph("Simulation of Digital Communication Block", p_sub_it))
    story.append(HRFlowable(width="100%", thickness=1, color=colors.black, spaceBefore=1, spaceAfter=6))

    # Group Members Table
    members_data = [
        [Paragraph("Group Member Name", th_style), Paragraph("Student ID", th_style)],
        [Paragraph("Mazen Altelbany", td_style), Paragraph("64-12371", td_style)],
        [Paragraph("Suhad Eyhab Rasheed", td_style), Paragraph("64-31506", td_style)],
        [Paragraph("Sama Ismael Ahel", td_style), Paragraph("64-19880", td_style)]
    ]
    t_mem = Table(members_data, colWidths=[280, 232])
    t_mem.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor("#f0f0f0")),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 2),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 2),
    ]))
    story.append(t_mem)
    story.append(Spacer(1, 6))

    # 1. Given & Parameters
    story.append(Paragraph("1. Given Parameters & Input Signal", h1))
    story.append(Paragraph("From the group members' student IDs:<br/>"
                           "&bull; <b>a</b> = largest non-zero digit = <b>9</b> (from ID 64-19880)<br/>"
                           "&bull; <b>b</b> = smallest non-zero digit = <b>1</b> (present in all three IDs)", body))
    story.append(Paragraph("Input sinusoidal signal formula:", body))
    story.append(Paragraph("x(t) = 9&middot;sin(0.5&pi;t) + 9&middot;cos(0.3&pi;t), &nbsp;&nbsp; for t = 0 : 0.1 : 30 sec", body_center))
    story.append(Paragraph("&bull; <b>Sampling factor:</b> Ns = 3 (taking 1 sample every 3 samples &rarr; 101 samples from 301 continuous points).<br/>"
                           "&bull; <b>Quantization:</b> Uniform quantizer tested for L = 2, 4, and 16 levels.<br/>"
                           "&bull; <b>Encoder & Channel:</b> Level numbering (0 to L-1), Huffman source coding, noiseless channel.", body))

    # 2. Results & Calculations Table (Req 11 & 12)
    story.append(Paragraph("2. Simulation Results & Calculations (Requirements 11 & 12)", h1))
    story.append(Paragraph("Summary of values obtained from MATLAB simulation:", body))

    res_headers = [
        Paragraph("L", th_style), Paragraph("Step (&Delta;)", th_style), Paragraph("PCM Bits", th_style),
        Paragraph("Entropy (H)", th_style), Paragraph("Avg Len", th_style), Paragraph("Efficiency", th_style),
        Paragraph("Compression Rate", th_style), Paragraph("CR", th_style)
    ]
    res_rows = [
        res_headers,
        [Paragraph("2", td_style), Paragraph("17.6724", td_style), Paragraph("1 bit", td_style), Paragraph("0.9965 b/s", td_style), Paragraph("1.0000 b/s", td_style), Paragraph("99.65 %", td_style), Paragraph("0.00 %", td_style), Paragraph("1.0000", td_style)],
        [Paragraph("4", td_style), Paragraph("8.8362", td_style), Paragraph("2 bits", td_style), Paragraph("1.9758 b/s", td_style), Paragraph("2.0000 b/s", td_style), Paragraph("98.79 %", td_style), Paragraph("0.00 %", td_style), Paragraph("1.0000", td_style)],
        [Paragraph("16", td_style), Paragraph("2.2091", td_style), Paragraph("4 bits", td_style), Paragraph("3.8548 b/s", td_style), Paragraph("3.8911 b/s", td_style), Paragraph("99.07 %", td_style), Paragraph("2.72 %", td_style), Paragraph("1.0280", td_style)]
    ]
    t_res_pdf = Table(res_rows, colWidths=[25, 62, 58, 70, 65, 68, 96, 68])
    t_res_pdf.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor("#f0f0f0")),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 2),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 2),
    ]))
    story.append(t_res_pdf)
    story.append(Spacer(1, 4))

    story.append(Paragraph("<b>Requirement 11 - Efficiency Calculation:</b> &nbsp; &eta; = (H / L_avg) &times; 100%<br/>"
                           "&bull; L = 2: &eta; = (0.9965 / 1.0000) &times; 100% = <b>99.65 %</b><br/>"
                           "&bull; L = 4: &eta; = (1.9758 / 2.0000) &times; 100% = <b>98.79 %</b><br/>"
                           "&bull; L = 16: &eta; = (3.8548 / 3.8911) &times; 100% = <b>99.07 %</b>", body))

    story.append(Paragraph("<b>Requirement 12 - Compression Rate Calculation:</b><br/>"
                           "&bull; Compression Rate (Space Savings) = [1 - (L_avg / R)] &times; 100% &nbsp;|&nbsp; Compression Ratio (CR) = R / L_avg<br/>"
                           "&bull; L = 2: R = 1, L_avg = 1.0000 &rarr; <b>Rate = 0.00 %, CR = 1.0000</b><br/>"
                           "&bull; L = 4: R = 2, L_avg = 2.0000 &rarr; <b>Rate = 0.00 %, CR = 1.0000</b><br/>"
                           "&bull; L = 16: R = 4, L_avg = 3.8911 &rarr; <b>Rate = 2.72 %, CR = 1.0280</b> (uses 393 bits vs 404 fixed bits, saving 11 bits).<br/>"
                           "<i>Note:</i> Downsampling with Ns = 3 reduces samples from 301 to 101, yielding a 3:1 (66.4%) compression factor at the sampling stage.", body))

    # Page 2: Output Figures (Req 8) - L = 2 and L = 4
    story.append(PageBreak())
    story.append(Paragraph("3. Output Figures (Requirements 8 & 9)", h1))
    story.append(Paragraph("<b>Requirement 8: Plot of input and output signals on the same figure for each quantization level:</b>", body_bold))
    
    p_l2 = os.path.join(BASE_DIR, "input_vs_output_L2.png")
    if os.path.exists(p_l2):
        story.append(Image(p_l2, width=440, height=248))
        story.append(Paragraph("Figure 1: Input signal x(t) and Reconstructed Output x_out(t) for L = 2 (Ns = 3).", caption))

    story.append(Spacer(1, 8))
    p_l4 = os.path.join(BASE_DIR, "input_vs_output_L4.png")
    if os.path.exists(p_l4):
        story.append(Image(p_l4, width=440, height=248))
        story.append(Paragraph("Figure 2: Input signal x(t) and Reconstructed Output x_out(t) for L = 4 (Ns = 3).", caption))

    # Page 3: Output Figures (Req 8) - L = 16 and Combined Comparison
    story.append(PageBreak())
    p_l16 = os.path.join(BASE_DIR, "input_vs_output_L16.png")
    if os.path.exists(p_l16):
        story.append(Image(p_l16, width=440, height=248))
        story.append(Paragraph("Figure 3: Input signal x(t) and Reconstructed Output x_out(t) for L = 16 (Ns = 3).", caption))

    story.append(Spacer(1, 8))
    p_all = os.path.join(BASE_DIR, "input_vs_output_all_levels.png")
    if os.path.exists(p_all):
        story.append(Image(p_all, width=420, height=326))
        story.append(Paragraph("Figure 4: Comparative 3-panel display of Input x(t) and Reconstructed Output x_out(t) for all levels (L = 2, 4, 16).", caption))

    # Page 4: Requirement 9 (Efficiency Plot) & Requirement 10 (Discussion & Comments)
    story.append(PageBreak())
    story.append(Paragraph("<b>Requirement 9: Plot of Huffman coding efficiency versus number of quantization levels:</b>", body_bold))
    p_eff = os.path.join(BASE_DIR, "efficiency_vs_levels.png")
    if os.path.exists(p_eff):
        story.append(Image(p_eff, width=420, height=268))
        story.append(Paragraph("Figure 5: Huffman Coding Efficiency (%) vs Number of Quantization Levels (L).", caption))

    story.append(Spacer(1, 10))
    story.append(Paragraph("4. Discussion & Comments (Requirement 10)", h1))
    
    story.append(Paragraph("<b>10.1 Why is there a difference between the input and output signals?</b>", body_bold))
    story.append(Paragraph("The difference between input x(t) and output x_out(t) is caused by two lossy operations:<br/>"
                           "1. <b>Sampling (Time Discretization):</b> Taking 1 sample every Ns = 3 points discards all continuous values between sampling instants (Ts = 0.3 s). Zero-Order Hold (ZOH) holds each sample constant, creating a stepped staircase rather than a smooth curve.<br/>"
                           "2. <b>Quantization (Amplitude Discretization):</b> Uniform quantization rounds continuous voltage values to L discrete levels. The rounding error e(t) = x(t) - x_q(t) is quantization noise. For L = 2, step size &Delta; = 17.67 is huge, causing large error (MSE = 29.91). For L = 16, &Delta; shrinks to 2.21, significantly reducing error (MSE = 0.42).<br/>"
                           "<i>Note:</i> Huffman coding and the noiseless channel are completely lossless and introduce zero distortion.", body))

    story.append(Paragraph("<b>10.2 Multiple ways to enhance the approximation of the output figure:</b>", body_bold))
    story.append(Paragraph("1. <b>Increase quantization levels (L):</b> For example L = 32 or 64. This reduces step size &Delta;, cutting quantization noise variance (&Delta;<sup>2</sup>/12) by a factor of 4 for each additional bit.<br/>"
                           "2. <b>Decrease sampling factor Ns (Increase sampling rate):</b> For example Ns = 1 (sampling at 0.1 s) or higher oversampling captures more points per cycle, reducing tracking error.<br/>"
                           "3. <b>Use an analog low-pass reconstruction filter (Sinc interpolation):</b> Passing the discrete samples through an ideal low-pass filter eliminates the staircase harmonics and smoothly interpolates between points.<br/>"
                           "4. <b>Use Non-Uniform Quantization (Lloyd-Max):</b> Places more quantization levels in high-density amplitude regions (near sinusoidal peaks), minimizing mean squared error for the same bit budget.", body))

    # Page 4: MATLAB Code
    story.append(PageBreak())
    story.append(Paragraph("5. MATLAB Code (Mazen_Altelbany.m)", h1))
    story.append(Paragraph("Complete single-file MATLAB code (main script + local functions at the bottom):", body))
    
    code_file = "Mazen_Altelbany.m"
    if os.path.exists(code_file):
        with open(code_file, 'r', encoding='utf-8') as f:
            code_text = f.read()
        story.append(Preformatted(code_text, code_style))

    doc.build(story, canvasmaker=SimpleStudentCanvas)
    print(f"Successfully saved streamlined PDF report: {pdf_path}")
    return pdf_path


# ----------------------------------------------------------------------
# 3. BUILD PDF 1: PROJECT EXPLANATION GUIDE
# ----------------------------------------------------------------------
def build_project_explanation_pdf():
    print("Building Project Explanation PDF...")
    pdf_path = os.path.join(BASE_DIR, "Project_Explanation.pdf")
    doc = SimpleDocTemplate(
        pdf_path,
        pagesize=letter,
        leftMargin=48, rightMargin=48,
        topMargin=46, bottomMargin=46
    )
    
    title_style = ParagraphStyle('ExpTitle', fontName='Helvetica-Bold', fontSize=16, leading=20, alignment=1, textColor=colors.HexColor("#003366"), spaceAfter=4)
    sub_style = ParagraphStyle('ExpSub', fontName='Helvetica-Bold', fontSize=11, leading=14, alignment=1, textColor=colors.HexColor("#333333"), spaceAfter=10)
    
    h1 = ParagraphStyle('ExpH1', fontName='Helvetica-Bold', fontSize=11.5, leading=15, textColor=colors.HexColor("#003366"), spaceBefore=8, spaceAfter=4, keepWithNext=True)
    h2 = ParagraphStyle('ExpH2', fontName='Helvetica-Bold', fontSize=10, leading=13.5, textColor=colors.HexColor("#005599"), spaceBefore=6, spaceAfter=2, keepWithNext=True)
    body = ParagraphStyle('ExpBody', fontName='Helvetica', fontSize=9, leading=12.5, spaceAfter=4)
    body_bold = ParagraphStyle('ExpBodyBold', fontName='Helvetica-Bold', fontSize=9, leading=12.5, spaceAfter=2)
    callout = ParagraphStyle('ExpCallout', fontName='Helvetica-Oblique', fontSize=8.5, leading=12, backColor=colors.HexColor("#f0f4f8"), borderColor=colors.HexColor("#003366"), borderWidth=1, borderPadding=5, spaceBefore=3, spaceAfter=6)

    story = []

    story.append(Paragraph("COMM502 - Communication Theory | Final Lab Project", title_style))
    story.append(Paragraph("Complete Conceptual and Theoretical Project Guide", sub_style))
    story.append(HRFlowable(width="100%", thickness=1.2, color=colors.HexColor("#003366"), spaceBefore=1, spaceAfter=6))

    story.append(Paragraph("<b>About This Document:</b> This guide provides a student-friendly explanation of the entire communication project. It breaks down the theory of every block, explains all formulas, details the exact answers to the required project questions, and prepares you for oral viva questions in office C4.329.", callout))

    story.append(Paragraph("1. The Big Picture: What Are We Simulating?", h1))
    story.append(Paragraph("The communication block cascade simulated in this project converts a continuous-time sinusoidal waveform into digital bits, compresses it using Huffman source coding, transmits it over a noiseless channel, and reconstructs the waveform at the receiver.", body))
    story.append(Paragraph("<b>Block Chain:</b> Input x(t) &rarr; Sampler (Ns = 3) &rarr; Uniform Quantizer (L = 2, 4, 16) &rarr; Symbol Encoder (0 to L-1) &rarr; Huffman Source Encoder &rarr; Noiseless Channel &rarr; Huffman Source Decoder &rarr; Level Decoder &rarr; Reconstructed Output x_out(t).", body))

    story.append(Paragraph("2. Group Parameters & Input Signal Derivation", h1))
    story.append(Paragraph("From group member student IDs (64-12371, 64-31506, 64-19880):<br/>"
                           "&bull; <b>a</b>: Largest non-zero digit = <b>9</b> (from ID 64-19880)<br/>"
                           "&bull; <b>b</b>: Smallest non-zero digit = <b>1</b> (present in all IDs)<br/>"
                           "Input signal: <b>x(t) = 9&middot;sin(0.5&pi;t) + 9&middot;cos(0.3&pi;t), &nbsp; t &isin; [0, 30] s</b><br/>"
                           "Maximum frequency: f_max = 0.25 Hz. Nyquist rate: 2&middot;f_max = 0.5 Hz. Sampling frequency with Ns = 3 (Ts = 0.3 s) is fs = 3.33 Hz (6.67 times Nyquist), avoiding aliasing.", body))

    story.append(Paragraph("3. Detailed Theory of Each Communication Block", h1))
    story.append(Paragraph("3.1 Sampler (Time Discretization)", h2))
    story.append(Paragraph("Downsamples x(t) by taking 1 sample every Ns = 3 samples, reducing 301 points to 101 discrete points.", body))

    story.append(Paragraph("3.2 Uniform Quantizer (Amplitude Discretization)", h2))
    story.append(Paragraph("Divides signal range into L equal intervals of width &Delta; = (x_max - x_min) / L. Representation levels are midpoints: levels(k) = x_min + (k - 0.5)&middot;&Delta;. Theoretical quantization noise variance is &Delta;<sup>2</sup>/12. Doubling L halves &Delta; and cuts noise power by 4 (providing a 6 dB SQNR gain per bit).", body))

    story.append(Paragraph("3.3 Symbol Encoder", h2))
    story.append(Paragraph("Assigns each quantization interval an integer level number: Level 1 &rarr; 0, Level 2 &rarr; 1, ..., Level L &rarr; (L - 1).", body))

    story.append(Paragraph("3.4 Huffman Source Encoder (Lossless Compression)", h2))
    story.append(Paragraph("Constructs a binary prefix-free tree based on empirical symbol probabilities. Frequent levels get shorter codewords and rare levels get longer codewords, minimizing the average codeword length.", body))

    story.append(Paragraph("3.5 Noiseless Channel & Receiver Decoding", h2))
    story.append(Paragraph("The channel has zero bit errors (rx_bits = tx_bits). Huffman decoder reconstructs the exact symbol sequence, and the output decoder maps symbols to voltage midpoints.", body))

    story.append(Paragraph("4. Core Performance Formulas Explained", h1))
    story.append(Paragraph("&bull; <b>Entropy:</b> H(X) = -&sum; p<sub>i</sub> log<sub>2</sub>(p<sub>i</sub>) [bits/symbol] (theoretical lower bound)<br/>"
                           "&bull; <b>Average Length:</b> L_avg = &sum; p<sub>i</sub> l<sub>i</sub> [bits/symbol]<br/>"
                           "&bull; <b>Coding Efficiency:</b> &eta; = (H / L_avg) &times; 100%<br/>"
                           "&bull; <b>Compression Rate (Savings):</b> [1 - (L_avg / R)] &times; 100%<br/>"
                           "&bull; <b>Compression Ratio:</b> CR = R / L_avg", body))

    story.append(Paragraph("5. Answers to Project Questions (In-Depth)", h1))
    story.append(Paragraph("<b>Question 10: Difference Between Input and Output & Enhancement Ways</b><br/>"
                           "<i>Why do input and output differ?</i> Sampling discretization in time (ZOH staircase) and quantization noise in amplitude. Huffman coding and noiseless channel introduce zero distortion.<br/>"
                           "<i>Four Enhancement Ways:</i> 1) Increase L (reduces &Delta; and noise variance). 2) Decrease Ns (finer time resolution). 3) Use analog low-pass reconstruction filter (sinc interpolation eliminates staircase). 4) Non-uniform quantization (Lloyd-Max).", body))
    story.append(Paragraph("<b>Question 11: Efficiency of the Compression Code</b><br/>"
                           "L = 2: H = 0.9965, L_avg = 1.0000 &rarr; &eta; = 99.65%. L = 4: H = 1.9758, L_avg = 2.0000 &rarr; &eta; = 98.79%. L = 16: H = 3.8548, L_avg = 3.8911 &rarr; &eta; = 99.07%. All > 98.7%, proving near-optimal coding.", body))
    story.append(Paragraph("<b>Question 12: Compression Rate and Compression Ratio</b><br/>"
                           "L = 2: R = 1, CR = 1.0000, Savings = 0.00%. L = 4: R = 2, CR = 1.0000, Savings = 0.00%. L = 16: R = 4, L_avg = 3.8911 &rarr; CR = 1.0280, Savings = 2.72% (saves 11 bits). Sampling provides an additional 3:1 (66.4%) compression factor.", body))

    story.append(Paragraph("6. Viva & Oral Exam Q&A Preparation (Office C4.329)", h1))
    qa_list = [
        ("Q1: Why did you put all code into a single .m file?",
         "Submitting a single self-contained file (Mazen_Altelbany.m) prevents path errors, missing script dependencies, and toolbox incompatibility. MATLAB supports defining local functions at the bottom of a script, making the submission clean, robust, and portable."),
        ("Q2: Why did you get 0% compression savings for L = 2 and L = 4, but 2.72% for L = 16?",
         "For L = 2, only 2 symbols exist, so minimum binary length is 1 bit ('0' and '1'), matching fixed length. For L = 4, the 4 intervals have balanced probabilities (~0.20-0.32), so Huffman assigns 2 bits to each ('00', '01', '10', '11'), equaling fixed 2 bits. At L = 16, probabilities vary (0.02 to 0.11), allowing Huffman to assign 3-bit codes to frequent levels and 5-bit codes to rare ones, achieving L_avg = 3.89 bits < 4 bits, saving 2.72%."),
        ("Q3: Does Huffman coding introduce distortion to the signal?",
         "No, Huffman coding is strictly lossless. Decoded symbols match transmitted symbols 100%. All distortion comes purely from quantization and sampling."),
        ("Q4: What would happen if the channel had noise (bit errors)?",
         "A bit error in variable-length codes can desynchronize the decoder, causing error propagation. Channel coding (e.g. Hamming, Reed-Solomon) must be added to protect bits."),
        ("Q5: Why does Mean Squared Error drop so sharply between L = 2, 4, and 16?",
         "Quantization noise variance is proportional to delta^2 / 12. Doubling L halves delta and cuts MSE by 4 (from 29.91 to 7.31). Quadrupling L (4 to 16) cuts MSE by 4^2 = 16 times (7.31 to 0.42)."),
        ("Q6: What is the Nyquist rate of our input signal, and are we satisfying it?",
         "Highest frequency is f_max = 0.25 Hz. Nyquist rate is 0.5 Hz. Our sampling frequency is fs = 1/0.3 = 3.33 Hz, which is 6.67 times Nyquist, safely avoiding aliasing.")
    ]

    for q, a in qa_list:
        story.append(Paragraph(f"<b>{q}</b>", body_bold))
        story.append(Paragraph(f"<i>{a}</i>", body))
        story.append(Spacer(1, 2))

    custom_canvas = make_guide_canvas_class("COMM502 Final Lab Project | Project Conceptual Guide")
    doc.build(story, canvasmaker=custom_canvas)
    print(f"Successfully saved Project Explanation PDF: {pdf_path}")
    return pdf_path


# ----------------------------------------------------------------------
# 4. BUILD PDF 2: CODE STEP-BY-STEP LINE-BY-LINE EXPLANATION
# ----------------------------------------------------------------------
def build_code_explanation_pdf():
    print("Building Code Step-by-Step Explanation PDF...")
    pdf_path = os.path.join(BASE_DIR, "Code_Step_by_Step_Explanation.pdf")
    doc = SimpleDocTemplate(
        pdf_path,
        pagesize=letter,
        leftMargin=50, rightMargin=50,
        topMargin=48, bottomMargin=48
    )
    
    title_style = ParagraphStyle('CodeTitle', fontName='Helvetica-Bold', fontSize=16, leading=20, alignment=1, textColor=colors.HexColor("#003366"), spaceAfter=5)
    sub_style = ParagraphStyle('CodeSub', fontName='Helvetica-Bold', fontSize=11, leading=14, alignment=1, textColor=colors.HexColor("#333333"), spaceAfter=10)
    
    h1 = ParagraphStyle('CodeH1', fontName='Helvetica-Bold', fontSize=11.5, leading=15, textColor=colors.HexColor("#003366"), spaceBefore=9, spaceAfter=4, keepWithNext=True)
    h2 = ParagraphStyle('CodeH2', fontName='Helvetica-Bold', fontSize=10, leading=13.5, textColor=colors.HexColor("#005599"), spaceBefore=6, spaceAfter=2, keepWithNext=True)
    body = ParagraphStyle('CodeBody', fontName='Helvetica', fontSize=9, leading=12.5, spaceAfter=4)
    code_snippet = ParagraphStyle('CodeSnippet', fontName='Courier-Bold', fontSize=8, leading=10.5, backColor=colors.HexColor("#f4f4f4"), borderPadding=3, spaceBefore=2, spaceAfter=3)
    callout = ParagraphStyle('CodeCallout', fontName='Helvetica-Oblique', fontSize=8.5, leading=12, backColor=colors.HexColor("#f8f9fa"), borderColor=colors.HexColor("#28a745"), borderWidth=1, borderPadding=4, spaceBefore=2, spaceAfter=5)

    story = []

    story.append(Paragraph("COMM502 - Communication Theory | Final Lab Project", title_style))
    story.append(Paragraph("Line-by-Line & Step-by-Step MATLAB Code Walkthrough", sub_style))
    story.append(HRFlowable(width="100%", thickness=1.2, color=colors.HexColor("#003366"), spaceBefore=1, spaceAfter=6))

    story.append(Paragraph("<b>Purpose of This Guide:</b> Explains every single section, variable, and line of the all-in-one MATLAB file (<code>Mazen_Altelbany.m</code>) so you can answer any viva question with confidence.", callout))

    story.append(Paragraph("1. Code Structure: Why All-in-One?", h1))
    story.append(Paragraph("The entire project is implemented in <b>one single MATLAB script: Mazen_Altelbany.m</b>.<br/>"
                           "&bull; <b>Lines 1 &ndash; 200 (Main Script):</b> Executes the complete simulation pipeline: parameter setup, sampling, quantization loop, Huffman encoding, noiseless channel, reconstruction, metrics computation, and plotting.<br/>"
                           "&bull; <b>Lines 201 &ndash; End (Local Functions):</b> Contains all 5 modular helper functions directly at the bottom: <code>sample_signal</code>, <code>uniform_quantizer</code>, <code>huffmandict</code>, <code>huffmanenco</code>, and <code>huffmandeco</code>.<br/>"
                           "&bull; <b>Advantage:</b> Running this single file executes the entire project from start to finish without needing multiple files or external toolbox dependencies.", body))

    story.append(Paragraph("2. Line-by-Line Breakdown of Mazen_Altelbany.m", h1))

    sections = [
        ("Section 1: Initialization & Group Parameters (Lines 1 - 40)",
         "clear; clc; close all;\na = 9; b = 1;\nt = 0 : 0.1 : 30;\nx = a * sin(0.5 * b * pi * t) + a * cos(0.3 * b * pi * t);",
         "&bull; <b>clear; clc; close all;</b> Clears workspace variables, clears command window, closes previous plots.<br/>"
         "&bull; <b>a = 9; b = 1;</b> Group parameters from student IDs: 'a' is largest non-zero digit (9, from ID 64-19880); 'b' is smallest non-zero digit (1, present in all IDs).<br/>"
         "&bull; <b>t = 0 : 0.1 : 30;</b> Time vector from 0 to 30 s with dt = 0.1 s (301 points).<br/>"
         "&bull; <b>x = ...;</b> Evaluates continuous sinusoidal signal formula x(t) = 9 sin(0.5 pi t) + 9 cos(0.3 pi t)."),

        ("Section 2: Sampler Block (Lines 42 - 55)",
         "Ns = 3;\n[x_s, t_s] = sample_signal(x, t, Ns);",
         "&bull; <b>Ns = 3;</b> Downsampling step factor specified in Requirement 1.<br/>"
         "&bull; <b>sample_signal(x, t, Ns):</b> Calls local sampling function at the bottom of the file. Picks index 1, 4, 7, ..., downsampling 301 points into 101 points.<br/>"
         "&bull; <b>x_s, t_s:</b> Sampled amplitude vector and discrete sample times (t = 0, 0.3, 0.6, ..., 30.0 s)."),

        ("Section 3: Iteration Loop over Levels L = 2, 4, 16 (Lines 57 - 80)",
         "levels_to_test = [2, 4, 16];\nfor i = 1:num_cases\n    L = levels_to_test(i);",
         "&bull; Loops through the three required simulation cases L = 2, 4, 16.<br/>"
         "&bull; Code is fully adaptable to any arbitrary number of levels."),

        ("Section 4: Uniform Quantization (Lines 82 - 95)",
         "x_min = min(x);  x_max = max(x);\n[x_q, idx, q_levels, delta] = uniform_quantizer(x_s, L, x_min, x_max);",
         "&bull; <b>x_min, x_max:</b> Sets dynamic range of quantizer (-17.67 to +17.67, or [-18, 18]).<br/>"
         "&bull; <b>uniform_quantizer(...):</b> Divides range into L equal bands of width delta = (x_max - x_min)/L. Maps each sample into interval index 'idx' &isin; [1, L] and assigns midpoint 'x_q'."),

        ("Section 5: Integer Symbol Encoder (Lines 97 - 105)",
         "tx_symbols = idx - 1;",
         "&bull; <b>tx_symbols = idx - 1:</b> Fulfills Requirement 3. Converts 1-based MATLAB interval indices [1, L] to integer level numbers [0, L - 1]. For L = 4, symbols are 0, 1, 2, 3."),

        ("Section 6: Probability Calculation & Huffman Encoding (Lines 107 - 130)",
         "counts = histcounts(tx_symbols, -0.5:1:(L - 0.5));\nprobs = counts / length(tx_symbols);\nactive_mask = probs > 0;\n[dict, avg_len] = huffmandict(active_symbols, active_probs);\nencoded_bits = huffmanenco(tx_symbols, dict);",
         "&bull; <b>histcounts(...):</b> Counts exact occurrences of each integer symbol 0 to L - 1.<br/>"
         "&bull; <b>probs = counts / length(...):</b> Computes empirical symbol probabilities.<br/>"
         "&bull; <b>active_mask = probs > 0:</b> Filters out zero-probability symbols for valid huffmandict input.<br/>"
         "&bull; <b>huffmandict(...):</b> Generates optimal prefix-free Huffman dictionary and computes 'avg_len'.<br/>"
         "&bull; <b>huffmanenco(...):</b> Encodes symbols into binary bitstream vector of 0s and 1s."),

        ("Section 7: Noiseless Channel & Huffman Decoding (Lines 132 - 145)",
         "rx_bits = encoded_bits;\ndecoded_symbols = huffmandeco(rx_bits, dict);\nis_lossless = isequal(tx_symbols(:), decoded_symbols(:));",
         "&bull; <b>rx_bits = encoded_bits:</b> Ideal channel: received bits equal transmitted bits.<br/>"
         "&bull; <b>huffmandeco(...):</b> Decodes bitstream back into original symbol indices.<br/>"
         "&bull; <b>isequal(...):</b> Verifies 100% lossless transmission across the system."),

        ("Section 8: Reconstruction & Metric Calculations (Lines 147 - 185)",
         "decoded_idx = decoded_symbols + 1;\nx_out = q_levels(decoded_idx);\nentropy = -sum(active_probs .* log2(active_probs));\nL_avg = avg_len;\nefficiency = (entropy / L_avg) * 100;\nR_fixed = ceil(log2(L));\nCR = R_fixed / L_avg;\ncompression_saving = (1 - L_avg / R_fixed) * 100;\nmse = mean((x_s(:) - x_out(:)).^2);",
         "&bull; <b>decoded_idx = decoded_symbols + 1:</b> Maps 0-based symbols back to 1-based indices.<br/>"
         "&bull; <b>x_out = q_levels(decoded_idx):</b> Assigns midpoint voltage to each sample.<br/>"
         "&bull; <b>entropy:</b> Calculates Shannon entropy H(X) = -&sum; p log2(p).<br/>"
         "&bull; <b>efficiency:</b> Coding efficiency &eta; = (H / L_avg) * 100%.<br/>"
         "&bull; <b>R_fixed, CR, compression_saving:</b> Computes PCM bits, compression ratio, space savings %.<br/>"
         "&bull; <b>mse:</b> Mean Squared Error between input samples and reconstructed levels."),

        ("Section 9: Plotting Routines (Lines 187 - 280)",
         "plot(t, x, 'b-', 'LineWidth', 1.2);\nhold on;\nstairs(t_s, reconstructed_signals{i}, 'r--', 'LineWidth', 1.2);\nsaveas(gcf, 'input_vs_output_all_levels.png');",
         "&bull; <b>plot(t, x, 'b-'):</b> Plots smooth continuous input signal in blue.<br/>"
         "&bull; <b>stairs(t_s, x_out, 'r--'):</b> Plots reconstructed output as Zero-Order Hold (ZOH) red staircase.<br/>"
         "&bull; <b>saveas(...):</b> Saves figures as high-resolution PNG images for the report.")
    ]

    for title, code, expl in sections:
        story.append(Paragraph(title, h2))
        story.append(Paragraph(code.replace("\n", "<br/>"), code_snippet))
        story.append(Paragraph(expl, body))
        story.append(Spacer(1, 2))

    story.append(Paragraph("3. Local Subfunctions (Defined at Bottom of Mazen_Altelbany.m)", h1))
    story.append(Paragraph("<b>1. sample_signal.m:</b> <code>idx = 1:Ns:length(x); xs = x(idx); ts = t(idx);</code> Uses MATLAB colon indexing with step Ns.<br/>"
                           "<b>2. uniform_quantizer.m:</b> <code>delta = (x_max - x_min) / L; levels = x_min + ((1:L) - 0.5) * delta; idx = floor((x - x_min) / delta) + 1; idx = clip(idx); xq = levels(idx);</code> Computes step size, midpoints, interval index, and clips outliers.<br/>"
                           "<b>3. huffmandict.m, huffmanenco.m, huffmandeco.m:</b> Implements Huffman priority queue merge, tree tracing, binary encoding, and prefix matching.", body))

    story.append(Paragraph("4. Quick Defense Cheat Sheet", h1))
    cheat_sheet = [
        ("If TA points to: 'idx = floor((x - x_min) / delta) + 1;'",
         "Say: 'Maps any continuous sample x to its quantization bin. (x - x_min)/delta gives steps above minimum; floor rounds down, and +1 makes it a 1-based MATLAB index.'"),
        ("If TA points to: 'tx_symbols = idx - 1;'",
         "Say: 'Requirement 3 explicitly asked to encode levels starting from 0 (e.g. 0, 1, 2...). Since MATLAB is 1-based [1 to L], subtracting 1 produces the requested 0-based symbols [0 to L-1].'"),
        ("If TA points to: 'counts = histcounts(tx_symbols, -0.5:1:(L - 0.5));'",
         "Say: 'Centering bin edges at half-integers [-0.5, 0.5, 1.5...] guarantees that integer symbols 0, 1, ..., L-1 fall cleanly into the center of each bin with zero boundary ambiguity.'"),
        ("If TA points to: 'active_mask = probs > 0;'",
         "Say: 'Filters out symbols that never occurred. In information theory, log2(0) is undefined, and huffmandict requires strictly positive probabilities.'"),
        ("If TA points to: 'stairs(t_s, x_out)'",
         "Say: 'Represents Zero-Order Hold (ZOH) DAC reconstruction, holding discrete levels constant over each sampling interval.'"),
        ("If TA points to: 'isequal(tx_symbols(:), decoded_symbols(:))'",
         "Say: 'Programmatically verifies that source decoding is 100% lossless and that the noiseless channel suffered zero bit flips.'")
    ]

    for q, a in cheat_sheet:
        story.append(Paragraph(f"<b>{q}</b>", ParagraphStyle('CSQ', fontName='Helvetica-Bold', fontSize=8.5, leading=11, spaceBefore=2, spaceAfter=1)))
        story.append(Paragraph(f"<i>{a}</i>", ParagraphStyle('CSA', fontName='Helvetica', fontSize=8.5, leading=11, spaceAfter=3)))

    custom_canvas = make_guide_canvas_class("COMM502 Final Lab Project | MATLAB Code Walkthrough")
    doc.build(story, canvasmaker=custom_canvas)
    print(f"Successfully saved Code Explanation PDF: {pdf_path}")
    return pdf_path


# ----------------------------------------------------------------------
# 5. BUILD PDF 3: REPORT EXPLANATION GUIDE
# ----------------------------------------------------------------------
def build_report_explanation_pdf():
    print("Building Report Explanation PDF...")
    pdf_path = os.path.join(BASE_DIR, "Report_Explanation.pdf")
    doc = SimpleDocTemplate(
        pdf_path,
        pagesize=letter,
        leftMargin=50, rightMargin=50,
        topMargin=46, bottomMargin=46
    )
    
    title_style = ParagraphStyle('RepExpTitle', fontName='Helvetica-Bold', fontSize=16, leading=20, alignment=1, textColor=colors.HexColor("#003366"), spaceAfter=5)
    sub_style = ParagraphStyle('RepExpSub', fontName='Helvetica-Bold', fontSize=11, leading=14, alignment=1, textColor=colors.HexColor("#333333"), spaceAfter=10)
    
    h1 = ParagraphStyle('RepExpH1', fontName='Helvetica-Bold', fontSize=11, leading=14.5, textColor=colors.HexColor("#003366"), spaceBefore=7, spaceAfter=3, keepWithNext=True)
    body = ParagraphStyle('RepExpBody', fontName='Helvetica', fontSize=8.8, leading=12, spaceAfter=3)
    body_bold = ParagraphStyle('RepExpBodyBold', fontName='Helvetica-Bold', fontSize=8.8, leading=12, spaceAfter=2)
    callout = ParagraphStyle('RepExpCallout', fontName='Helvetica-Oblique', fontSize=8.5, leading=11.5, backColor=colors.HexColor("#f0f4f8"), borderColor=colors.HexColor("#003366"), borderWidth=1, borderPadding=4, spaceBefore=2, spaceAfter=5)

    story = []

    story.append(Paragraph("COMM502 - Communication Theory | Final Lab Project", title_style))
    story.append(Paragraph("How to Read, Explain, and Defend the Final Report", sub_style))
    story.append(HRFlowable(width="100%", thickness=1.2, color=colors.HexColor("#003366"), spaceBefore=1, spaceAfter=5))

    story.append(Paragraph("<b>About This Document:</b> This guide explains the streamlined student report (<code>COMM502_Final_Project_Report_Mazen_Altelbany.pdf</code>). It walks you through what each section means, how to interpret the numerical findings, and how to present them during evaluation in office C4.329.", callout))

    story.append(Paragraph("1. Streamlined Report Layout (Needed Stuff Only)", h1))
    story.append(Paragraph("The report contains strictly what the project brief requested &mdash; no unrequested filler:<br/>"
                           "&bull; <b>Page 1:</b> Group IDs, Parameters (a = 9, b = 1), Signal x(t), Summary Table of Values, and Calculations (Req 11 & 12).<br/>"
                           "&bull; <b>Pages 2 &ndash; 3:</b> Output Figures for Requirement 8: Individual high-resolution plots for L = 2 (Figure 1), L = 4 (Figure 2), L = 16 (Figure 3), and the comprehensive 3-panel comparison (Figure 4).<br/>"
                           "&bull; <b>Page 4:</b> Output Figure for Requirement 9 (Figure 5: Efficiency vs Levels curve) & Discussion/Comments (Req 10).<br/>"
                           "&bull; <b>Pages 5 &ndash; 8:</b> Single MATLAB file (Mazen_Altelbany.m) containing main script and local subfunctions.", body))

    story.append(Paragraph("2. Deep Dive into the Simulation Results Table", h1))
    table_expl = [
        ("L = 2 Levels:",
         "&bull; <b>Step Size (&Delta;):</b> 17.6724 (coarse 1-bit quantization).<br/>"
         "&bull; <b>PCM Bits (R):</b> 1 bit/sample. <b>Entropy (H):</b> 0.9965 b/s.<br/>"
         "&bull; <b>Avg Length (L_avg):</b> 1.0000 b/s. <b>Efficiency (&eta;):</b> 99.65%.<br/>"
         "&bull; <b>Compression Rate & Savings:</b> Rate = 0.00%, CR = 1.0000 (2 symbols need 1 bit each)."),
        
        ("L = 4 Levels:",
         "&bull; <b>Step Size (&Delta;):</b> 8.8362 (half of L=2).<br/>"
         "&bull; <b>PCM Bits (R):</b> 2 bits/sample. <b>Entropy (H):</b> 1.9758 b/s.<br/>"
         "&bull; <b>Avg Length (L_avg):</b> 2.0000 b/s. <b>Efficiency (&eta;):</b> 98.79%.<br/>"
         "&bull; <b>Compression Rate & Savings:</b> Rate = 0.00%, CR = 1.0000 (balanced probabilities ~0.20 to 0.32 give 2 bits each)."),
        
        ("L = 16 Levels:",
         "&bull; <b>Step Size (&Delta;):</b> 2.2091 (fine resolution).<br/>"
         "&bull; <b>PCM Bits (R):</b> 4 bits/sample. <b>Entropy (H):</b> 3.8548 b/s.<br/>"
         "&bull; <b>Avg Length (L_avg):</b> 3.8911 b/s (< 4 bits!). <b>Efficiency (&eta;):</b> 99.07%.<br/>"
         "&bull; <b>Compression Rate & Savings:</b> <b>Rate = 2.72%, CR = 1.0280</b> (uses 393 bits vs 404 fixed bits, saving 11 bits).")
    ]

    for title, expl in table_expl:
        story.append(Paragraph(f"<b>{title}</b>", body_bold))
        story.append(Paragraph(expl, body))
        story.append(Spacer(1, 1))

    story.append(Paragraph("3. Explaining the Output Graphs to the Professor", h1))
    story.append(Paragraph("<b>Figures 1 &ndash; 3 (Requirement 8 - Individual Plots):</b> Show input x(t) (blue) vs reconstructed output x_out(t) (red staircase) individually for L = 2, 4, and 16. L = 2 gives a square-wave-like 1-bit approximation. L = 4 shows 4 distinct quantization levels. L = 16 closely hugs the sinusoidal curve.<br/>"
                           "<b>Figure 4 (Requirement 8 - Comparative Plot):</b> Displays all three quantization levels side-by-side in subplots on one figure, making the visual improvement from L = 2 to L = 16 immediately obvious.<br/>"
                           "<b>Figure 5 (Requirement 9 - Efficiency Curve):</b> Plots Huffman coding efficiency (%) vs number of quantization levels (L). Stays above 98.7% across all levels, approaching 100% and validating Shannon's source coding theorem.", body))

    story.append(Paragraph("4. Step-by-Step Viva Presentation Strategy (Office C4.329)", h1))
    story.append(Paragraph("1. <b>Signal:</b> <i>'Input is x(t) = 9 sin(0.5 pi t) + 9 cos(0.3 pi t) from student ID digits a = 9 and b = 1.'</i><br/>"
                           "2. <b>Sampling:</b> <i>'Downsampled by Ns = 3 (Ts = 0.3 s, fs = 3.33 Hz), comfortably above Nyquist rate of 0.5 Hz.'</i><br/>"
                           "3. <b>Quantization:</b> <i>'Simulated uniform quantizer for L = 2, 4, 16. Step size halves each time, reducing MSE from 29.91 to 0.42.'</i><br/>"
                           "4. <b>Huffman Coding:</b> <i>'Efficiency exceeds 98.7% across all cases, and saves 2.72% bandwidth at L = 16.'</i>", body))

    custom_canvas = make_guide_canvas_class("COMM502 Final Lab Project | Report Walkthrough Guide")
    doc.build(story, canvasmaker=custom_canvas)
    print(f"Successfully saved Report Explanation PDF: {pdf_path}")
    return pdf_path


# ----------------------------------------------------------------------
# RUN ALL BUILDERS
# ----------------------------------------------------------------------
if __name__ == "__main__":
    print("=== STARTING DELIVERABLES BUILD ===")
    docx_path = build_report_docx()
    pdf_rep_path = build_report_pdf()
    pdf_exp_path = build_project_explanation_pdf()
    pdf_code_path = build_code_explanation_pdf()
    pdf_rep_exp_path = build_report_explanation_pdf()
    print("=== ALL DELIVERABLES BUILT SUCCESSFULLY ===")
