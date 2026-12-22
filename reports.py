import os
import datetime
import docx
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

# Регистрация шрифтов
FONT_NAME = "Helvetica"
FONT_BOLD = "Helvetica-Bold"
try:
    if os.path.exists("C:/Windows/Fonts/arial.ttf"):
        pdfmetrics.registerFont(TTFont('CyrillicFont', 'C:/Windows/Fonts/arial.ttf'))
        FONT_NAME = 'CyrillicFont'
    if os.path.exists("C:/Windows/Fonts/arialbd.ttf"):
        pdfmetrics.registerFont(TTFont('CyrillicFont-Bold', 'C:/Windows/Fonts/arialbd.ttf'))
        FONT_BOLD = 'CyrillicFont-Bold'
except Exception:
    pass

class ReportBuilder:
    @staticmethod
    def export_pass_docx(pass_obj, hall_title: str, output_path: str, template_path: str = "templates/pass_template.docx"):
        if not os.path.exists(template_path):
            os.makedirs(os.path.dirname(template_path), exist_ok=True)
            doc = docx.Document()
            for section in doc.sections:
                section.top_margin = Cm(2)
                section.bottom_margin = Cm(2)
                section.left_margin = Cm(3)
                section.right_margin = Cm(1.5)
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run("ЭЛЕКТРОННЫЙ АБОНЕМЕНТ МУЗЕЯ")
            run.bold = True
            run.font.size = Pt(16)
            run.font.name = 'Times New Roman'
            doc.add_paragraph()
            
            table = doc.add_table(rows=6, cols=2)
            table.style = 'Table Grid'
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            data = [
                ("Код абонемента", "{{CODE}}"),
                ("Владелец", "{{VISITOR}}"),
                ("Категория", "{{CATEGORY}}"),
                ("Зал экспозиции", "{{HALL}}"),
                ("Действителен до", "{{VALID}}"),
                ("Остаток посещений", "{{VISITS}}")
            ]
            for i, (key, val) in enumerate(data):
                row = table.rows[i]
                row.cells[0].text = key
                row.cells[0].paragraphs[0].runs[0].bold = True
                row.cells[1].text = val
            doc.save(template_path)

        doc = docx.Document(template_path)
        replacements = {
            "{{CODE}}": str(pass_obj.pass_code),
            "{{VISITOR}}": str(pass_obj.visitor_name),
            "{{CATEGORY}}": str(pass_obj.category),
            "{{HALL}}": str(hall_title),
            "{{VALID}}": pass_obj.valid_until.strftime("%d.%m.%Y"),
            "{{VISITS}}": str(pass_obj.visits_left),
        }
        for p in doc.paragraphs:
            for key, val in replacements.items():
                if key in p.text: p.text = p.text.replace(key, val)
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        for key, val in replacements.items():
                            if key in p.text: p.text = p.text.replace(key, val)
        doc.save(output_path)

    @staticmethod
    def export_stats_xlsx(stats_rows: list, output_path: str):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Каталог экспонатов"

        title_font = Font(bold=True, size=14)
        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
        thin = Side(style='thin', color="000000")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        
        ws['A1'] = 'Музейный фонд'
        ws['A1'].font = title_font
        ws['A2'] = f"Отчет по экспонатам на {datetime.date.today().strftime('%d.%m.%Y')} г."
        
        headers = ["ID", "Инв. №", "Наименование", "Автор", "Год / Эпоха", "Зал"]
        ws.append([])
        ws.append(headers)
        
        header_row = 4
        for col_num in range(1, 7):
            cell = ws.cell(row=header_row, column=col_num)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border

        for row in stats_rows:
            ws.append([
                row.get("id", "-"),
                row.get("inv_number", "-"),
                row.get("name", "-"),
                row.get("author", "-"),
                row.get("creation_year", "-"),
                row.get("hall_id", "-")
            ])
        
        for row in ws.iter_rows(min_row=5, max_row=ws.max_row, min_col=1, max_col=6):
            for cell in row:
                cell.border = border
                if cell.column in [1, 6]:
                    cell.alignment = Alignment(horizontal="center")
        
        ws.column_dimensions['A'].width = 10
        ws.column_dimensions['B'].width = 15
        ws.column_dimensions['C'].width = 40
        ws.column_dimensions['D'].width = 25
        ws.column_dimensions['E'].width = 15
        ws.column_dimensions['F'].width = 10
        
        ws.merge_cells('A1:F1')
        ws.merge_cells('A2:F2')
        wb.save(output_path)

    @staticmethod
    def export_excursion_pdf(hall_title: str, exhibits: list, output_path: str):
        doc = SimpleDocTemplate(output_path, pagesize=A4, leftMargin=20, rightMargin=20, topMargin=20, bottomMargin=20)
        elements = []
        styles = getSampleStyleSheet()

        title_style = ParagraphStyle('TitleStyle', parent=styles['Heading1'], fontName=FONT_BOLD, fontSize=12, alignment=1, spaceAfter=10)
        normal_style = ParagraphStyle('NormalStyle', parent=styles['Normal'], fontName=FONT_NAME, fontSize=10, spaceAfter=5)

        elements.append(Paragraph(f"АКТ ИНВЕНТАРИЗАЦИИ № {len(exhibits)}", title_style))
        elements.append(Paragraph(f"от {datetime.date.today().strftime('%Y-%m-%d')} г.", normal_style))
        elements.append(Paragraph(f"Место проведения инвентаризации: {hall_title}", normal_style))
        elements.append(Spacer(1, 15))

        data = [["№", "Инв. №", "Наименование", "Автор"]]
        for i, ex in enumerate(exhibits, 1):
            data.append([
                str(i),
                ex.inv_number,
                Paragraph(ex.name, normal_style),
                Paragraph(ex.author or "—", normal_style)
            ])

        table = Table(data, colWidths=[30, 80, 250, 150])
        table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.white),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.black),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('ALIGN', (2, 1), (2, -1), 'LEFT'),
            ('FONTNAME', (0, 0), (-1, 0), FONT_BOLD),
            ('FONTNAME', (0, 1), (-1, -1), FONT_NAME),
            ('FONTSIZE', (0, 0), (-1, -1), 10),
            ('GRID', (0, 0), (-1, -1), 1, colors.black),
            ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
            ('TOPPADDING', (0, 0), (-1, -1), 6),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
        ]))
        elements.append(table)
        elements.append(Spacer(1, 30))

        elements.append(Paragraph("Председатель комиссии: __________ / __________ /", normal_style))
        elements.append(Spacer(1, 20))
        elements.append(Paragraph("Члены комиссии: __________ / __________ /", normal_style))
        elements.append(Spacer(1, 20))
        elements.append(Paragraph("__________ / __________ /", normal_style))
        elements.append(Spacer(1, 20))
        elements.append(Paragraph("Материальные ценности пересчитаны и внесены в опись.", normal_style))

        doc.build(elements)