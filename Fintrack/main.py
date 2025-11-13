from abc import ABC, abstractmethod
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.lib import colors
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side




class InvoiceGenerator:
    def __init__(self,client_name,items):
        self.client_name = client_name
        self.items = items
    
    @staticmethod
    def calculate_total(items):
        total_bill = 0
        for key_item_name ,value_item_price in items:
            total_bill += value_item_price
        return total_bill
    
    @abstractmethod
    def generate_invoice(self):
        pass


class PDFInvoiceGenerator(InvoiceGenerator):
    def __init__(self, client_name, items, filename="invoice.pdf", title="INVOICE"):
        super().__init__(client_name, items)
        self.filename = filename
        self.title = title
    
    def generate_invoice(self):
        """Generate a PDF invoice"""
        doc = SimpleDocTemplate(self.filename, pagesize=letter)
        story = []
        styles = getSampleStyleSheet()
        
        # Title
        title_style = ParagraphStyle(
            'CustomTitle',
            parent=styles['Heading1'],
            fontSize=24,
            textColor=colors.HexColor('#1f4788'),
            spaceAfter=30
        )
        story.append(Paragraph(self.title, title_style))
        story.append(Spacer(1, 0.2*inch))
        
        # Client info
        info_style = styles['Normal']
        story.append(Paragraph(f"<b>Client:</b> {self.client_name}", info_style))
        story.append(Paragraph(f"<b>Date:</b> {datetime.now().strftime('%Y-%m-%d')}", info_style))
        story.append(Spacer(1, 0.3*inch))
        
        # Items table
        table_data = [["Item", "Price"]]
        for item_name, item_price in self.items:
            table_data.append([item_name, f"${item_price:.2f}"])
        
        # Add total row
        total = self.calculate_total(self.items)
        table_data.append(["TOTAL", f"${total:.2f}"])
        
        # Create table with styling
        table = Table(table_data, colWidths=[3*inch, 1.5*inch])
        table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1f4788')),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, 0), 12),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
            ('BACKGROUND', (0, -1), (-1, -1), colors.HexColor('#e8f0f8')),
            ('FONTNAME', (0, -1), (-1, -1), 'Helvetica-Bold'),
            ('FONTSIZE', (0, -1), (-1, -1), 11),
            ('GRID', (0, 0), (-1, -1), 1, colors.black),
            ('ROWBACKGROUNDS', (0, 1), (-1, -2), [colors.white, colors.HexColor('#f5f5f5')]),
        ]))
        
        story.append(table)
        
        # Build PDF
        doc.build(story)
        print(f"PDF invoice generated: {self.filename}")


# Example usage

    
    # Generate Excel invoice
    

class ExcelInvoiceGenerator(InvoiceGenerator):
    def __init__(self, client_name, items, filename="invoice.xlsx"):
        super().__init__(client_name, items)
        self.filename = filename

    def generate_invoice(self):
        """Generate an Excel invoice"""
        wb = Workbook()
        ws = wb.active
        ws.title = "Invoice"

        # Set column widths
        ws.column_dimensions['A'].width = 30
        ws.column_dimensions['B'].width = 15

        # Styles
        header_fill = PatternFill(start_color="1f4788", end_color="1f4788", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=12)
        title_font = Font(bold=True, size=16, color="1f4788")
        total_fill = PatternFill(start_color="e8f0f8", end_color="e8f0f8", fill_type="solid")
        total_font = Font(bold=True, size=11)
        border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        center_alignment = Alignment(horizontal='center', vertical='center')

        # Title
        ws['A1'] = "INVOICE"
        ws['A1'].font = title_font
        ws.merge_cells('A1:B1')
        ws['A1'].alignment = center_alignment

        # Client info
        ws['A3'] = "Client:"
        ws['B3'] = self.client_name
        ws['A4'] = "Date:"
        ws['B4'] = datetime.now().strftime('%Y-%m-%d')

        # Headers
        ws['A6'] = "Item"
        ws['B6'] = "Price"
        for col in ['A6', 'B6']:
            ws[col].fill = header_fill
            ws[col].font = header_font
            ws[col].alignment = center_alignment
            ws[col].border = border

        # Items
        row = 7
        for item_name, item_price in self.items:
            ws[f'A{row}'] = item_name
            ws[f'B{row}'] = item_price
            ws[f'A{row}'].border = border
            ws[f'B{row}'].border = border
            ws[f'B{row}'].number_format = '$#,##0.00'
            row += 1

        # Total
        total = self.calculate_total(self.items)
        ws[f'A{row}'] = "TOTAL"
        ws[f'B{row}'] = total
        ws[f'A{row}'].fill = total_fill
        ws[f'B{row}'].fill = total_fill
        ws[f'A{row}'].font = total_font
        ws[f'B{row}'].font = total_font
        ws[f'A{row}'].border = border
        ws[f'B{row}'].border = border
        ws[f'B{row}'].number_format = '$#,##0.00'

        wb.save(self.filename)
        print(f"Excel invoice generated: {self.filename}")


class HTMLInvoiceGenerator(InvoiceGenerator):
        def __init__(self, client_name, items, filename="invoice.html", title="INVOICE"):
                super().__init__(client_name, items)
                self.filename = filename
                self.title = title

        def generate_invoice(self):
                """Generate a simple HTML invoice using standard file writing."""
                total = self.calculate_total(self.items)

                # Build HTML content
                rows = []
                for name, price in self.items:
                        rows.append(f"<li>{name}: ${price:.2f}</li>")

                html = f'''<!doctype html>
<html lang="en">
<head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width,initial-scale=1">
    <title>{self.title}</title>
    <style>
        body {{ font-family: Arial, sans-serif; margin: 2rem; }}
        h1 {{ color: #1f4788; }}
        ul {{ list-style-type: disc; margin-left: 1.5rem; }}
        .total {{ font-weight: bold; margin-top: 1rem; }}
    </style>
</head>
<body>
    <h1>{self.title}</h1>
    <p><strong>Client:</strong> {self.client_name}</p>
    <p><strong>Date:</strong> {datetime.now().strftime('%Y-%m-%d')}</p>
    <h2>Items</h2>
    <ul>
        {''.join(rows)}
    </ul>
    <p class="total">Total: ${total:.2f}</p>
</body>
</html>
'''

                # Write to file using standard file I/O
                with open(self.filename, 'w', encoding='utf-8') as f:
                        f.write(html)

                print(f"HTML invoice generated: {self.filename}")


class InvoiceManager:
    """Manager that accepts any InvoiceGenerator subclass and exports the invoice.

    This class contains no format-specific logic. It simply calls the generator's
    `generate_invoice()` method and then displays the generated file path if
    the generator exposes a `filename` attribute.
    """
    def __init__(self, generator: InvoiceGenerator):
        if not isinstance(generator, InvoiceGenerator):
            raise TypeError("generator must be an InvoiceGenerator instance")
        self.generator = generator

    def export_invoice(self):
        # Call the generator's implementation (format-specific behavior lives inside it)
        self.generator.generate_invoice()

        # Display the path if available; do not implement format-specific logic here
        filepath = getattr(self.generator, 'filename', None)
        if filepath:
            print(f"Generated file: {filepath}")
            return filepath
        else:
            print("Invoice generated (file path not available).")
            return None

# Generate HTML invoice will be created and invoked below

if __name__ == "__main__":
    items_dict = {"WEB design":600,"Logo design":150,"AI Agent": 1000}
    # Convert dictionary to list of tuples
    items = list(items_dict.items())
    # User provides the title
    title_input = input("Enter invoice title: ")
    
    # Generate PDF invoice via manager
    pdf_invoice = PDFInvoiceGenerator("Havo Group", items, "invoice.pdf", title=title_input)
    InvoiceManager(pdf_invoice).export_invoice()

    # Generate Excel invoice via manager
    excel_invoice = ExcelInvoiceGenerator("Havo Group", items, "invoice.xlsx")
    InvoiceManager(excel_invoice).export_invoice()

    # Generate HTML invoice via manager
    html_invoice = HTMLInvoiceGenerator("Havo Group", items, "invoice.html", title=title_input)
    InvoiceManager(html_invoice).export_invoice()