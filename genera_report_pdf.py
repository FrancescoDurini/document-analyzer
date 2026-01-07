import json
import sys
import os
from datetime import datetime
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT


def genera_report_pdf(json_data, output_path):
    """
    Genera un report PDF a partire dai dati JSON dell'analisi.
    """
    doc = SimpleDocTemplate(
        output_path,
        pagesize=A4,
        rightMargin=2*cm,
        leftMargin=2*cm,
        topMargin=2*cm,
        bottomMargin=2*cm
    )
    
    # Stili
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(
        name='TitoloReport',
        parent=styles['Heading1'],
        fontSize=20,
        alignment=TA_CENTER,
        spaceAfter=20,
        textColor=colors.HexColor('#2c3e50')
    ))
    styles.add(ParagraphStyle(
        name='Sezione',
        parent=styles['Heading2'],
        fontSize=14,
        spaceBefore=15,
        spaceAfter=10,
        textColor=colors.HexColor('#34495e')
    ))
    styles.add(ParagraphStyle(
        name='Sottosezione',
        parent=styles['Heading3'],
        fontSize=12,
        spaceBefore=10,
        spaceAfter=5,
        textColor=colors.HexColor('#7f8c8d')
    ))
    styles.add(ParagraphStyle(
        name='Testo',
        parent=styles['Normal'],
        fontSize=10,
        spaceAfter=5
    ))
    styles.add(ParagraphStyle(
        name='Valido',
        parent=styles['Normal'],
        fontSize=12,
        textColor=colors.HexColor('#27ae60'),
        alignment=TA_CENTER
    ))
    styles.add(ParagraphStyle(
        name='NonValido',
        parent=styles['Normal'],
        fontSize=12,
        textColor=colors.HexColor('#e74c3c'),
        alignment=TA_CENTER
    ))
    
    elements = []
    
    # --- TITOLO ---
    elements.append(Paragraph("Report Analisi PDF", styles['TitoloReport']))
    elements.append(Paragraph(f"Generato il: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}", styles['Testo']))
    elements.append(Spacer(1, 20))
    
    # --- RISULTATO VALIDAZIONE ---
    validation = json_data.get('validation', {})
    is_valid = validation.get('is_valid', False)
    
    if is_valid:
        elements.append(Paragraph("✓ PDF VALIDO", styles['Valido']))
    else:
        elements.append(Paragraph("✗ PDF NON VALIDO", styles['NonValido']))
    elements.append(Spacer(1, 20))
    
    # --- INFORMAZIONI FILE ---
    elements.append(Paragraph("1. Informazioni File", styles['Sezione']))
    file_info = json_data.get('file_info', {})
    
    file_data = [
        ['Proprietà', 'Valore'],
        ['Nome file', file_info.get('filename', 'N/A')],
        ['Percorso', file_info.get('full_path', 'N/A')],
        ['Dimensione', file_info.get('size_readable', 'N/A')],
    ]
    
    file_table = Table(file_data, colWidths=[5*cm, 12*cm])
    file_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#3498db')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 10),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
        ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#ecf0f1')),
        ('GRID', (0, 0), (-1, -1), 1, colors.HexColor('#bdc3c7')),
        ('FONTSIZE', (0, 1), (-1, -1), 9),
        ('TOPPADDING', (0, 1), (-1, -1), 5),
        ('BOTTOMPADDING', (0, 1), (-1, -1), 5),
    ]))
    elements.append(file_table)
    elements.append(Spacer(1, 15))
    
    # --- METADATI DOCUMENTO ---
    elements.append(Paragraph("2. Metadati Documento", styles['Sezione']))
    metadata = json_data.get('document_metadata', {})
    
    meta_data = [
        ['Proprietà', 'Valore'],
        ['Versione PDF', metadata.get('pdf_version', 'N/A') or 'N/A'],
        ['Titolo', metadata.get('title', 'N/A') or 'N/A'],
        ['Autore', metadata.get('author', 'N/A') or 'N/A'],
        ['Strumento creazione', metadata.get('creator_tool', 'N/A') or 'N/A'],
        ['Produttore', metadata.get('producer_tool', 'N/A') or 'N/A'],
        ['Data creazione', metadata.get('creation_date', 'N/A') or 'N/A'],
    ]
    
    meta_table = Table(meta_data, colWidths=[5*cm, 12*cm])
    meta_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#9b59b6')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 10),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
        ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#ecf0f1')),
        ('GRID', (0, 0), (-1, -1), 1, colors.HexColor('#bdc3c7')),
        ('FONTSIZE', (0, 1), (-1, -1), 9),
        ('TOPPADDING', (0, 1), (-1, -1), 5),
        ('BOTTOMPADDING', (0, 1), (-1, -1), 5),
    ]))
    elements.append(meta_table)
    elements.append(Spacer(1, 15))
    
    # --- SICUREZZA ---
    elements.append(Paragraph("3. Sicurezza", styles['Sezione']))
    security = json_data.get('security', {})
    
    def bool_to_str(val):
        return "Sì" if val else "No"
    
    security_data = [
        ['Proprietà', 'Valore'],
        ['Crittografato', bool_to_str(security.get('is_encrypted', False))],
        ['Stampa consentita', bool_to_str(security.get('allows_printing', True))],
        ['Copia consentita', bool_to_str(security.get('allows_copying', True))],
        ['Modifica consentita', bool_to_str(security.get('allows_modification', True))],
    ]
    
    security_table = Table(security_data, colWidths=[5*cm, 12*cm])
    security_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#e67e22')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 10),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
        ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#ecf0f1')),
        ('GRID', (0, 0), (-1, -1), 1, colors.HexColor('#bdc3c7')),
        ('FONTSIZE', (0, 1), (-1, -1), 9),
        ('TOPPADDING', (0, 1), (-1, -1), 5),
        ('BOTTOMPADDING', (0, 1), (-1, -1), 5),
    ]))
    elements.append(security_table)
    elements.append(Spacer(1, 15))
    
    # --- PAGE BOXES (TrimBox, CropBox, ArtBox, BleedBox) ---
    elements.append(Paragraph("4. Page Boxes (per stampa)", styles['Sezione']))
    page_boxes = json_data.get('page_boxes_summary', {})
    
    def bool_to_status(val):
        return "✓ Presente" if val else "✗ Non definito"
    
    boxes_data = [
        ['Box', 'Stato'],
        ['TrimBox (area di taglio)', bool_to_status(page_boxes.get('has_trimbox', False))],
        ['CropBox (area visibile)', bool_to_status(page_boxes.get('has_cropbox', False))],
        ['ArtBox (area contenuto)', bool_to_status(page_boxes.get('has_artbox', False))],
        ['BleedBox (area abbondanza)', bool_to_status(page_boxes.get('has_bleedbox', False))],
    ]
    
    boxes_table = Table(boxes_data, colWidths=[5*cm, 12*cm])
    boxes_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#16a085')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 10),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
        ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#ecf0f1')),
        ('GRID', (0, 0), (-1, -1), 1, colors.HexColor('#bdc3c7')),
        ('FONTSIZE', (0, 1), (-1, -1), 9),
        ('TOPPADDING', (0, 1), (-1, -1), 5),
        ('BOTTOMPADDING', (0, 1), (-1, -1), 5),
    ]))
    elements.append(boxes_table)
    elements.append(Spacer(1, 15))
    
    # --- RIEPILOGO CONTENUTO ---
    elements.append(Paragraph("5. Riepilogo Contenuto", styles['Sezione']))
    content = json_data.get('content_summary', {})
    
    # Ottieni la prima pagina per le dimensioni
    pages = content.get('pages', [])
    dimensions_str = "N/A"
    if pages:
        first_page = pages[0]
        dim_cm = first_page.get('dimensions_cm', {})
        dimensions_str = f"{dim_cm.get('width', 'N/A')} x {dim_cm.get('height', 'N/A')} cm"
    
    content_data = [
        ['Proprietà', 'Valore'],
        ['Numero totale pagine', str(content.get('total_pages', 0))],
        ['Dimensioni pagina', dimensions_str],
        ['Pagine a colori', str(content.get('color_pages_count', 0))],
        ['Pagine in B/N', str(content.get('total_pages', 0) - content.get('color_pages_count', 0))],
        ['Documento scansionato', bool_to_str(content.get('is_likely_scanned', False))],
    ]
    
    content_table = Table(content_data, colWidths=[5*cm, 12*cm])
    content_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1abc9c')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 10),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
        ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#ecf0f1')),
        ('GRID', (0, 0), (-1, -1), 1, colors.HexColor('#bdc3c7')),
        ('FONTSIZE', (0, 1), (-1, -1), 9),
        ('TOPPADDING', (0, 1), (-1, -1), 5),
        ('BOTTOMPADDING', (0, 1), (-1, -1), 5),
    ]))
    elements.append(content_table)
    elements.append(Spacer(1, 15))
    
    # --- PAGINE A COLORI ---
    color_pages_list = content.get('color_pages_list', [])
    if color_pages_list:
        elements.append(Paragraph("6. Elenco Pagine a Colori", styles['Sezione']))
        
        # Formatta la lista in righe da 10 pagine
        pages_str = ", ".join(str(p) for p in color_pages_list)
        elements.append(Paragraph(f"Pagine: {pages_str}", styles['Testo']))
        elements.append(Spacer(1, 15))
    
    # --- ERRORI DI VALIDAZIONE ---
    errors = validation.get('errors', [])
    if errors:
        elements.append(Paragraph("7. Errori di Validazione", styles['Sezione']))
        
        for i, error in enumerate(errors, 1):
            elements.append(Paragraph(f"• {error}", styles['Testo']))
        
        elements.append(Spacer(1, 15))
    
    # Genera il PDF
    doc.build(elements)
    print(f"Report PDF generato: {output_path}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Uso: python genera_report_pdf.py <file_json> [output_pdf]")
        print("     python genera_report_pdf.py --from-analysis <file_pdf>")
        sys.exit(1)
    
    if sys.argv[1] == "--from-analysis":
        # Esegui l'analisi e genera direttamente il report
        if len(sys.argv) < 3:
            print("Errore: specificare il file PDF da analizzare")
            sys.exit(1)
        
        pdf_path = sys.argv[2]
        
        # Importa e esegui l'analisi
        from analizzatore_json import analizza_pdf_per_json, valida_pdf
        
        print(f"Analisi in corso di: {pdf_path}")
        analysis_result = analizza_pdf_per_json(pdf_path)
        analysis_result['validation'] = valida_pdf(analysis_result)
        
        # Genera il nome del file di output
        base_name = os.path.splitext(os.path.basename(pdf_path))[0]
        output_path = os.path.join(os.path.dirname(pdf_path), f"{base_name}_report.pdf")
        
        genera_report_pdf(analysis_result, output_path)
    else:
        # Leggi da file JSON
        json_path = sys.argv[1]
        
        if len(sys.argv) >= 3:
            output_path = sys.argv[2]
        else:
            base_name = os.path.splitext(json_path)[0]
            output_path = f"{base_name}_report.pdf"
        
        with open(json_path, 'r', encoding='utf-8') as f:
            json_data = json.load(f)
        
        genera_report_pdf(json_data, output_path)
