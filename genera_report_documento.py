import argparse
import json
import os
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm

# Importa l'analizzatore
from analizzatore_documenti import analizza_documento, valida_documento


def genera_report_documento_pdf(json_data, output_path):
    """
    Genera un report PDF dai dati JSON dell'analisi documento.
    
    Args:
        json_data: Dizionario contenente i risultati dell'analisi
        output_path: Percorso del file PDF di output
    """
    doc = SimpleDocTemplate(output_path, pagesize=A4, 
                            rightMargin=2*cm, leftMargin=2*cm,
                            topMargin=2*cm, bottomMargin=2*cm)
    
    # Stili
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        'CustomTitle',
        parent=styles['Heading1'],
        fontSize=18,
        spaceAfter=30,
        textColor=colors.HexColor('#1a5276')
    )
    heading_style = ParagraphStyle(
        'CustomHeading',
        parent=styles['Heading2'],
        fontSize=14,
        spaceBefore=20,
        spaceAfter=10,
        textColor=colors.HexColor('#2874a6')
    )
    normal_style = styles['Normal']
    
    elements = []
    
    # Titolo
    elements.append(Paragraph("📄 Report Analisi Documento", title_style))
    
    # --- 1. Informazioni File ---
    elements.append(Paragraph("1. Informazioni File", heading_style))
    
    file_info = json_data.get('file_info', {})
    file_data = [
        ['Proprietà', 'Valore'],
        ['Nome file', file_info.get('filename', 'N/A')],
        ['Formato', file_info.get('format', 'N/A')],
        ['Dimensione', file_info.get('size_readable', 'N/A')],
        ['Metodo conteggio', json_data.get('content_stats_method', 'body_only')],
        ['Percorso', file_info.get('full_path', 'N/A')]
    ]
    
    file_table = Table(file_data, colWidths=[5*cm, 11*cm])
    file_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#3498db')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 10),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
        ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#ebf5fb')),
        ('GRID', (0, 0), (-1, -1), 1, colors.HexColor('#aed6f1')),
        ('FONTSIZE', (0, 1), (-1, -1), 9),
        ('TOPPADDING', (0, 1), (-1, -1), 6),
        ('BOTTOMPADDING', (0, 1), (-1, -1), 6),
    ]))
    elements.append(file_table)
    elements.append(Spacer(1, 12))
    
    # --- 2. Metadati Documento ---
    elements.append(Paragraph("2. Metadati Documento", heading_style))
    
    metadata = json_data.get('document_metadata', {})
    meta_data = [['Proprietà', 'Valore']]
    
    meta_fields = [
        ('title', 'Titolo'),
        ('author', 'Autore'),
        ('subject', 'Soggetto'),
        ('keywords', 'Parole chiave'),
        ('creation_date', 'Data creazione'),
        ('modification_date', 'Data modifica'),
        ('creator_tool', 'Ultimo modificato da'),
        ('generator', 'Generatore'),
        ('revision', 'Revisione'),
        ('category', 'Categoria')
    ]
    
    for key, label in meta_fields:
        value = metadata.get(key)
        if value:
            meta_data.append([label, str(value)])
    
    if len(meta_data) > 1:
        meta_table = Table(meta_data, colWidths=[5*cm, 11*cm])
        meta_table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#9b59b6')),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, 0), 10),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
            ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#f5eef8')),
            ('GRID', (0, 0), (-1, -1), 1, colors.HexColor('#d7bde2')),
            ('FONTSIZE', (0, 1), (-1, -1), 9),
            ('TOPPADDING', (0, 1), (-1, -1), 6),
            ('BOTTOMPADDING', (0, 1), (-1, -1), 6),
        ]))
        elements.append(meta_table)
    else:
        elements.append(Paragraph("Nessun metadato disponibile", normal_style))
    
    elements.append(Spacer(1, 12))
    
    # --- 3. Impostazioni Pagina ---
    elements.append(Paragraph("3. Impostazioni Pagina", heading_style))
    
    page_setup = json_data.get('page_setup', [])
    if page_setup:
        page_data = [['Sezione', 'Larghezza', 'Altezza', 'Orientamento', 'Margini']]
        
        for i, section in enumerate(page_setup):
            width = section.get('width_cm')
            height = section.get('height_cm')
            orientation = section.get('orientation', 'portrait')
            
            margins = section.get('margins_cm', {})
            margin_str = ""
            if margins:
                margin_str = f"L:{margins.get('left', '-')} R:{margins.get('right', '-')} T:{margins.get('top', '-')} B:{margins.get('bottom', '-')}"
            
            page_data.append([
                str(i + 1),
                f"{width} cm" if width else 'N/A',
                f"{height} cm" if height else 'N/A',
                orientation.capitalize() if orientation else 'N/A',
                margin_str or 'N/A'
            ])
        
        page_table = Table(page_data, colWidths=[2*cm, 3*cm, 3*cm, 3*cm, 5*cm])
        page_table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#27ae60')),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, 0), 10),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
            ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#eafaf1')),
            ('GRID', (0, 0), (-1, -1), 1, colors.HexColor('#abebc6')),
            ('FONTSIZE', (0, 1), (-1, -1), 9),
            ('TOPPADDING', (0, 1), (-1, -1), 6),
            ('BOTTOMPADDING', (0, 1), (-1, -1), 6),
        ]))
        elements.append(page_table)
    else:
        elements.append(Paragraph("Nessuna informazione sulle pagine disponibile", normal_style))
    
    elements.append(Spacer(1, 12))
    
    # --- 4. Statistiche Contenuto ---
    elements.append(Paragraph("4. Statistiche Contenuto", heading_style))
    
    content_stats = json_data.get('content_stats', {})
    if content_stats:
        stats_data = [
            ['Proprietà', 'Valore'],
            ['Paragrafi', str(content_stats.get('paragraphs_count', 'N/A'))],
            ['Tabelle', str(content_stats.get('tables_count', 'N/A'))],
            ['Parole', str(content_stats.get('word_count', 'N/A'))],
            ['Caratteri (con spazi)', str(content_stats.get('character_count', 'N/A'))],
            ['Caratteri (senza spazi)', str(content_stats.get('character_count_no_spaces', 'N/A'))]
        ]
        
        stats_table = Table(stats_data, colWidths=[5*cm, 11*cm])
        stats_table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#e67e22')),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, 0), 10),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
            ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#fef9e7')),
            ('GRID', (0, 0), (-1, -1), 1, colors.HexColor('#f9e79f')),
            ('FONTSIZE', (0, 1), (-1, -1), 9),
            ('TOPPADDING', (0, 1), (-1, -1), 6),
            ('BOTTOMPADDING', (0, 1), (-1, -1), 6),
        ]))
        elements.append(stats_table)
        # Nota: i conteggi includono header/footer, note a piè di pagina ed eventuali caselle di testo.
        elements.append(Spacer(1, 6))
        elements.append(Paragraph("Nota: i conteggi includono header/footer, note a piè di pagina ed eventuali caselle di testo.", ParagraphStyle('Note', parent=normal_style, fontSize=9, textColor=colors.HexColor('#616a6b'))))
        # Mostra anche i conteggi basati solo sul corpo, se presenti
        body_stats = json_data.get('content_stats_body')
        if body_stats:
            elements.append(Spacer(1, 6))
            elements.append(Paragraph("Conteggio solo corpo (riferimento):", ParagraphStyle('Small', parent=normal_style, fontSize=10, textColor=colors.HexColor('#34495e'))))
            body_data = [
                ['Parole (corpo)', str(body_stats.get('word_count', 'N/A'))],
                ['Paragrafi (corpo)', str(body_stats.get('paragraphs_count', 'N/A'))]
            ]
            body_table = Table(body_data, colWidths=[6*cm, 10*cm])
            body_table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#d5dbdb')),
                ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
                ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#d5dbdb')),
                ('FONTSIZE', (0, 0), (-1, -1), 9),
            ]))
            elements.append(body_table)
    else:
        elements.append(Paragraph("Nessuna statistica disponibile", normal_style))
    
    elements.append(Spacer(1, 12))
    
    # --- 5. Immagini ---
    elements.append(Paragraph("5. Immagini", heading_style))
    
    images = json_data.get('images', {})
    image_count = images.get('count', 0)
    
    if image_count > 0:
        elements.append(Paragraph(f"Totale immagini: {image_count}", normal_style))
        elements.append(Spacer(1, 6))
        
        # Lista le prime 20 immagini
        image_list = images.get('list', [])[:20]
        if image_list:
            img_data = [['#', 'Nome file', 'Tipo/Info']]
            for i, img in enumerate(image_list, 1):
                filename = img.get('filename', 'N/A')
                content_type = img.get('content_type', img.get('path', 'N/A'))
                img_data.append([str(i), filename, content_type])
            
            if len(images.get('list', [])) > 20:
                img_data.append(['...', f"(altre {len(images.get('list', [])) - 20} immagini)", ''])
            
            img_table = Table(img_data, colWidths=[1.5*cm, 7*cm, 7.5*cm])
            img_table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#16a085')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                ('ALIGN', (0, 0), (0, -1), 'CENTER'),
                ('ALIGN', (1, 0), (-1, -1), 'LEFT'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, 0), 10),
                ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
                ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#e8f6f3')),
                ('GRID', (0, 0), (-1, -1), 1, colors.HexColor('#a3e4d7')),
                ('FONTSIZE', (0, 1), (-1, -1), 8),
                ('TOPPADDING', (0, 1), (-1, -1), 4),
                ('BOTTOMPADDING', (0, 1), (-1, -1), 4),
            ]))
            elements.append(img_table)
    else:
        elements.append(Paragraph("Nessuna immagine presente nel documento", normal_style))
    
    elements.append(Spacer(1, 12))
    
    # --- 6. Font ---
    elements.append(Paragraph("6. Font Utilizzati", heading_style))
    
    fonts = json_data.get('fonts', [])
    if fonts:
        font_text = ", ".join(fonts)
        elements.append(Paragraph(f"Font trovati: {font_text}", normal_style))
    else:
        elements.append(Paragraph("Nessuna informazione sui font disponibile", normal_style))
    
    elements.append(Spacer(1, 12))
    
    # --- 7. Validazione ---
    elements.append(Paragraph("7. Validazione", heading_style))
    
    validation = json_data.get('validation', {})
    is_valid = validation.get('is_valid', True)
    errors = validation.get('errors', [])
    warnings = validation.get('warnings', [])
    
    if is_valid and not warnings:
        elements.append(Paragraph("✅ Documento valido - Nessun problema rilevato", 
                                   ParagraphStyle('Valid', parent=normal_style, 
                                                  textColor=colors.HexColor('#27ae60'))))
    else:
        if errors:
            for error in errors:
                elements.append(Paragraph(f"❌ {error}", 
                                          ParagraphStyle('Error', parent=normal_style, 
                                                         textColor=colors.HexColor('#e74c3c'))))
        if warnings:
            for warning in warnings:
                elements.append(Paragraph(f"⚠️ {warning}", 
                                          ParagraphStyle('Warning', parent=normal_style, 
                                                         textColor=colors.HexColor('#f39c12'))))
    
    # Genera il PDF
    doc.build(elements)
    return output_path


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Genera un report PDF da un documento (DOCX, ODT, DOC, Pages)."
    )
    parser.add_argument(
        "percorso_file",
        type=str,
        help="Il percorso del documento da analizzare."
    )
    parser.add_argument(
        "-o", "--output",
        type=str,
        help="Percorso del file PDF di output (opzionale)."
    )
    parser.add_argument(
        "--from-json",
        type=str,
        help="Genera il report da un file JSON esistente invece di analizzare il documento."
    )
    group = parser.add_mutually_exclusive_group()
    group.add_argument('--word-exact', dest='word_exact', action='store_true', help='Usa la modalità Word-exact (default)')
    group.add_argument('--no-word-exact', dest='word_exact', action='store_false', help='Disabilita la modalità Word-exact')
    parser.set_defaults(word_exact=True)

    args = parser.parse_args()

    if args.from_json:
        # Carica da JSON esistente
        with open(args.from_json, 'r', encoding='utf-8') as f:
            json_data = json.load(f)
        base_name = os.path.splitext(os.path.basename(args.from_json))[0]
    else:
        # Analizza il documento
        json_data = analizza_documento(args.percorso_file, word_exact=args.word_exact)
        json_data['validation'] = valida_documento(json_data)
        base_name = os.path.splitext(os.path.basename(args.percorso_file))[0]
    
    # Determina percorso output
    if args.output:
        output_path = args.output
    else:
        output_path = os.path.join(
            os.path.dirname(args.percorso_file) or '.',
            f"{base_name}_report.pdf"
        )
    
    # Genera il report
    report_path = genera_report_documento_pdf(json_data, output_path)
    print(f"Report generato: {report_path}")
    
    # Stampa anche il JSON
    print("\n--- Dati Analisi (JSON) ---")
    print(json.dumps(json_data, indent=4, ensure_ascii=False, default=str))
