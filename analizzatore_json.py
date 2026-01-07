import fitz  # PyMuPDF
import os
import argparse
import json
import numpy as np
from PIL import Image
from io import BytesIO

def formatta_byte(byte_size):
    """Converte i byte in KB, MB, GB in modo leggibile."""
    if byte_size is None:
        return "N/A"
    power = 1024
    n = 0
    power_labels = {0: '', 1: 'KB', 2: 'MB', 3: 'GB'}
    while byte_size > power and n < len(power_labels) - 1:
        byte_size /= power
        n += 1
    return f"{byte_size:.2f} {power_labels[n]}"

def is_color_image(image, saturation_threshold=0.35, color_fraction_threshold=0.001):
    """
    Determina se un'immagine contiene colori significativi.
    Usa la saturazione HSV per identificare i pixel colorati.
    
    Args:
        image: Immagine PIL
        saturation_threshold: Soglia di saturazione (0-1) per considerare un pixel colorato
        color_fraction_threshold: Frazione minima di pixel colorati per considerare l'immagine a colori
    
    Returns:
        True se l'immagine è a colori, False se è in bianco e nero/scala di grigi
    """
    image = image.convert('RGB')
    pixels = np.array(image) / 255.0  # Normalizza i pixel a [0,1]

    # Calcola la saturazione (formula HSV semplificata)
    max_rgb = np.max(pixels, axis=2)
    min_rgb = np.min(pixels, axis=2)
    delta = max_rgb - min_rgb

    # Saturazione = delta / max (previene divisione per zero)
    saturation = delta / (max_rgb + 1e-7)

    # Conta i pixel con saturazione > soglia (sono colorati)
    color_pixels = saturation > saturation_threshold
    color_fraction = np.mean(color_pixels)

    return color_fraction > color_fraction_threshold

def is_color_page(page, saturation_threshold=0.35, color_fraction_threshold=0.001):
    """
    Determina se una pagina PDF contiene colori significativi.
    Renderizza la pagina come immagine e analizza i pixel.
    
    Args:
        page: Oggetto pagina PyMuPDF
        saturation_threshold: Soglia di saturazione per considerare un pixel colorato
        color_fraction_threshold: Frazione minima di pixel colorati
    
    Returns:
        True se la pagina è a colori, False altrimenti
    """
    # Renderizza la pagina come immagine (risoluzione ridotta per velocità)
    pix = page.get_pixmap(matrix=fitz.Matrix(1, 1))  # Scala 1:1 per bilanciare velocità/precisione
    img_bytes = pix.tobytes("png")
    image = Image.open(BytesIO(img_bytes))
    
    return is_color_image(image, saturation_threshold, color_fraction_threshold)

def analizza_pdf_per_json(percorso_file):
    """
    Esegue un'analisi completa di un file PDF e restituisce i dati come dizionario Python.
    """
    if not os.path.exists(percorso_file):
        return {"error": f"Il file '{percorso_file}' non esiste."}

    report = {}
    
    try:
        doc = fitz.open(percorso_file)
    except Exception as e:
        return {"error": f"Errore critico nell'apertura del file PDF: {e}"}

    # --- 1. Informazioni Generali sul File ---
    file_size_bytes = os.path.getsize(percorso_file)
    report['file_info'] = {
        'filename': os.path.basename(percorso_file),
        'full_path': percorso_file,
        'size_bytes': file_size_bytes,
        'size_readable': formatta_byte(file_size_bytes)
    }

    # --- 2. Metadati e Struttura del Documento ---
    meta = doc.metadata
    report['document_metadata'] = {
        'pdf_version': meta.get('format', None),
        'title': meta.get('title', None),
        'author': meta.get('author', None),
        'subject': meta.get('subject', None),
        'creator_tool': meta.get('creator', None),
        'producer_tool': meta.get('producer', None),
        'creation_date': meta.get('creationDate', None),
        'modification_date': meta.get('modDate', None)
    }

    # --- 3. Sicurezza ---
    permissions = doc.permissions
    report['security'] = {
        'is_encrypted': doc.is_encrypted,
        'allows_printing': bool(permissions & fitz.PDF_PERM_PRINT),
        'allows_copying': bool(permissions & fitz.PDF_PERM_COPY),
        'allows_modification': bool(permissions & fitz.PDF_PERM_MODIFY)
    }

    # --- 4. Analisi del Contenuto per Pagina ---
    pagine_a_colori_count = 0
    pagine_a_colori_lista = []  # Lista delle pagine a colori
    is_scanned = True
    pages_data = []

    for i, page in enumerate(doc):
        page_info = {'page_number': i + 1}
        
        rect = page.rect
        page_info['dimensions_pt'] = {'width': rect.width, 'height': rect.height}

        # Aggiungi dimensioni in cm con arrotondamento
        width_cm = rect.width * 0.0352778
        height_cm = rect.height * 0.0352778
        page_info['dimensions_cm'] = {
            'width': round(width_cm, 1),
            'height': round(height_cm, 1)
        }

        # --- Controllo Box PDF (MediaBox, CropBox, TrimBox, ArtBox, BleedBox) ---
        mediabox = page.mediabox
        cropbox = page.cropbox
        trimbox = page.trimbox
        artbox = page.artbox
        bleedbox = page.bleedbox
        
        # Funzione helper per convertire rect in dizionario
        def rect_to_dict(r):
            if r is None:
                return None
            return {
                'x0': round(r.x0, 2),
                'y0': round(r.y0, 2),
                'x1': round(r.x1, 2),
                'y1': round(r.y1, 2),
                'width_pt': round(r.width, 2),
                'height_pt': round(r.height, 2),
                'width_cm': round(r.width * 0.0352778, 1),
                'height_cm': round(r.height * 0.0352778, 1)
            }
        
        # Verifica se i box sono diversi dal MediaBox (quindi esplicitamente definiti)
        page_info['page_boxes'] = {
            'mediabox': rect_to_dict(mediabox),
            'cropbox': rect_to_dict(cropbox) if cropbox != mediabox else None,
            'trimbox': rect_to_dict(trimbox) if trimbox != mediabox else None,
            'artbox': rect_to_dict(artbox) if artbox != mediabox else None,
            'bleedbox': rect_to_dict(bleedbox) if bleedbox != mediabox else None,
            'has_trimbox': trimbox != mediabox,
            'has_cropbox': cropbox != mediabox,
            'has_artbox': artbox != mediabox,
            'has_bleedbox': bleedbox != mediabox
        }

        images = page.get_images(full=True)
        
        # Usa la nuova logica basata sulla saturazione per rilevare il colore
        is_color = bool(is_color_page(page))  # Converti in bool Python standard
        if is_color:
            pagine_a_colori_count += 1
            pagine_a_colori_lista.append(i + 1)  # Aggiungi il numero di pagina alla lista
        page_info['has_color_elements'] = is_color

        fonts = page.get_fonts(full=True)
        page_info['fonts'] = [{'name': f[3], 'type': f[0], 'is_embedded': f[6]} for f in fonts]

        page_info['images'] = []
        for img in images:
            img_info = doc.extract_image(img[0])
            page_info['images'].append({
                'width_px': img_info['width'],
                'height_px': img_info['height'],
                'format': img_info['ext']
            })
        
        page_info['links_count'] = len(page.get_links())
        page_info['annotations_count'] = len(list(page.annots()))

        if len(page.get_text("text")) > 20:
            is_scanned = False
            
        pages_data.append(page_info)

    # --- Riepilogo Box PDF ---
    # Verifica se almeno una pagina ha i box definiti
    has_any_trimbox = any(p.get('page_boxes', {}).get('has_trimbox', False) for p in pages_data)
    has_any_cropbox = any(p.get('page_boxes', {}).get('has_cropbox', False) for p in pages_data)
    has_any_artbox = any(p.get('page_boxes', {}).get('has_artbox', False) for p in pages_data)
    has_any_bleedbox = any(p.get('page_boxes', {}).get('has_bleedbox', False) for p in pages_data)
    
    report['page_boxes_summary'] = {
        'has_trimbox': has_any_trimbox,
        'has_cropbox': has_any_cropbox,
        'has_artbox': has_any_artbox,
        'has_bleedbox': has_any_bleedbox
    }

    # --- Riepilogo Finale ---
    report['content_summary'] = {
        'total_pages': doc.page_count,
        'color_pages_count': pagine_a_colori_count,
        'color_pages_list': pagine_a_colori_lista,
        'is_likely_scanned': is_scanned if doc.page_count > 0 else False,
        'pages': pages_data
    }

    doc.close()
    return report

def valida_pdf(dati_analisi):
    """
    Valida il PDF in base a un set di regole predefinite.
    """
    errori = []
    pagine = dati_analisi.get('content_summary', {}).get('pages', [])
    
    # 1. Validazione del numero di pagine
    num_pagine = dati_analisi.get('content_summary', {}).get('total_pages', 0)
    if not 8 <= num_pagine <= 1200:
        errori.append(f"Il numero di pagine ({num_pagine}) non rientra nell'intervallo consentito (8-1200).")

    # 2. Validazione delle dimensioni per ogni pagina
    for i, pagina in enumerate(pagine):
        dimensioni_pt = pagina.get('dimensions_pt', {})
        larghezza_pt = dimensioni_pt.get('width', 0)
        altezza_pt = dimensioni_pt.get('height', 0)
        
        # Conversione da punti a centimetri (1 punto = 0.0352778 cm)
        larghezza_cm = larghezza_pt * 0.0352778
        altezza_cm = altezza_pt * 0.0352778
        
        if not 9 <= larghezza_cm <= 23:
            errori.append(f"Pagina {i+1}: La larghezza ({larghezza_cm:.1f} cm) è fuori dall'intervallo consentito (9-23 cm).")
        
        if not 14 <= altezza_cm <= 31:
            errori.append(f"Pagina {i+1}: L'altezza ({altezza_cm:.1f} cm) è fuori dall'intervallo consentito (14-31 cm).")

    return {
        'is_valid': len(errori) == 0,
        'errors': errori
    }

if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Analizza un file PDF e restituisce un report in formato JSON."
    )
    parser.add_argument(
        "percorso_file", 
        type=str, 
        help="Il percorso completo del file PDF da analizzare."
    )
    args = parser.parse_args()
    
    # Genera il dizionario con i dati dell'analisi
    analysis_result = analizza_pdf_per_json(args.percorso_file)
    
    # Aggiungi i risultati della validazione
    analysis_result['validation'] = valida_pdf(analysis_result)
    
    # Stampa il dizionario come stringa JSON formattata
    print(json.dumps(analysis_result, indent=4, ensure_ascii=False))
