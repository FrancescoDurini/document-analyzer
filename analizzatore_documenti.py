import os
import argparse
import json
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime

# Librerie opzionali per formati specifici
try:
    from docx import Document as DocxDocument
    from docx.shared import Inches, Cm, Pt, Twips
    from docx.oxml.ns import qn
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False

try:
    from odf.opendocument import load as load_odt
    from odf import text as odf_text
    from odf import style as odf_style
    from odf import meta as odf_meta
    from odf import draw as odf_draw
    ODT_AVAILABLE = True
except ImportError:
    ODT_AVAILABLE = False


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


def twips_to_cm(twips):
    """Converte twips in centimetri (1 inch = 1440 twips, 1 inch = 2.54 cm)"""
    if twips is None:
        return None
    return round(twips / 1440 * 2.54, 1)


def emu_to_cm(emu):
    """Converte EMU (English Metric Units) in centimetri"""
    if emu is None:
        return None
    # 1 inch = 914400 EMU, 1 inch = 2.54 cm
    return round(emu / 914400 * 2.54, 2)


def extract_text_from_docx_xml(percorso_file):
    """
    Estrae e aggrega il testo da tutte le parti XML rilevanti di un .docx
    (document, header/footer, footnotes, endnotes, textbox content).
    ESCLUDE i commenti (Word non li conta nel conteggio normale).
    Restituisce un dizionario con testo aggregato e conteggi più aderenti a Word.
    """
    texts = []
    paragraph_count = 0
    break_count = 0
    files_scanned = []

    parts_to_scan = [
        'word/document.xml',
        'word/footnotes.xml',
        'word/endnotes.xml'
    ]

    try:
        with zipfile.ZipFile(percorso_file, 'r') as zf:
            for name in zf.namelist():
                lname = name.lower()
                # header/footer may be header1.xml, header2.xml, etc.
                if (lname in parts_to_scan or lname.startswith('word/header') or lname.startswith('word/footer')):
                    try:
                        xml = zf.read(name)
                        files_scanned.append(name)
                        root = ET.fromstring(xml)

                        # Contiamo i paragrafi solo se contengono almeno un elemento testo non vuoto
                        for p in root.iter():
                            tag = p.tag.split('}')[-1] if '}' in p.tag else p.tag
                            if tag == 'p':
                                # cerca discendenti <t> con testo
                                has_text = False
                                for t in p.iter():
                                    ttag = t.tag.split('}')[-1] if '}' in t.tag else t.tag
                                    if ttag == 't' and t.text and t.text.strip():
                                        has_text = True
                                        break
                                if has_text:
                                    paragraph_count += 1

                        for elem in root.iter():
                            tag = elem.tag.split('}')[-1] if '}' in elem.tag else elem.tag
                            if tag == 't' and elem.text:
                                texts.append(elem.text)
                            elif tag == 'br':
                                break_count += 1
                    except Exception:
                        # Ignora file malformati o non parsabili
                        continue
    except Exception:
        return {
            'text': '', 'words': 0, 'paragraphs': 0, 'chars': 0, 'chars_no_spaces': 0, 'line_breaks': 0, 'scanned_files': []
        }

    # Normalizza gli spazi e rimuove eventuali sequenze multiple
    full_text = ' '.join([t.strip() for t in texts if t and t.strip()])
    words = len(full_text.split()) if full_text else 0
    chars = len(full_text)
    chars_no_spaces = len(full_text.replace(' ', ''))

    return {
        'text': full_text,
        'words': words,
        'paragraphs': paragraph_count,
        'chars': chars,
        'chars_no_spaces': chars_no_spaces,
        'line_breaks': break_count,
        'scanned_files': files_scanned
    }


def extract_text_word_exact(percorso_file):
    """
    Estrae il testo usando le regole ottimizzate per avvicinarsi ai conteggi di Word.
    Opzioni applicate: include header/footer, footnotes, endnotes; exclude comments;
    tratta le tabulazioni come spazi; NBSP -> space; normalizza whitespace (collassa gli spazi).
    Restituisce dizionario con conteggi e file scansionati.
    """
    texts = []
    paragraph_count = 0
    files_scanned = []
    parts_to_scan = ['word/document.xml', 'word/footnotes.xml', 'word/endnotes.xml']

    try:
        with zipfile.ZipFile(percorso_file, 'r') as zf:
            for name in zf.namelist():
                lname = name.lower()
                if (lname in parts_to_scan or lname.startswith('word/header') or lname.startswith('word/footer')):
                    try:
                        xml = zf.read(name)
                        files_scanned.append(name)
                        root = ET.fromstring(xml)

                        # Conta paragrafi che contengono testo
                        for p in root.iter():
                            tag = p.tag.split('}')[-1] if '}' in p.tag else p.tag
                            if tag == 'p':
                                has_text = False
                                for node in p.iter():
                                    ntag = node.tag.split('}')[-1] if '}' in node.tag else node.tag
                                    if ntag == 't' and node.text and node.text.strip():
                                        has_text = True
                                        break
                                if has_text:
                                    paragraph_count += 1

                        # Estrai testo, sostituisci tab con spazio, gestisci br/cr
                        for elem in root.iter():
                            tag = elem.tag.split('}')[-1] if '}' in elem.tag else elem.tag
                            if tag == 't' and elem.text is not None:
                                texts.append(elem.text)
                            elif tag == 'tab':
                                texts.append('\t')
                            elif tag in ('br', 'cr'):
                                texts.append('\n')
                    except Exception:
                        continue
    except Exception:
        return {'text': '', 'words': 0, 'paragraphs': 0, 'chars': 0, 'chars_no_spaces': 0, 'scanned_files': []}

    # Compose and normalize
    raw = ''.join(texts)
    # NBSP -> space
    raw = raw.replace('\u00A0', ' ').replace('\xa0', ' ')
    # tabs -> space
    raw = raw.replace('\t', ' ')
    # collapse whitespace
    import re
    normalized = re.sub(r'\s+', ' ', raw).strip()

    words = len(re.findall(r"\S+", normalized))
    chars = len(normalized)
    chars_no_spaces = len(re.sub(r'\s+', '', normalized))

    return {
        'text': normalized,
        'words': words,
        'paragraphs': paragraph_count,
        'chars': chars,
        'chars_no_spaces': chars_no_spaces,
        'scanned_files': files_scanned
    }


def analizza_docx(percorso_file, word_exact=False):
    """
    Analizza un file DOCX e restituisce i dati come dizionario.
    Se word_exact=True usa l'estrazione ottimizzata per allinearsi ai conteggi di Word.
    """
    if not DOCX_AVAILABLE:
        return {"error": "La libreria python-docx non è installata. Esegui: pip install python-docx"}
    
    report = {}
    
    # --- Controllo corruzione e password ---
    try:
        # Verifica che sia un file ZIP valido (DOCX è un archivio ZIP)
        with zipfile.ZipFile(percorso_file, 'r') as zf:
            # Test integrità ZIP
            bad_file = zf.testzip()
            if bad_file:
                return {
                    "error": f"File DOCX corrotto: {bad_file} non valido",
                    "is_corrupted": True
                }
            
            # Verifica presenza file essenziali DOCX
            required_files = ['[Content_Types].xml', 'word/document.xml']
            missing = [f for f in required_files if f not in zf.namelist()]
            if missing:
                return {
                    "error": f"File DOCX non valido: mancano {', '.join(missing)}",
                    "is_corrupted": True
                }
    
    except zipfile.BadZipFile:
        return {
            "error": "File DOCX corrotto: non è un archivio ZIP valido",
            "is_corrupted": True
        }
    except RuntimeError as e:
        # python-docx/zipfile solleva RuntimeError per password
        if 'password' in str(e).lower() or 'encrypted' in str(e).lower():
            return {
                "error": "File DOCX protetto da password",
                "is_password_protected": True
            }
        return {"error": f"Errore nell'apertura del file DOCX: {e}"}
    except Exception as e:
        return {"error": f"Errore nella verifica del file DOCX: {e}"}
    
    # --- Apertura documento ---
    try:
        doc = DocxDocument(percorso_file)
    except Exception as e:
        # Gestione errori specifici python-docx
        error_msg = str(e).lower()
        if 'password' in error_msg or 'encrypted' in error_msg:
            return {
                "error": "File DOCX protetto da password",
                "is_password_protected": True
            }
        elif 'corrupt' in error_msg or 'damaged' in error_msg:
            return {
                "error": f"File DOCX corrotto: {e}",
                "is_corrupted": True
            }
        return {"error": f"Errore nell'apertura del file DOCX: {e}"}
    
    # --- 1. Informazioni Generali sul File ---
    file_size_bytes = os.path.getsize(percorso_file)
    report['file_info'] = {
        'filename': os.path.basename(percorso_file),
        'full_path': percorso_file,
        'format': 'DOCX',
        'size_bytes': file_size_bytes,
        'size_readable': formatta_byte(file_size_bytes),
        'is_password_protected': False,
        'is_corrupted': False
    }
    
    # --- 2. Metadati del Documento ---
    core_props = doc.core_properties
    report['document_metadata'] = {
        'title': core_props.title or None,
        'author': core_props.author or None,
        'subject': core_props.subject or None,
        'keywords': core_props.keywords or None,
        'creator_tool': core_props.last_modified_by or None,
        'creation_date': core_props.created.isoformat() if core_props.created else None,
        'modification_date': core_props.modified.isoformat() if core_props.modified else None,
        'revision': core_props.revision or None,
        'category': core_props.category or None
    }
    
    # --- 3. Dimensioni Pagina ---
    sections = doc.sections
    page_dimensions = []
    
    for i, section in enumerate(sections):
        page_width_twips = section.page_width.twips if section.page_width else None
        page_height_twips = section.page_height.twips if section.page_height else None
        
        # Margini
        left_margin = twips_to_cm(section.left_margin.twips) if section.left_margin else None
        right_margin = twips_to_cm(section.right_margin.twips) if section.right_margin else None
        top_margin = twips_to_cm(section.top_margin.twips) if section.top_margin else None
        bottom_margin = twips_to_cm(section.bottom_margin.twips) if section.bottom_margin else None
        
        page_dimensions.append({
            'section': i + 1,
            'width_cm': twips_to_cm(page_width_twips),
            'height_cm': twips_to_cm(page_height_twips),
            'orientation': 'landscape' if page_width_twips and page_height_twips and page_width_twips > page_height_twips else 'portrait',
            'margins_cm': {
                'left': left_margin,
                'right': right_margin,
                'top': top_margin,
                'bottom': bottom_margin
            }
        })
    
    report['page_setup'] = page_dimensions
    
    # --- 4. Conteggio Contenuto ---
    paragraphs = doc.paragraphs
    tables = doc.tables
    
    # Conta parole e caratteri
    total_text = ""
    for para in paragraphs:
        total_text += para.text + " "
    
    word_count = len(total_text.split())
    char_count = len(total_text)
    char_count_no_spaces = len(total_text.replace(" ", ""))
    
    # Salva i conteggi derivati solo dal corpo come riferimento
    content_stats_body = {
        'paragraphs_count': len(paragraphs),
        'tables_count': len(tables),
        'word_count': word_count,
        'character_count': char_count,
        'character_count_no_spaces': char_count_no_spaces
    }

    # --- Conteggio corretto (include header/footer, note a piè, note di chiusura, caselle testo) ---
    try:
        if word_exact:
            wordlike = extract_text_word_exact(percorso_file)
            method = 'word_exact'
        else:
            wordlike = extract_text_from_docx_xml(percorso_file)
            method = 'xml_aggregated'

        # Usa il conteggio aggregato come "corretto"
        report['content_stats'] = {
            'paragraphs_count': wordlike.get('paragraphs', 0),
            'tables_count': len(tables),
            'word_count': wordlike.get('words', 0),
            'character_count': wordlike.get('chars', 0),
            'character_count_no_spaces': wordlike.get('chars_no_spaces', 0)
        }
        # Metodo usato per il conteggio
        report['content_stats_method'] = method
        # Mantieni i conteggi basati solo sul body per riferimento
        report['content_stats_body'] = content_stats_body
        report['content_stats_scanned_files'] = wordlike.get('scanned_files', [])
    except Exception:
        # Fallback ai conteggi del body
        report['content_stats'] = content_stats_body
        report['content_stats_method'] = 'body_fallback'
        report['content_stats_body'] = content_stats_body
        report['content_stats_scanned_files'] = []
    
    # --- 5. Immagini ---
    images = []
    for rel in doc.part.rels.values():
        if "image" in rel.target_ref:
            try:
                image_part = rel.target_part
                images.append({
                    'filename': os.path.basename(rel.target_ref),
                    'content_type': image_part.content_type if hasattr(image_part, 'content_type') else 'unknown',
                    'size_bytes': len(image_part.blob) if hasattr(image_part, 'blob') else None
                })
            except:
                images.append({
                    'filename': os.path.basename(rel.target_ref),
                    'content_type': 'unknown',
                    'size_bytes': None
                })
    
    report['images'] = {
        'count': len(images),
        'list': images
    }
    
    # --- 6. Font Utilizzati ---
    fonts_used = set()
    for para in paragraphs:
        for run in para.runs:
            if run.font.name:
                fonts_used.add(run.font.name)
    
    report['fonts'] = list(fonts_used)
    
    # --- 7. Stili Utilizzati ---
    styles_used = set()
    for para in paragraphs:
        if para.style:
            styles_used.add(para.style.name)
    
    report['styles'] = list(styles_used)
    
    return report


def extract_text_from_odt_improved(doc, word_exact=True):
    """
    Estrae testo da un documento ODT con conteggi accurati.
    Modalità word_exact: normalizza whitespace (NBSP→space, tab→space, collapse whitespace).
    """
    import re
    
    all_texts = []
    paragraph_count = 0
    
    # Estrai da body paragraphs
    paragraphs = doc.getElementsByType(odf_text.P)
    for para in paragraphs:
        para_text = _extract_text_from_node(para)
        if para_text.strip():  # Conta solo paragrafi non vuoti
            paragraph_count += 1
            all_texts.append(para_text)
    
    # Estrai da header/footer (nelle master pages)
    try:
        from odf.style import MasterPage, Header, Footer
        master_pages = doc.getElementsByType(MasterPage)
        for mp in master_pages:
            headers = mp.getElementsByType(Header)
            for h in headers:
                header_text = _extract_text_from_node(h)
                if header_text.strip():
                    all_texts.append(header_text)
            
            footers = mp.getElementsByType(Footer)
            for f in footers:
                footer_text = _extract_text_from_node(f)
                if footer_text.strip():
                    all_texts.append(footer_text)
    except:
        pass
    
    # Estrai da note
    try:
        from odf.text import Note
        notes = doc.getElementsByType(Note)
        for note in notes:
            note_text = _extract_text_from_node(note)
            if note_text.strip():
                all_texts.append(note_text)
    except:
        pass
    
    # Unisci tutto il testo
    full_text = " ".join(all_texts)
    
    if word_exact:
        # Normalizzazione whitespace simile a DOCX word-exact
        # NBSP (U+00A0) → spazio normale
        full_text = full_text.replace('\u00a0', ' ')
        # Tab → spazio
        full_text = full_text.replace('\t', ' ')
        # Collassa whitespace multipli
        full_text = re.sub(r'\s+', ' ', full_text)
        full_text = full_text.strip()
    
    # Conteggi
    words = full_text.split()
    word_count = len(words)
    char_count = len(full_text)
    char_count_no_spaces = len(full_text.replace(" ", ""))
    
    return {
        'text': full_text,
        'word_count': word_count,
        'character_count': char_count,
        'character_count_no_spaces': char_count_no_spaces,
        'paragraphs_count': paragraph_count
    }


def _extract_text_from_node(node):
    """Estrae ricorsivamente tutto il testo da un nodo ODT."""
    text_parts = []
    
    def traverse(n):
        if hasattr(n, 'data'):
            text_parts.append(n.data)
        if hasattr(n, 'childNodes'):
            for child in n.childNodes:
                traverse(child)
    
    traverse(node)
    return "".join(text_parts)


def analizza_odt(percorso_file, word_exact=True):
    """
    Analizza un file ODT e restituisce i dati come dizionario.
    
    Args:
        percorso_file: Path del file ODT
        word_exact: Se True, applica normalizzazione whitespace per conteggi accurati
    """
    if not ODT_AVAILABLE:
        return {"error": "La libreria odfpy non è installata. Esegui: pip install odfpy"}
    
    report = {}
    
    try:
        doc = load_odt(percorso_file)
    except Exception as e:
        return {"error": f"Errore nell'apertura del file ODT: {e}"}
    
    # --- 1. Informazioni Generali sul File ---
    file_size_bytes = os.path.getsize(percorso_file)
    report['file_info'] = {
        'filename': os.path.basename(percorso_file),
        'full_path': percorso_file,
        'format': 'ODT',
        'size_bytes': file_size_bytes,
        'size_readable': formatta_byte(file_size_bytes)
    }
    
    # --- 2. Metadati del Documento ---
    meta_data = {}
    try:
        meta = doc.meta
        if meta:
            # Estrai metadati dal meta
            for child in meta.childNodes:
                tag_name = child.tagName if hasattr(child, 'tagName') else None
                if tag_name:
                    # Rimuovi namespace
                    simple_name = tag_name.split(':')[-1] if ':' in tag_name else tag_name
                    text_content = ""
                    for node in child.childNodes:
                        if hasattr(node, 'data'):
                            text_content += node.data
                    if text_content:
                        meta_data[simple_name] = text_content
    except Exception as e:
        meta_data['error'] = str(e)
    
    report['document_metadata'] = {
        'title': meta_data.get('title'),
        'author': meta_data.get('creator') or meta_data.get('initial-creator'),
        'subject': meta_data.get('subject'),
        'keywords': meta_data.get('keyword'),
        'creation_date': meta_data.get('creation-date'),
        'modification_date': meta_data.get('date'),
        'generator': meta_data.get('generator'),
        'editing_cycles': meta_data.get('editing-cycles'),
        'editing_duration': meta_data.get('editing-duration')
    }
    
    # --- 3. Dimensioni Pagina ---
    page_dimensions = []
    try:
        automatic_styles = doc.automaticstyles
        for style in automatic_styles.childNodes:
            if hasattr(style, 'tagName') and 'page-layout' in style.tagName:
                props = style.getElementsByType(odf_style.PageLayoutProperties)
                if props:
                    prop = props[0]
                    width = prop.getAttribute('pagewidth')
                    height = prop.getAttribute('pageheight')
                    
                    # Converti in cm
                    def parse_dimension(dim_str):
                        if not dim_str:
                            return None
                        dim_str = str(dim_str)
                        if 'cm' in dim_str:
                            return float(dim_str.replace('cm', ''))
                        elif 'in' in dim_str:
                            return float(dim_str.replace('in', '')) * 2.54
                        elif 'mm' in dim_str:
                            return float(dim_str.replace('mm', '')) / 10
                        return None
                    
                    page_dimensions.append({
                        'width_cm': parse_dimension(width),
                        'height_cm': parse_dimension(height),
                        'margin_top': parse_dimension(prop.getAttribute('margintop')),
                        'margin_bottom': parse_dimension(prop.getAttribute('marginbottom')),
                        'margin_left': parse_dimension(prop.getAttribute('marginleft')),
                        'margin_right': parse_dimension(prop.getAttribute('marginright'))
                    })
    except Exception as e:
        page_dimensions.append({'error': str(e)})
    
    report['page_setup'] = page_dimensions if page_dimensions else [{'width_cm': None, 'height_cm': None}]
    
    # --- 4. Conteggio Contenuto (con word_exact) ---
    extraction = extract_text_from_odt_improved(doc, word_exact=word_exact)
    
    # Conta tabelle
    try:
        from odf.table import Table
        tables = doc.getElementsByType(Table)
        tables_count = len(tables)
    except:
        tables_count = 0
    
    report['content_stats'] = {
        'paragraphs_count': extraction['paragraphs_count'],
        'tables_count': tables_count,
        'word_count': extraction['word_count'],
        'character_count': extraction['character_count'],
        'character_count_no_spaces': extraction['character_count_no_spaces']
    }
    
    # Aggiungi tracking del metodo
    report['content_stats_method'] = 'odt_word_exact' if word_exact else 'odt_basic'
    
    # --- 5. Immagini ---
    images = []
    try:
        frames = doc.getElementsByType(odf_draw.Frame)
        for frame in frames:
            image_elements = frame.getElementsByType(odf_draw.Image)
            for img in image_elements:
                href = img.getAttribute('href')
                if href:
                    images.append({
                        'filename': os.path.basename(str(href)),
                        'path': str(href)
                    })
    except Exception as e:
        pass
    
    report['images'] = {
        'count': len(images),
        'list': images
    }
    
    # --- 6. Font Utilizzati ---
    fonts_used = set()
    try:
        for style in doc.styles.childNodes:
            if hasattr(style, 'getElementsByType'):
                text_props = style.getElementsByType(odf_style.TextProperties)
                for prop in text_props:
                    font_name = prop.getAttribute('fontname')
                    if font_name:
                        fonts_used.add(str(font_name))
    except:
        pass
    
    report['fonts'] = list(fonts_used)
    
    # --- 7. Validazione ---
    validation = valida_odt(doc)
    report['validation'] = validation
    
    return report


def valida_odt(doc):
    """
    Valida la struttura di un documento ODT.
    """
    validation = {
        'is_valid': True,
        'errors': [],
        'warnings': []
    }
    
    try:
        # Verifica presenza body
        body = doc.body
        if not body:
            validation['is_valid'] = False
            validation['errors'].append("Documento senza body")
        
        # Conta pagine (approssimativo tramite paragrafi)
        paragraphs = doc.getElementsByType(odf_text.P)
        # Stima: ogni 35-40 paragrafi ~ 1 pagina
        estimated_pages = max(1, len(paragraphs) // 35 + 1)
        validation['estimated_pages'] = estimated_pages
        
        # Verifica presenza metadati
        if not doc.meta:
            validation['warnings'].append("Documento senza metadati")
        
        # Verifica presenza stili
        if not hasattr(doc, 'styles') or not doc.styles:
            validation['warnings'].append("Documento con stili limitati o assenti")
        
    except Exception as e:
        validation['is_valid'] = False
        validation['errors'].append(f"Errore durante validazione: {e}")
    
    return validation


def analizza_doc_legacy(percorso_file):
    """
    Analizza un file DOC (formato legacy) estraendo informazioni base.
    Nota: il supporto per DOC è limitato senza librerie specifiche.
    """
    report = {}
    
    # --- 1. Informazioni Generali sul File ---
    file_size_bytes = os.path.getsize(percorso_file)
    report['file_info'] = {
        'filename': os.path.basename(percorso_file),
        'full_path': percorso_file,
        'format': 'DOC (Legacy)',
        'size_bytes': file_size_bytes,
        'size_readable': formatta_byte(file_size_bytes),
        'is_password_protected': False,
        'is_corrupted': False
    }
    
    report['warning'] = "Il formato DOC legacy ha supporto limitato. Per un'analisi completa, convertire il file in DOCX."
    
    # Prova a leggere alcune informazioni base usando OLE
    try:
        import olefile
        
        # Verifica se il file è un OLE valido
        if not olefile.isOleFile(percorso_file):
            report['file_info']['is_corrupted'] = True
            report['document_metadata'] = {
                'error': "File DOC corrotto: non è un file OLE valido"
            }
            return report
        
        ole = olefile.OleFileIO(percorso_file)
        
        # Metadati
        meta = ole.get_metadata()
        
        # Verifica se il file è crittografato/protetto da password
        # I file DOC crittografati hanno stream EncryptedPackage o EncryptionInfo
        is_encrypted = False
        try:
            if ole.exists('EncryptedPackage') or ole.exists('EncryptionInfo') or ole.exists('0Table') or ole.exists('1Table'):
                # Verifica signature di crittografia
                if ole.exists('EncryptedPackage'):
                    is_encrypted = True
        except:
            pass
        
        if is_encrypted:
            report['file_info']['is_password_protected'] = True
            report['document_metadata'] = {
                'error': "File DOC protetto da password"
            }
            ole.close()
            return report
        
        report['document_metadata'] = {
            'title': meta.title.decode('utf-8', errors='ignore') if meta.title else None,
            'author': meta.author.decode('utf-8', errors='ignore') if meta.author else None,
            'subject': meta.subject.decode('utf-8', errors='ignore') if meta.subject else None,
            'keywords': meta.keywords.decode('utf-8', errors='ignore') if meta.keywords else None,
            'creation_date': meta.create_time.isoformat() if meta.create_time else None,
            'modification_date': meta.last_saved_time.isoformat() if meta.last_saved_time else None,
            'last_author': meta.last_saved_by.decode('utf-8', errors='ignore') if meta.last_saved_by else None,
            'revision': meta.revision_number.decode('utf-8', errors='ignore') if meta.revision_number else None,
            'application': meta.creating_application.decode('utf-8', errors='ignore') if meta.creating_application else None
        }
        
        ole.close()
        
    except ImportError:
        report['document_metadata'] = {
            'error': "Libreria olefile non installata. Esegui: pip install olefile"
        }
    except Exception as e:
        error_msg = str(e).lower()
        if 'password' in error_msg or 'encrypted' in error_msg:
            report['file_info']['is_password_protected'] = True
            report['document_metadata'] = {
                'error': "File DOC protetto da password"
            }
        elif 'corrupt' in error_msg or 'invalid' in error_msg:
            report['file_info']['is_corrupted'] = True
            report['document_metadata'] = {
                'error': f"File DOC corrotto: {e}"
            }
        else:
            report['document_metadata'] = {
                'error': f"Impossibile leggere i metadati: {e}"
            }
    
    return report


def analizza_pages(percorso_file, word_exact=True):
    """
    Analizza un file Pages (Apple) estraendo informazioni complete.
    I file Pages (v5+) sono archivi ZIP con formato IWA (iWork Archive).
    
    Args:
        percorso_file: Path del file Pages
        word_exact: Se True, applica normalizzazione whitespace per conteggi accurati
    """
    import re
    
    report = {}
    
    # --- 1. Informazioni Generali sul File ---
    file_size_bytes = os.path.getsize(percorso_file)
    report['file_info'] = {
        'filename': os.path.basename(percorso_file),
        'full_path': percorso_file,
        'format': 'Pages (Apple)',
        'size_bytes': file_size_bytes,
        'size_readable': formatta_byte(file_size_bytes),
        'is_password_protected': False,
        'is_corrupted': False
    }
    
    # --- Controllo corruzione e password ---
    try:
        # Verifica che sia un file ZIP valido
        with zipfile.ZipFile(percorso_file, 'r') as zf:
            # Test integrità ZIP
            bad_file = zf.testzip()
            if bad_file:
                report['file_info']['is_corrupted'] = True
                return {
                    **report,
                    "error": f"File Pages corrotto: {bad_file} non valido",
                    "is_corrupted": True
                }
            
            # Verifica presenza file essenziali Pages
            file_list = zf.namelist()
            has_index = any('Index/' in f for f in file_list)
            
            if not has_index:
                report['file_info']['is_corrupted'] = True
                return {
                    **report,
                    "error": "File Pages non valido: manca directory Index/",
                    "is_corrupted": True
                }
    
    except zipfile.BadZipFile:
        report['file_info']['is_corrupted'] = True
        return {
            **report,
            "error": "File Pages corrotto: non è un archivio ZIP valido (potrebbe essere formato Pages '09 o precedente)",
            "is_corrupted": True
        }
    except Exception as e:
        error_msg = str(e).lower()
        if 'password' in error_msg or 'encrypted' in error_msg:
            report['file_info']['is_password_protected'] = True
            return {
                **report,
                "error": "File Pages protetto da password",
                "is_password_protected": True
            }
        return {
            **report,
            "error": f"Errore nella verifica del file Pages: {e}"
        }
    
    # --- 2. Estrazione contenuto ---
    try:
        with zipfile.ZipFile(percorso_file, 'r') as zf:
            file_list = zf.namelist()
            
            # Cerca metadati buildVersionHistory.plist
            metadata = {}
            for fname in file_list:
                if 'buildVersionHistory.plist' in fname or 'metadata.plist' in fname:
                    try:
                        content = zf.read(fname).decode('utf-8', errors='ignore')
                        # Estrazione rudimentale da plist XML
                        if '<key>BNDocumentVersion</key>' in content:
                            import re
                            version_match = re.search(r'<integer>(\d+)</integer>', content)
                            if version_match:
                                metadata['pages_version'] = version_match.group(1)
                    except:
                        pass
            
            # Cerca immagini
            images = [f for f in file_list if any(ext in f.lower() for ext in ['.jpg', '.jpeg', '.png', '.gif', '.tiff', '.pdf'])]
            
            # Prova estrazione testo da Index/Document.iwa o file IWA
            all_text = []
            iwa_files = [f for f in file_list if f.endswith('.iwa')]
            
            for iwa_file in iwa_files:
                try:
                    # I file IWA sono Protobuf compressi, proviamo estrazione grezza
                    content = zf.read(iwa_file)
                    # Estrai stringhe leggibili (bytes stampabili)
                    text_chunks = re.findall(b'[\\x20-\\x7E]{4,}', content)
                    for chunk in text_chunks:
                        try:
                            decoded = chunk.decode('utf-8', errors='ignore')
                            # Filtra metadata/noise comune
                            if len(decoded) > 3 and not decoded.startswith('com.apple') and not decoded.startswith('NS'):
                                all_text.append(decoded)
                        except:
                            pass
                except:
                    pass
            
            # Unisci testo estratto
            full_text = ' '.join(all_text)
            
            # Pulizia e normalizzazione
            if word_exact:
                # NBSP → space
                full_text = full_text.replace('\u00a0', ' ')
                # Tab → space
                full_text = full_text.replace('\t', ' ')
                # Collassa whitespace
                full_text = re.sub(r'\s+', ' ', full_text)
                full_text = full_text.strip()
            
            # Conteggi approssimativi
            words = full_text.split()
            word_count = len(words)
            char_count = len(full_text)
            char_count_no_spaces = len(full_text.replace(" ", ""))
            
            # Stima paragrafi (difficile senza parsing completo)
            # Usiamo pattern comuni di separazione
            paragraphs_estimate = max(1, full_text.count('. ') + full_text.count('? ') + full_text.count('! '))
            
            report['document_metadata'] = {
                'pages_version': metadata.get('pages_version'),
                'generator': 'Apple Pages',
                'note': 'Metadati limitati - formato IWA non completamente supportato'
            }
            
            report['content_stats'] = {
                'word_count': word_count,
                'character_count': char_count,
                'character_count_no_spaces': char_count_no_spaces,
                'paragraphs_count': paragraphs_estimate,
                'note': 'Conteggi approssimativi - estrazione grezza da formato IWA'
            }
            
            report['content_stats_method'] = 'pages_iwa_extraction' if word_exact else 'pages_basic'
            
            report['images'] = {
                'count': len(images),
                'list': [{'filename': os.path.basename(img)} for img in images[:20]]  # Limita a 20
            }
            
            report['internal_structure'] = {
                'total_files': len(file_list),
                'iwa_files_count': len(iwa_files),
                'has_preview': any('preview' in f.lower() or 'quicklook' in f.lower() for f in file_list),
                'has_index': any('Index/' in f for f in file_list)
            }
            
            # Validazione
            validation = {
                'is_valid': True,
                'errors': [],
                'warnings': [
                    'Pages è un formato proprietario Apple con supporto limitato',
                    'I conteggi sono approssimativi basati su estrazione grezza',
                    'Per analisi accurata, esportare in DOCX o PDF da Pages'
                ]
            }
            
            if word_count == 0:
                validation['warnings'].append('Nessun testo estratto - potrebbe essere documento vuoto o formato non supportato')
            
            report['validation'] = validation
    
    except Exception as e:
        report['error'] = f"Errore nell'analisi del file Pages: {e}"
        report['file_info']['is_corrupted'] = True
    
    report['warning'] = "Il formato Pages ha supporto limitato. Per un'analisi completa, esportare in DOCX o PDF."
    
    return report


def analizza_documento(percorso_file, word_exact=True):
    """
    Analizza un documento in base alla sua estensione.
    Supporta: DOCX, ODT, DOC, Pages
    Per default usa la modalità Word-exact; passare word_exact=False per disattivarla.
    """
    if not os.path.exists(percorso_file):
        return {"error": f"Il file '{percorso_file}' non esiste."}
    
    _, ext = os.path.splitext(percorso_file)
    ext = ext.lower()
    
    if ext == '.docx':
        return analizza_docx(percorso_file, word_exact=word_exact)
    elif ext == '.odt':
        return analizza_odt(percorso_file, word_exact=word_exact)
    elif ext == '.doc':
        return analizza_doc_legacy(percorso_file)
    elif ext == '.pages':
        return analizza_pages(percorso_file, word_exact=word_exact)
    else:
        return {"error": f"Formato '{ext}' non supportato. Formati supportati: .docx, .odt, .doc, .pages"}


def valida_documento(dati_analisi):
    """
    Valida il documento in base a regole predefinite.
    """
    errori = []
    warnings = []
    
    # Verifica se c'è un errore nell'analisi
    if 'error' in dati_analisi:
        return {
            'is_valid': False,
            'errors': [dati_analisi['error']],
            'warnings': []
        }
    
    # 1. Verifica dimensioni pagina
    page_setup = dati_analisi.get('page_setup', [])
    for i, page in enumerate(page_setup):
        width = page.get('width_cm')
        height = page.get('height_cm')
        
        if width and height:
            # Controlla orientamento e scambia se landscape
            if width > height:
                width, height = height, width
            
            if not 9 <= width <= 23:
                errori.append(f"Sezione {i+1}: La larghezza ({width} cm) è fuori dall'intervallo consentito (9-23 cm).")
            
            if not 14 <= height <= 31:
                errori.append(f"Sezione {i+1}: L'altezza ({height} cm) è fuori dall'intervallo consentito (14-31 cm).")
    
    # 2. Verifica presenza immagini (warning se molte immagini)
    images = dati_analisi.get('images', {})
    if images.get('count', 0) > 50:
        warnings.append(f"Il documento contiene molte immagini ({images.get('count')}), verificare la qualità per la stampa.")
    
    # 3. Warning per formato legacy
    if dati_analisi.get('warning'):
        warnings.append(dati_analisi['warning'])
    
    return {
        'is_valid': len(errori) == 0,
        'errors': errori,
        'warnings': warnings
    }


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Analizza un documento (DOCX, ODT, DOC, Pages) e restituisce un report in formato JSON."
    )
    parser.add_argument(
        "percorso_file", 
        type=str, 
        help="Il percorso completo del documento da analizzare."
    )
    group = parser.add_mutually_exclusive_group()
    group.add_argument('--word-exact', dest='word_exact', action='store_true', help='Usa la modalità Word-exact (default)')
    group.add_argument('--no-word-exact', dest='word_exact', action='store_false', help='Disabilita la modalità Word-exact')
    parser.set_defaults(word_exact=True)
    args = parser.parse_args()
    
    # Genera il dizionario con i dati dell'analisi
    analysis_result = analizza_documento(args.percorso_file, word_exact=args.word_exact)
    
    # Aggiungi i risultati della validazione
    analysis_result['validation'] = valida_documento(analysis_result)
    
    # Stampa il dizionario come stringa JSON formattata
    print(json.dumps(analysis_result, indent=4, ensure_ascii=False, default=str))
