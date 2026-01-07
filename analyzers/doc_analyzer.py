from typing import Dict, Optional, Tuple
import os
import shutil
import subprocess
import tempfile
import analizzatore_documenti as doc_module


def _convert_doc_to_docx(path: str) -> Tuple[Optional[str], Optional[str]]:
    """Tentativo di convertire .doc -> .docx usando soffice (LibreOffice) o unoconv.
    Restituisce (output_path, temp_dir) se successo, altrimenti (None, temp_dir_or_none).
    """
    soffice = shutil.which('soffice')
    if soffice:
        tmpdir = tempfile.mkdtemp()
        try:
            cmd = [soffice, '--headless', '--convert-to', 'docx', '--outdir', tmpdir, path]
            proc = subprocess.run(cmd, capture_output=True, text=True)
            if proc.returncode == 0:
                base = os.path.splitext(os.path.basename(path))[0] + '.docx'
                outpath = os.path.join(tmpdir, base)
                if os.path.exists(outpath):
                    return outpath, tmpdir
            return None, tmpdir
        except Exception:
            try:
                shutil.rmtree(tmpdir)
            except Exception:
                pass
            return None, None

    unoconv = shutil.which('unoconv')
    if unoconv:
        tmpdir = tempfile.mkdtemp()
        try:
            cmd = [unoconv, '-f', 'docx', '-o', tmpdir, path]
            proc = subprocess.run(cmd, capture_output=True, text=True)
            if proc.returncode == 0:
                base = os.path.splitext(os.path.basename(path))[0] + '.docx'
                outpath = os.path.join(tmpdir, base)
                if os.path.exists(outpath):
                    return outpath, tmpdir
            return None, tmpdir
        except Exception:
            try:
                shutil.rmtree(tmpdir)
            except Exception:
                pass
            return None, None

    return None, None


def analyze_doc(path: str, word_exact: bool = True) -> Dict:
    """General entry point: auto-detect extension and analyze.

    For legacy .doc files, attempt to convert to .docx using LibreOffice/unoconv if available;
    otherwise fall back to metadata-only analysis.
    """
    _, ext = os.path.splitext(path)
    ext = ext.lower()

    if ext == '.doc':
        converted, tmpdir = _convert_doc_to_docx(path)
        if converted:
            try:
                res = analyze_docx(converted, word_exact=word_exact)
                res['conversion'] = {'from': path, 'to': converted}
                return res
            finally:
                # pulizia della directory temporanea
                try:
                    shutil.rmtree(tmpdir)
                except Exception:
                    pass
        else:
            # Fallback: analisi limitata del DOC legacy
            res = doc_module.analizza_doc_legacy(path)
            # Aggiungi warning chiaro nell'output
            res.setdefault('warnings', [])
            res['warnings'].append('Conversione automatica .doc non disponibile. Per analisi completa, installare LibreOffice o convertire il file in DOCX/PDF.')
            return res

    # Per tutti gli altri casi (.docx, .odt, .pages) riusiamo l'analizzatore esistente
    return doc_module.analizza_documento(path, word_exact=word_exact)


def analyze_docx(path: str, word_exact: bool = True) -> Dict:
    return doc_module.analizza_docx(path, word_exact=word_exact)
