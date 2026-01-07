import json
from typing import Dict
import analizzatore_json as pdf_module


def analyze_pdf(path: str) -> Dict:
    """Wrapper around existing PDF analyzer."""
    res = pdf_module.analizza_pdf_per_json(path)
    # Add validation info
    res['validation'] = pdf_module.valida_pdf(res)
    return res


def validate_pdf(data: Dict) -> Dict:
    return pdf_module.valida_pdf(data)
