import sys
import os
# Ensure project root is on sys.path so local package imports work when executed as script
sys.path.insert(0, os.path.dirname(os.path.dirname(__file__)))

import argparse
import json
from analyzers import pdf_analyzer, doc_analyzer
from analyzers.pdf_analyzer import analyze_pdf


def write_json_if_requested(data, out_path=None, pretty=True):
    if out_path:
        with open(out_path, 'w', encoding='utf-8') as f:
            if pretty:
                json.dump(data, f, ensure_ascii=False, indent=4)
            else:
                json.dump(data, f, ensure_ascii=False)
        print(f"JSON salvato: {out_path}")


def cmd_pdf(args):
    res = analyze_pdf(args.file)
    if args.output:
        write_json_if_requested(res, args.output)
    else:
        print(json.dumps(res, indent=4, ensure_ascii=False, default=str))


def cmd_doc(args):
    res = doc_analyzer.analyze_doc(args.file, word_exact=not args.no_word_exact)
    if args.output:
        write_json_if_requested(res, args.output)
    else:
        print(json.dumps(res, indent=4, ensure_ascii=False, default=str))


def cmd_docx(args):
    res = doc_analyzer.analyze_docx(args.file, word_exact=not args.no_word_exact)
    if args.output:
        write_json_if_requested(res, args.output)
    else:
        print(json.dumps(res, indent=4, ensure_ascii=False, default=str))


def cmd_pages(args):
    # Pages analyzer uses the same doc analyzer entry (limited support)
    res = doc_analyzer.analyze_doc(args.file, word_exact=not args.no_word_exact)
    if args.output:
        write_json_if_requested(res, args.output)
    else:
        print(json.dumps(res, indent=4, ensure_ascii=False, default=str))


def cmd_report(args):
    # Use existing report generator
    from genera_report_documento import genera_report_documento_pdf, analizza_documento, valida_documento
    res = analizza_documento(args.file, word_exact=(not args.no_word_exact))
    res['validation'] = valida_documento(res)
    out = args.output or os.path.splitext(os.path.basename(args.file))[0] + '_report.pdf'
    genera_report_documento_pdf(res, out)
    print(f"Report generato: {out}")


def cmd_auto(args):
    """
    Rileva automaticamente il tipo di file dall'estensione e analizza.
    """
    _, ext = os.path.splitext(args.file)
    ext = ext.lower()
    
    if ext == '.pdf':
        cmd_pdf(args)
    elif ext in ['.docx', '.doc', '.odt', '.pages']:
        cmd_doc(args)
    else:
        print(f"Errore: Formato '{ext}' non riconosciuto.")
        print("Formati supportati: .pdf, .docx, .doc, .odt, .pages")
        sys.exit(1)


def main():
    # Intercetta caso senza subcommand: "python analizza.py file.ext"
    # Se il primo argomento non è un subcommand noto e non inizia con '-', usa auto-detect
    known_cmds = {'auto', 'pdf', 'doc', 'docx', 'pages', 'report', '-h', '--help'}
    if len(sys.argv) > 1 and sys.argv[1] not in known_cmds and not sys.argv[1].startswith('-'):
        # Inserisci 'auto' come subcommand
        sys.argv.insert(1, 'auto')
    
    parser = argparse.ArgumentParser(
        description='Analizza documenti (PDF, DOCX, ODT, DOC, Pages) - Rileva automaticamente il formato',
        epilog='Esempi:\n'
               '  python analizza.py documento.pdf\n'
               '  python analizza.py documento.docx -o output.json\n'
               '  python analizza.py documento.odt --no-word-exact\n',
        formatter_class=argparse.RawDescriptionHelpFormatter
    )
    sub = parser.add_subparsers(dest='cmd')
    
    # Comando AUTO (default) - rileva automaticamente
    p_auto = sub.add_parser('auto', help='Rileva automaticamente formato (default se non specificato)')
    p_auto.add_argument('file', help='File da analizzare')
    p_auto.add_argument('-o','--output', help='Percorso per salvare JSON di output')
    p_auto.add_argument('--no-word-exact', action='store_true', help='Disabilita modalità Word-exact per documenti')
    p_auto.add_argument('-v','--verbose', action='store_true', help='Modalità verbose')
    p_auto.set_defaults(func=cmd_auto)

    p_pdf = sub.add_parser('pdf', help='Analizza un PDF')
    p_pdf.add_argument('file')
    p_pdf.add_argument('-o','--output', help='Percorso per salvare JSON di output')
    p_pdf.add_argument('-v','--verbose', action='store_true', help='Più verboso')
    p_pdf.set_defaults(func=cmd_pdf)

    p_doc = sub.add_parser('doc', help='Analizza un documento (docx, odt, doc, pages)')
    p_doc.add_argument('file')
    p_doc.add_argument('-o','--output', help='Percorso per salvare JSON di output')
    group = p_doc.add_mutually_exclusive_group()
    group.add_argument('--no-word-exact', action='store_true', help='Disabilita modalità Word-exact')
    p_doc.add_argument('-v','--verbose', action='store_true', help='Più verboso')
    p_doc.set_defaults(func=cmd_doc)

    p_docx = sub.add_parser('docx', help='Analizza un file DOCX')
    p_docx.add_argument('file')
    p_docx.add_argument('-o','--output', help='Percorso per salvare JSON di output')
    p_docx.add_argument('--no-word-exact', action='store_true', help='Disabilita modalità Word-exact')
    p_docx.add_argument('-v','--verbose', action='store_true', help='Più verboso')
    p_docx.set_defaults(func=cmd_docx)

    p_pages = sub.add_parser('pages', help='Analizza un file Pages (supporto limitato)')
    p_pages.add_argument('file')
    p_pages.add_argument('-o','--output', help='Percorso per salvare JSON di output')
    p_pages.add_argument('--no-word-exact', action='store_true', help='Disabilita modalità Word-exact')
    p_pages.add_argument('-v','--verbose', action='store_true', help='Più verboso')
    p_pages.set_defaults(func=cmd_pages)

    p_report = sub.add_parser('report', help='Genera report PDF dal documento')
    p_report.add_argument('file')
    p_report.add_argument('-o','--output', help='Percorso output PDF')
    group2 = p_report.add_mutually_exclusive_group()
    group2.add_argument('--no-word-exact', action='store_true', help='Disabilita modalità Word-exact')
    p_report.add_argument('-v','--verbose', action='store_true', help='Più verboso')
    p_report.set_defaults(func=cmd_report)

    args = parser.parse_args()
    
    if not hasattr(args, 'func'):
        parser.print_help()
        return
    args.func(args)

if __name__ == '__main__':
    main()
