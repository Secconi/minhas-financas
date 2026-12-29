"""Monta Codigo.gs = servidor.gs + o app (index.html) embutido como texto."""
import json, pathlib
base = pathlib.Path(__file__).parent
html = (base.parent / 'index.html').read_text(encoding='utf-8')
srv = (base / 'servidor.gs').read_text(encoding='utf-8')
out = srv + '\n/* ---------- o app (gerado a partir de index.html; não edite à mão) ---------- */\nconst PAGINA = ' + json.dumps(html, ensure_ascii=True) + ';\n'
(base / 'Codigo.gs').write_text(out, encoding='utf-8')
print('Codigo.gs', len(out), 'bytes')
