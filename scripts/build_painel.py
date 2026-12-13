"""Gera o painel final (um único .html que funciona offline).

Baixa as bibliotecas do npm, embute tudo no template e grava em docs/index.html,
que também é a página publicada no GitHub Pages.

Uso:  python scripts/build_painel.py
Requer: Node/npm no PATH (só para baixar as bibliotecas).
"""
import pathlib
import shutil
import subprocess
import tarfile

RAIZ = pathlib.Path(__file__).resolve().parent.parent
BUILD = RAIZ / "build" / "libs"
TEMPLATE = RAIZ / "painel" / "painel_template.html"
SAIDA = RAIZ / "docs" / "index.html"

# placeholder no template -> (pacote npm, arquivo dentro do pacote)
LIBS = {
    "/*__XLSX__*/": ("xlsx@0.18.5", "dist/xlsx.full.min.js"),
    "/*__CHART__*/": ("chart.js@4.4.6", "dist/chart.umd.js"),
    "/*__H2C__*/": ("html2canvas@1.4.1", "dist/html2canvas.min.js"),
    "/*__JSPDF__*/": ("jspdf@2.5.2", "dist/jspdf.umd.min.js"),
}


def baixar(pacote: str) -> pathlib.Path:
    destino = BUILD / pacote.replace("@", "-")
    if destino.exists():
        return destino
    BUILD.mkdir(parents=True, exist_ok=True)
    nome_tgz = subprocess.run(
        ["npm", "pack", pacote, "--silent"], cwd=BUILD, check=True,
        capture_output=True, text=True, shell=(shutil.which("npm") or "").endswith(".cmd"),
    ).stdout.strip().splitlines()[-1]
    with tarfile.open(BUILD / nome_tgz) as tgz:
        tgz.extractall(destino, filter="data")
    return destino


def main() -> None:
    html = TEMPLATE.read_text(encoding="utf-8")
    for marcador, (pacote, arquivo) in LIBS.items():
        codigo = (baixar(pacote) / "package" / arquivo).read_text(encoding="utf-8")
        if "</script" in codigo.lower():
            raise SystemExit(f"{pacote} contém </script>; não dá para embutir com segurança")
        html = html.replace(marcador, codigo, 1)
    SAIDA.parent.mkdir(parents=True, exist_ok=True)
    SAIDA.write_text(html, encoding="utf-8")
    print(f"Painel gerado: {SAIDA.relative_to(RAIZ)} ({SAIDA.stat().st_size / 1e6:.1f} MB)")


if __name__ == "__main__":
    main()
