"""
paths.py
Resolve caminhos de forma que funcionem tanto rodando `python app.py`
quanto dentro do .exe gerado pelo PyInstaller.

Duas categorias de caminho, que NÃO podem ser confundidas:

1. Recursos do próprio app (templates/, static/) — somem e voltam a cada
   execução, então tanto faz onde ficam; usam resource_path().

2. Dados do usuário (config.json, data/okrs.xlsx, backups) — precisam
   sobreviver entre execuções e ficar ao lado do .exe real, nunca dentro
   da pasta temporária que o PyInstaller cria e apaga a cada início.
   Usam app_dir().
"""
import os
import sys


def resource_path(*parts):
    """Caminho para um recurso agrupado dentro do executável (templates, static)."""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, *parts)


def app_dir():
    """Pasta onde o .exe (ou o app.py, em desenvolvimento) realmente está —
    é aqui que config.json e a pasta data/ devem morar, para persistirem."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))
