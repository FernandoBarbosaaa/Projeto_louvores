"""Ponto de entrada do Gerenciador de Louvores (Biblioteca SQLite + Excel + PowerPoint)."""

from __future__ import annotations

from pathlib import Path

from src.ui.app import LouvoresApp


def main() -> None:
    pasta_raiz = Path(__file__).resolve().parent
    app = LouvoresApp(pasta_raiz=pasta_raiz)
    app.mainloop()


if __name__ == "__main__":
    main()
