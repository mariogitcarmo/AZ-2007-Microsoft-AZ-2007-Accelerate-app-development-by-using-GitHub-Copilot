"""Configuração de testes para garantir que a raiz do projeto esteja em sys.path."""
from __future__ import annotations

import sys
from pathlib import Path


# Adiciona a raiz do projeto (duas pastas acima deste arquivo) ao sys.path
ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))
