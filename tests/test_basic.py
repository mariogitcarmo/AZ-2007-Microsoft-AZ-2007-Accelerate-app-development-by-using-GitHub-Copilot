"""Testes básicos para o template AZ-2007"""
from src.main import saudacao


def test_saudacao_ok():
    assert saudacao("Mundo") == "Olá, Mundo!"


def test_saudacao_strip_e_vazia():
    import pytest

    with pytest.raises(ValueError):
        saudacao("")
