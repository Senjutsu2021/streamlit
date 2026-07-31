from __future__ import annotations

import ast
from pathlib import Path

APP = Path("streamlit_app.py")


def source() -> str:
    return APP.read_text(encoding="utf-8")


def test_application_is_valid_python() -> None:
    ast.parse(source())


def test_complete_societary_journey_is_exposed() -> None:
    expected_modules = [
        "Visão Executiva",
        "Cadastro & QSA",
        "Linha do Tempo",
        "Obrigações",
        "Estúdio de Atos",
        "Livros Societários",
        "Inscrições & Licenças",
        "Atos Junta Comercial",
        "Due Diligence",
        "Filiais",
        "e-BEF",
        "Tarefas",
        "Cofre",
        "Hub & LGPD",
        "BI & Auditoria",
    ]
    text = source()
    missing = [module for module in expected_modules if module not in text]
    assert not missing, f"Módulos ausentes: {missing}"


def test_document_controls_are_present() -> None:
    text = source()
    expected_controls = [
        "SimpleDocTemplate",
        "sha256",
        "onFirstPage=footer",
        "onLaterPages=footer",
        "application/pdf",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    ]
    missing = [control for control in expected_controls if control not in text]
    assert not missing, f"Controles documentais ausentes: {missing}"


def test_governance_controls_are_present() -> None:
    text = source()
    expected_controls = [
        "audit_log",
        "human_review",
        "Revisão humana obrigatória",
        "Mascaramento de documentos pessoais",
        "Não retenção no provedor de IA",
    ]
    missing = [control for control in expected_controls if control not in text]
    assert not missing, f"Controles de governança ausentes: {missing}"


def test_no_provider_api_key_is_embedded() -> None:
    text = source().lower()
    forbidden = ["sk-proj-", "sk-live-", "openai_api_key ="]
    assert not any(token in text for token in forbidden)
