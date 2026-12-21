"""config.json é editado à mão: tem de tolerar o que os editores fazem e explicar o resto."""
import json
from datetime import date

import pytest

from zepp_life_excel_ia import config as configuracao


def escrever(projeto, texto, encoding="utf-8"):
    projeto["config"].write_text(texto, encoding=encoding)
    return configuracao.carregar(projeto["config"])


def test_aceita_bom(projeto):
    texto = projeto["config"].read_text(encoding="utf-8")
    assert escrever(projeto, texto, "utf-8-sig").inicio == date(2026, 1, 4)


def test_erro_de_escrita_diz_onde(projeto):
    texto = projeto["config"].read_text(encoding="utf-8").rstrip()
    with pytest.raises(ValueError, match=r"config\.json tem um erro de escrita perto da linha \d+.*vírgula a mais"):
        escrever(projeto, texto[:-1] + ",\n}")
    with pytest.raises(ValueError, match="não está gravado em UTF-8"):
        escrever(projeto, texto.replace("Ao acordar", "À noite"), "cp1252")
    with pytest.raises(ValueError, match="objeto JSON"):
        escrever(projeto, "[]")


def test_chave_mal_escrita_e_avisada(projeto, capsys):
    dados = json.loads(projeto["config"].read_text(encoding="utf-8"))
    dados.update({"fase": [], "_comentario": "não avisar", "xyz": 1,
                  "fases": [{"nome": "Cut", "inicio": "2026-01-04", "objectivo": "x"}]})
    escrever(projeto, json.dumps(dados))
    avisos = capsys.readouterr().out.splitlines()
    assert len(avisos) == 3 and all(a.startswith("Aviso: ") for a in avisos)      # o atualizador mostra linhas "Aviso"
    assert "'fase'" in avisos[0] and "Queria escrever 'fases'?" in avisos[0]
    assert "Queria" not in avisos[1] and "'objetivo'?" in avisos[2]


def test_data_invalida(projeto):
    dados = json.loads(projeto["config"].read_text(encoding="utf-8"))
    with pytest.raises(ValueError, match="'inicio_transformacao' tem de ser uma data"):
        escrever(projeto, json.dumps({**dados, "inicio_transformacao": "04/01/2026"}))
    with pytest.raises(ValueError, match="'inicio da fase Bulk' tem de ser uma data"):
        escrever(projeto, json.dumps({**dados, "fases": [{"nome": "Bulk", "inicio": "22-11-2026"}]}))
