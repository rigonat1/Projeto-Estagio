# -*- coding: utf-8 -*-
"""Cache local SQLite para resultados mensais do extrator NEWPARTS."""

from __future__ import annotations

import json
import sqlite3
from datetime import datetime, timedelta
from contextlib import closing
from pathlib import Path
from typing import Any


class CacheLocal:
    """Armazena resultados consolidados por chave, com validade configurável.

    O banco é criado na pasta ``cache`` na raiz do projeto (um nível acima
    deste módulo). SQLite faz parte da biblioteca padrão do Python; não é
    necessário instalar dependências.
    """

    def __init__(
        self,
        caminho: str | Path | None = None,
        validade_dias: int = 7,
    ) -> None:
        if validade_dias < 0:
            raise ValueError("validade_dias não pode ser negativo")

        pasta_projeto = Path(__file__).resolve().parents[1]
        self.caminho = Path(caminho) if caminho else (
            pasta_projeto / "cache" / "newparts_cache.sqlite3"
        )
        self.caminho.parent.mkdir(parents=True, exist_ok=True)
        self.validade_dias = validade_dias
        self._inicializar()

    def _conectar(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.caminho, timeout=30)
        conn.execute("PRAGMA busy_timeout = 30000")
        return conn

    def _inicializar(self) -> None:
        with closing(self._conectar()) as conn:
            with conn:
                conn.execute("PRAGMA journal_mode = WAL")
                conn.execute("PRAGMA synchronous = NORMAL")
                conn.execute(
                    """
                    CREATE TABLE IF NOT EXISTS cache_dados (
                        chave TEXT PRIMARY KEY,
                        dados_json TEXT NOT NULL,
                        atualizado_em TEXT NOT NULL,
                        quantidade_registros INTEGER NOT NULL DEFAULT 0
                    )
                    """
                )

    def obter(
        self,
        chave: str,
        validade_dias: int | None = None,
    ) -> Any | None:
        """Retorna os dados se existirem e ainda estiverem dentro da validade.

        ``validade_dias`` permite usar uma validade específica para uma chave
        (por exemplo, categorias de produto, que mudam com pouca frequência),
        sem alterar a validade padrão do cache de vendas.

        ``[]`` é um resultado válido (consulta sem registros); ``None`` indica
        cache inexistente, vencido ou inválido.
        """
        validade = self.validade_dias if validade_dias is None else validade_dias
        with closing(self._conectar()) as conn:
            linha = conn.execute(
                "SELECT dados_json, atualizado_em "
                "FROM cache_dados WHERE chave = ?",
                (chave,),
            ).fetchone()

        if linha is None:
            return None

        dados_json, atualizado_em = linha
        try:
            data_cache = datetime.fromisoformat(atualizado_em)
            if datetime.now() - data_cache > timedelta(days=validade):
                return None
            return json.loads(dados_json)
        except (TypeError, ValueError, json.JSONDecodeError):
            # Cache corrompido: considera como não encontrado para que a fonte
            # oficial seja consultada novamente e o registro seja substituído.
            return None

    def salvar(self, chave: str, dados: Any) -> None:
        """Insere ou substitui os dados associados à chave."""
        dados_json = json.dumps(
            dados,
            ensure_ascii=False,
            allow_nan=False,
            separators=(",", ":"),
        )
        quantidade = len(dados) if hasattr(dados, "__len__") else 1
        agora = datetime.now().isoformat(timespec="seconds")

        with closing(self._conectar()) as conn:
            with conn:
                conn.execute(
                    """
                    INSERT INTO cache_dados
                        (chave, dados_json, atualizado_em, quantidade_registros)
                    VALUES (?, ?, ?, ?)
                    ON CONFLICT(chave) DO UPDATE SET
                        dados_json = excluded.dados_json,
                        atualizado_em = excluded.atualizado_em,
                        quantidade_registros = excluded.quantidade_registros
                    """,
                    (chave, dados_json, agora, quantidade),
                )

    def limpar(self) -> None:
        """Remove todas as entradas do cache, sem excluir o arquivo SQLite."""
        with closing(self._conectar()) as conn:
            with conn:
                conn.execute("DELETE FROM cache_dados")

    def purgar_antigos(self, dias: int = 90) -> int:
        """Remove entradas mais antigas que ``dias`` e retorna a quantidade.

        Evita que o banco local cresça indefinidamente com chaves de snapshots
        antigos. A retenção deve ser maior que a maior validade usada.
        """
        if dias <= 0:
            return 0
        limite = (
            datetime.now() - timedelta(days=dias)
        ).isoformat(timespec="seconds")
        with closing(self._conectar()) as conn:
            with conn:
                cursor = conn.execute(
                    "DELETE FROM cache_dados WHERE atualizado_em < ?",
                    (limite,),
                )
                return int(cursor.rowcount or 0)

    def estatisticas(self) -> dict[str, int]:
        """Retorna quantidade de chaves e registros armazenados."""
        with closing(self._conectar()) as conn:
            linha = conn.execute(
                """
                SELECT COUNT(*), COALESCE(SUM(quantidade_registros), 0)
                FROM cache_dados
                """
            ).fetchone()
        return {"chaves": int(linha[0]), "registros": int(linha[1])}
