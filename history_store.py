# -*- coding: utf-8 -*-
"""SQLite audit history and duplicate protection."""
from __future__ import annotations

import hashlib
import json
import os
import sqlite3
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Iterable, List, Mapping, Optional


CONFIG_DIR = Path(os.environ.get("APPDATA", str(Path.home()))) / "RRT_AUTOMACAO_FINAL_OFICIAL"
HISTORY_PATH = CONFIG_DIR / "history.sqlite3"


def _now() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def fingerprint(payload: Mapping[str, Any]) -> str:
    encoded = json.dumps(payload, ensure_ascii=False, sort_keys=True, separators=(",", ":"), default=str)
    return hashlib.sha256(encoded.encode("utf-8")).hexdigest()


def _connect() -> sqlite3.Connection:
    CONFIG_DIR.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(HISTORY_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS operations (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            tipo_operacao TEXT NOT NULL,
            formulario_id TEXT,
            origem TEXT,
            numero_rrt TEXT,
            modalidade TEXT,
            fluxo TEXT,
            fingerprint TEXT NOT NULL,
            status TEXT NOT NULL,
            inicio TEXT NOT NULL,
            fim TEXT,
            resultado_json TEXT,
            erro TEXT,
            checked_at TEXT,
            artifacts_json TEXT
        )
        """
    )
    conn.execute("CREATE INDEX IF NOT EXISTS idx_operations_fingerprint ON operations(fingerprint)")
    conn.commit()
    return conn


def find_blocking(operation_fingerprint: str) -> Optional[Dict[str, Any]]:
    with _connect() as conn:
        row = conn.execute(
            """
            SELECT * FROM operations
            WHERE fingerprint = ?
              AND (
                status = 'completed'
                OR (status IN ('running', 'uncertain') AND checked_at IS NULL)
              )
            ORDER BY id DESC LIMIT 1
            """,
            (operation_fingerprint,),
        ).fetchone()
    return dict(row) if row else None


def start_operation(
    *,
    tipo_operacao: str,
    operation_fingerprint: str,
    formulario_id: str = "",
    origem: str = "",
    numero_rrt: str = "",
    modalidade: str = "",
    fluxo: str = "",
) -> int:
    with _connect() as conn:
        cur = conn.execute(
            """
            INSERT INTO operations (
                tipo_operacao, formulario_id, origem, numero_rrt, modalidade,
                fluxo, fingerprint, status, inicio
            ) VALUES (?, ?, ?, ?, ?, ?, ?, 'running', ?)
            """,
            (tipo_operacao, formulario_id, origem, numero_rrt, modalidade, fluxo, operation_fingerprint, _now()),
        )
        conn.commit()
        return int(cur.lastrowid)


def finish_operation(
    operation_id: int,
    *,
    status: str,
    numero_rrt: str = "",
    resultado_json: str = "",
    erro: str = "",
    artifacts: Mapping[str, Any] | None = None,
) -> None:
    with _connect() as conn:
        conn.execute(
            """
            UPDATE operations
               SET status = ?, fim = ?, numero_rrt = CASE WHEN ? <> '' THEN ? ELSE numero_rrt END,
                   resultado_json = ?, erro = ?, artifacts_json = ?
             WHERE id = ?
            """,
            (
                status,
                _now(),
                numero_rrt,
                numero_rrt,
                resultado_json,
                erro,
                json.dumps(dict(artifacts or {}), ensure_ascii=False),
                operation_id,
            ),
        )
        conn.commit()


def update_result_json(operation_ids: Iterable[int], result_path: str) -> None:
    ids = [int(value) for value in operation_ids]
    if not ids:
        return
    with _connect() as conn:
        conn.executemany("UPDATE operations SET resultado_json = ? WHERE id = ?", [(result_path, value) for value in ids])
        conn.commit()


def list_operations(limit: int = 300) -> List[Dict[str, Any]]:
    with _connect() as conn:
        rows = conn.execute("SELECT * FROM operations ORDER BY id DESC LIMIT ?", (int(limit),)).fetchall()
    return [dict(row) for row in rows]


def mark_checked(operation_id: int) -> None:
    with _connect() as conn:
        conn.execute("UPDATE operations SET checked_at = ? WHERE id = ?", (_now(), int(operation_id)))
        conn.commit()

