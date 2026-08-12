# -*- coding: utf-8 -*-
"""
Replica A:AN da aba BD_Carteira (linha 3 em diante, incluindo o cabeçalho da linha 3)
para a aba Base_Esteira em OUTRA planilha, colando em A2.
- Sem conversão manual (sem "tratar apóstrofos"): lê valores já nativos (número/serial)
- Limpa A:AN do destino
- Logs de cada etapa (leitura, limpeza, escrita, ETA)
"""

import sys
import time
from datetime import datetime
from typing import List

import gspread
from google.oauth2.service_account import Credentials
from gspread.exceptions import APIError

# ====== CONFIG ======
CAMINHO_CRED = "credenciais.json"

ID_ORIGEM   = "1gDktQhF0WIjfAX76J2yxQqEeeBsSfMUPGs5svbf9xGM"
ABA_ORIGEM  = "BD_Carteira"

ID_DESTINO  = "1-ZguV_LFofJ2F-Emn0UQQx1UfVOcKpTXZb1VryVeds4"
ABA_DESTINO = "Base_Esteira"

COL_INICIO  = "A"
COL_FIM     = "AN"

CHUNK_ROWS  = 8000   # gravação: linhas por bloco
# leitura: linhas por bloco. Blocos grandes de proposito — no log de 12/08 os blocos
# que voltaram vazios levaram os mesmos ~600s dos cheios, ou seja o custo e por request
# (3 timeouts + retry), nao por payload. Menos requests = menos tempo total.
READ_CHUNK_ROWS = 10000

API_TIMEOUT = 180    # antes 60s: leitura da origem passava disso e estourava ReadTimeout
MAX_API_RETRIES = 6
BASE_SLEEP = 2.0
# =====================

def safe_call(fn, desc="chamada API"):
    """Retry com backoff linear em erros transientes 5xx / 429 da API Google."""
    for i in range(1, MAX_API_RETRIES + 1):
        try:
            return fn()
        except APIError as e:
            status = getattr(getattr(e, "response", None), "status_code", None)
            if status not in (429, 500, 502, 503, 504) or i == MAX_API_RETRIES:
                raise
            wait = BASE_SLEEP * i
            print(f"⚠️  {desc} falhou ({status}). Tentativa {i}/{MAX_API_RETRIES}. Aguardando {wait:.1f}s…")
            time.sleep(wait)
        except OSError as e:
            # erros de rede/conexao (requests herda de OSError) — transientes
            if i == MAX_API_RETRIES:
                raise
            wait = BASE_SLEEP * i
            print(f"⚠️  Erro de rede na {desc}: {e}. Tentativa {i}/{MAX_API_RETRIES}. Aguardando {wait:.1f}s…")
            time.sleep(wait)
    raise RuntimeError(f"Falhou após {MAX_API_RETRIES} tentativas: {desc}")

def auth():
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds = Credentials.from_service_account_file(CAMINHO_CRED, scopes=scopes)
    gc = gspread.authorize(creds)
    gc.set_timeout(API_TIMEOUT)  # falha em call travada; safe_call faz o backoff
    return gc

def a1_range(c1, r1, c2, r2):
    return f"{c1}{r1}:{c2}{r2}"

def normalize_width(rows: List[List], total_cols: int) -> List[List]:
    out = []
    for r in rows:
        r = list(r)
        if len(r) < total_cols:
            r += [""] * (total_cols - len(r))
        elif len(r) > total_cols:
            r = r[:total_cols]
        out.append(r)
    return out

def is_blank_row(r) -> bool:
    return all((c == "" or c is None) for c in r)

def get_native(ws, rng: str, desc: str) -> List[List]:
    """get() com valores nativos; fallback p/ gspread antigo sem parâmetros de renderização."""
    try:
        return safe_call(lambda: ws.get(
            rng,
            value_render_option="UNFORMATTED_VALUE",
            date_time_render_option="SERIAL_NUMBER",
        ), desc)
    except TypeError:
        print("ℹ️ gspread antigo → fallback sem parâmetros de renderização.")
        return safe_call(lambda: ws.get(rng), desc)

def read_rows_chunked(ws, first_row: int, last_row: int) -> List[List]:
    """Lê first_row..last_row em blocos de READ_CHUNK_ROWS.

    Payload menor por request evita o ReadTimeout na origem. Blocos vazios no meio
    viram padding; para após 2 blocos vazios seguidos (fim real dos dados).
    """
    out: List[List] = []
    pending_pad = 0
    empty_streak = 0
    row = first_row
    while row <= last_row:
        end = min(row + READ_CHUNK_ROWS - 1, last_row)
        rng = f"{COL_INICIO}{row}:{COL_FIM}{end}"
        t_b0 = time.time()
        vals = get_native(ws, rng, f"leitura {rng}")
        # celula em branco no fim do bloco volta como linha ([""]), nao como linha ausente:
        # sem cortar isso o bloco parece cheio e o guard de fim de dados nunca dispara
        while vals and is_blank_row(vals[-1]):
            vals.pop()
        expected = end - row + 1
        if vals:
            if pending_pad:
                out.extend([[] for _ in range(pending_pad)])
                pending_pad = 0
            out.extend(vals)
            pending_pad = expected - len(vals)  # rows vazias cortadas no fim do bloco
            empty_streak = 0
        else:
            pending_pad += expected
            empty_streak += 1
        print(f"   • Lido {rng}: {len(vals)} linhas | ⏱️ {time.time() - t_b0:.2f}s")
        if empty_streak >= 2:
            print("   • 2 blocos vazios seguidos → fim dos dados.")
            break
        row = end + 1
    return out

def set_status(ws, text):
    try:
        ws.update([[text]], "A1", raw=True)
    except Exception as e:
        print(f"⚠️ Falha ao escrever status em A1: {e}")

def main():
    t0 = time.time()
    print("🔐 Autenticando...")
    gc = auth()
    print(f"✅ Autenticado. gspread={gspread.__version__}\n")

    sh_src = gc.open_by_key(ID_ORIGEM)
    sh_dst = gc.open_by_key(ID_DESTINO)
    ws_src = sh_src.worksheet(ABA_ORIGEM)
    ws_dst = sh_dst.worksheet(ABA_DESTINO)

    print(f"📂 Origem: {ID_ORIGEM} › {ABA_ORIGEM}")
    print(f"📂 Destino: {ID_DESTINO} › {ABA_DESTINO}")

    # Sinal imediato de vida no destino
    set_status(ws_dst, "⏱️ Em execução...")

    # -------- LEITURA --------
    t_read0 = time.time()
    print("📥 Lendo cabeçalho (A3:AN3) como valores nativos…")
    header_rows = get_native(ws_src, f"{COL_INICIO}3:{COL_FIM}3", "leitura cabeçalho")
    header = header_rows[0] if header_rows else []
    total_cols = len(header) if header else 0

    last_row = ws_src.row_count
    print(f"📥 Lendo dados (A4:AN{last_row}) em blocos de {READ_CHUNK_ROWS} linhas…")
    data = read_rows_chunked(ws_src, 4, last_row) if last_row >= 4 else []

    # Remove linhas 100% vazias ao final
    while data and all((c == "" or c is None) for c in data[-1]):
        data.pop()

    if header:
        total_cols = len(header)
        data = normalize_width(data, total_cols)

    t_read1 = time.time()
    print(f"🔎 Linhas lidas: {len(data)} (sem contar cabeçalho) | Colunas: {total_cols} | ⏱️ leitura: {t_read1 - t_read0:.2f}s")

    if not header and not data:
        print("⚠️ Nada para copiar. Limpando destino e finalizando com timestamp.")
        safe_call(lambda: ws_dst.batch_clear([f"{COL_INICIO}:{COL_FIM}"]), "batch_clear destino")
        set_status(ws_dst, datetime.now().strftime("Atualizado em: %d/%m/%Y %H:%M:%S"))
        print(f"🟢 Concluído (sem dados). ⏱️ total: {time.time() - t0:.2f}s")
        return

    # -------- LIMPEZA DESTINO --------
    t_clear0 = time.time()
    print("🧹 Limpando destino (A:AN)…")
    try:
        safe_call(lambda: ws_dst.batch_clear([f"{COL_INICIO}:{COL_FIM}"]), "batch_clear destino")
    except APIError as e:
        print(f"⚠️ batch_clear falhou: {e}. Tentando clear() geral…")
        safe_call(lambda: ws_dst.clear(), "clear destino")
    t_clear1 = time.time()
    print(f"✅ Limpeza concluída. ⏱️ {t_clear1 - t_clear0:.2f}s")

    # -------- ESCRITA --------
    if header:
        print("✍️ Gravando cabeçalho em A2…")
        safe_call(lambda: ws_dst.update([header], a1_range(COL_INICIO, 2, COL_FIM, 2), raw=True),
                  "gravar cabeçalho")

    if data:
        total_rows = len(data)
        print(f"🚚 Gravando {total_rows} linhas em blocos de {CHUNK_ROWS}…")
        start = 0
        row_cursor = 3
        est_start = time.time()
        while start < total_rows:
            chunk = data[start:start + CHUNK_ROWS]
            end_row = row_cursor + len(chunk) - 1
            t_b0 = time.time()
            safe_call(lambda: ws_dst.update(chunk, a1_range(COL_INICIO, row_cursor, COL_FIM, end_row), raw=True),
                      f"gravar linhas {row_cursor}-{end_row}")
            t_b1 = time.time()
            print(f"   • Gravado {row_cursor}-{end_row} ({len(chunk)} linhas) | ⏱️ {t_b1 - t_b0:.2f}s")

            start += CHUNK_ROWS
            row_cursor = end_row + 1

            done = min(start, total_rows)
            elapsed = time.time() - est_start
            rate = done/elapsed if elapsed > 0 else 0
            remaining = (total_rows - done)/rate if rate > 0 else 0
            print(f"     Progresso: {done}/{total_rows} | Velocidade: {rate:.1f} l/s | ETA ~ {remaining:.1f}s")

    # -------- TIMESTAMP --------
    set_status(ws_dst, datetime.now().strftime("Atualizado em: %d/%m/%Y %H:%M:%S"))
    print(f"\n🟢 Concluído. ⏱️ total: {time.time() - t0:.2f}s")

if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        import traceback
        print("❌ ERRO FATAL:")
        traceback.print_exc()
        sys.exit(1)
