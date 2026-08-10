import argparse
import ctypes
import os
import threading
import time
from pathlib import Path

from docx import Document


def import_macro_dependencies():
    try:
        import pyautogui  # type: ignore
        import pyperclip  # type: ignore
        return pyautogui, pyperclip
    except Exception as exc:
        raise RuntimeError(
            "Modo macro requer pacotes extras. Instale com: pip install pyautogui pyperclip"
        ) from exc


def import_macro_hotkey_dependencies():
    try:
        import keyboard as keyboard_lib  # type: ignore
        return keyboard_lib
    except Exception as exc:
        raise RuntimeError(
            "Este modo requer o pacote keyboard. Instale com: pip install keyboard"
        ) from exc


class _WinPoint(ctypes.Structure):
    _fields_ = [("x", ctypes.c_long), ("y", ctypes.c_long)]


def enable_windows_dpi_awareness() -> None:
    if os.name != "nt":
        return

    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
        return
    except Exception:
        pass

    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass


def read_all_word_tables(docx_path: Path) -> list[list[list[str]]]:
    doc = Document(str(docx_path))
    if not doc.tables:
        raise ValueError("Nenhuma tabela encontrada no arquivo Word.")

    tables: list[list[list[str]]] = []
    for table in doc.tables:
        rows: list[list[str]] = []
        for row in table.rows:
            values = [cell.text.strip().replace("\n", " ") for cell in row.cells]
            rows.append(values)
        tables.append(rows)

    return tables


def read_word_table(docx_path: Path, table_index: int = 0, skip_header: bool = True) -> list[list[str]]:
    tables = read_all_word_tables(docx_path)

    if table_index < 0 or table_index >= len(tables):
        raise IndexError(
            f"table_index invalido: {table_index}. O arquivo possui {len(tables)} tabela(s)."
        )

    rows = tables[table_index]

    if skip_header and rows:
        rows = rows[1:]

    return rows


def print_word_tables_report(
    tables: list[list[list[str]]],
    selected_table_index: int,
    skip_header: bool,
    selected_values: list[str],
    preview_limit: int,
) -> None:
    print("=== TABELAS ENCONTRADAS NO WORD ===")
    print(f"Total de tabelas: {len(tables)}")
    for idx, table_rows in enumerate(tables):
        row_count = len(table_rows)
        col_count = max((len(row) for row in table_rows), default=0)
        print(f"- Tabela {idx}: {row_count} linha(s), {col_count} coluna(s)")

    print("=== TABELA SELECIONADA ===")
    print(f"table_index usado: {selected_table_index}")
    print(f"cabecalho removido: {'sim' if skip_header else 'nao'}")
    print(f"total de campos extraidos: {len(selected_values)}")

    if preview_limit == 0:
        values_to_print = selected_values
    else:
        values_to_print = selected_values[:preview_limit]

    print("=== LISTA DE TEXTOS EXTRAIDOS ===")
    for i, value in enumerate(values_to_print, start=1):
        print(f"{i}. {value}")

    if preview_limit > 0 and len(selected_values) > preview_limit:
        remaining = len(selected_values) - preview_limit
        print(f"... ({remaining} item(ns) nao exibido(s); use --word-preview-limit 0 para listar tudo)")


def flatten_rows(rows: list[list[str]]) -> list[str]:
    data: list[str] = []
    for row in rows:
        for cell in row:
            data.append(cell if cell else "")
    return data


def copy_with_retry(pyperclip, content: str, timeout_seconds: float = 1.2) -> bool:
    """Copia para o clipboard e aguarda o sistema refletir o novo valor."""
    deadline = time.time() + timeout_seconds
    last_error: Exception | None = None

    while time.time() < deadline:
        try:
            pyperclip.copy(content)
            time.sleep(0.04)
            if pyperclip.paste() == content:
                return True
        except Exception as exc:  # pragma: no cover - depende do backend do sistema
            last_error = exc
        time.sleep(0.03)

    if last_error:
        print(f"Aviso: falha ao confirmar clipboard: {last_error}")
        return False

    print("Aviso: timeout ao confirmar clipboard; tentando colar assim mesmo.")
    return False


def press_hotkey(pyautogui, hotkey: str) -> None:
    keys = [part.strip().lower() for part in hotkey.split("+") if part.strip()]
    if not keys:
        return
    if len(keys) == 1:
        pyautogui.press(keys[0])
        return
    pyautogui.hotkey(*keys)


def parse_hotkey_sequence(sequence: str) -> list[str]:
    return [item.strip().lower() for item in sequence.split(",") if item.strip()]


def run_macro_focused_fill(values: list[str], hotkey: str, auto_next: bool, next_hotkey: str) -> None:
    enable_windows_dpi_awareness()
    pyautogui, pyperclip = import_macro_dependencies()
    keyboard_lib = import_macro_hotkey_dependencies()

    state = {
        "index": 0,
        "filled": 0,
        "processing": False,
        "stop": False,
    }
    lock = threading.Lock()
    next_hotkeys = parse_hotkey_sequence(next_hotkey)

    def paste_next_value() -> None:
        with lock:
            if state["processing"] or state["stop"]:
                return
            if state["index"] >= len(values):
                state["stop"] = True
                return
            state["processing"] = True
            current_index = state["index"]
            state["index"] += 1

        try:
            content = values[current_index]
            copy_with_retry(pyperclip, content)
            pyautogui.hotkey("ctrl", "a")
            time.sleep(0.03)
            pyautogui.press("delete")
            time.sleep(0.02)
            pyautogui.hotkey("ctrl", "v")
            if auto_next:
                for hk in next_hotkeys:
                    time.sleep(0.03)
                    press_hotkey(pyautogui, hk)

            with lock:
                state["filled"] += 1
                print(f"Colado {state['filled']}/{len(values)}")

                if state["index"] >= len(values):
                    state["stop"] = True
        except Exception as exc:
            with lock:
                print(f"Falha ao colar item {current_index + 1}: {exc}")
                if state["index"] >= len(values):
                    state["stop"] = True
        finally:
            with lock:
                state["processing"] = False

    def stop_fill() -> None:
        with lock:
            state["stop"] = True

    print("=== MODO MACRO COM FOCO MANUAL (SEM SELENIUM) ===")
    print("1) Abra a tela que deseja preencher.")
    print("2) Clique no primeiro campo necessario.")
    print(f"3) Pressione {hotkey} para selecionar tudo, apagar e colar o proximo texto.")
    if auto_next:
        print(f"4) O foco avanca automaticamente com: {', '.join(next_hotkeys) if next_hotkeys else 'nenhum atalho configurado'}.")
        print("5) Pressione ESC para encerrar.")
    else:
        print("4) Clique no proximo campo e repita.")
        print("5) Pressione ESC para encerrar.")

    paste_hook = keyboard_lib.add_hotkey(hotkey, paste_next_value, suppress=True, trigger_on_release=True)
    esc_hook = keyboard_lib.add_hotkey("esc", stop_fill, suppress=True, trigger_on_release=True)
    try:
        try:
            while True:
                time.sleep(0.15)
                with lock:
                    if state["stop"]:
                        break
        except KeyboardInterrupt:
            with lock:
                state["stop"] = True
            print("Interrompido pelo teclado (Ctrl+C). Encerrando de forma segura...")
    finally:
        keyboard_lib.remove_hotkey(paste_hook)
        keyboard_lib.remove_hotkey(esc_hook)

    print("=== RESUMO MODO MACRO COM FOCO MANUAL ===")
    print(f"Total de textos na lista: {len(values)}")
    print(f"Total colado: {state['filled']}")
    if state["index"] < len(values):
        print(f"Restaram {len(values) - state['index']} texto(s) sem colar.")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Ler tabela de Word e colar textos em campos usando macro de teclado (sem Selenium)."
    )
    parser.add_argument("--docx", required=True, help="Caminho do arquivo .docx com a tabela")
    parser.add_argument("--table-index", type=int, default=0, help="Indice da tabela no Word")
    parser.add_argument(
        "--word-preview-limit",
        type=int,
        default=0,
        help="Quantidade de itens para listar da tabela selecionada (0 = listar todos)",
    )
    parser.add_argument(
        "--keep-header",
        action="store_true",
        help="Nao remove a primeira linha da tabela (cabecalho)",
    )
    parser.add_argument(
        "--macro-hotkey",
        default="ctrl+insert",
        help="Atalho para colar o proximo texto no campo ja focado",
    )
    parser.add_argument(
        "--no-auto-next",
        action="store_true",
        help="Nao envia Tab apos cada colagem",
    )
    parser.add_argument(
        "--next-hotkey",
        default="tab",
        help="Atalho(s) para avancar para o proximo campo apos colar (separe varios por virgula)",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    docx_path = Path(args.docx)

    if not docx_path.exists():
        raise FileNotFoundError(f"Arquivo nao encontrado: {docx_path}")

    rows = read_word_table(
        docx_path=docx_path,
        table_index=args.table_index,
        skip_header=not args.keep_header,
    )
    values = flatten_rows(rows)
    all_tables = read_all_word_tables(docx_path)
    print_word_tables_report(
        tables=all_tables,
        selected_table_index=args.table_index,
        skip_header=not args.keep_header,
        selected_values=values,
        preview_limit=args.word_preview_limit,
    )

    if not values:
        raise RuntimeError("A tabela esta vazia apos o processamento.")

    run_macro_focused_fill(
        values=values,
        hotkey=args.macro_hotkey,
        auto_next=not args.no_auto_next,
        next_hotkey=args.next_hotkey,
    )


if __name__ == "__main__":
    main()
