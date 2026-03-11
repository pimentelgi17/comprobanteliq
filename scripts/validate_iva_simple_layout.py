from __future__ import annotations

import argparse
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from iva_simple_txt import compare_exact, generate_from_csv_path


def main() -> int:
    parser = argparse.ArgumentParser(description="Valida TXT IVA Simple vs golden master")
    parser.add_argument("--csv", required=True, help="Ruta al CSV fuente")
    parser.add_argument("--cbte", required=True, help="Ruta al TXT CBTE esperado")
    parser.add_argument("--alicuotas", required=True, help="Ruta al TXT ALICUOTAS esperado")
    args = parser.parse_args()

    cbte_lines, alic_lines = generate_from_csv_path(Path(args.csv))
    cbte_actual = "\n".join(cbte_lines).strip()
    alic_actual = "\n".join(alic_lines).strip()

    cbte_expected = Path(args.cbte).read_text(encoding="utf-8").strip()
    alic_expected = Path(args.alicuotas).read_text(encoding="utf-8").strip()

    ok_cbte, msg_cbte = compare_exact(cbte_expected, cbte_actual)
    ok_alic, msg_alic = compare_exact(alic_expected, alic_actual)

    print(f"CBTE: {'OK' if ok_cbte else 'FAIL'} - {msg_cbte}")
    print(f"ALICUOTAS: {'OK' if ok_alic else 'FAIL'} - {msg_alic}")

    return 0 if (ok_cbte and ok_alic) else 1


if __name__ == "__main__":
    sys.exit(main())
