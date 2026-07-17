"""Labor-Tycoon — Einstiegspunkt.

Start:  python main.py
Selbsttest (ohne GUI):  python main.py --selftest
"""

import sys


def main() -> None:
    if "--selftest" in sys.argv:
        from labor_tycoon.selftest import run
        run()
        return
    from labor_tycoon.ui.app import starte_app
    starte_app()


if __name__ == "__main__":
    main()
