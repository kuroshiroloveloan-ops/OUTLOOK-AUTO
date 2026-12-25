from __future__ import annotations

import sys

if "--com-worker" in sys.argv:
    from outlook_assistant.connectors.classic_com import run_com_worker_cli

    raise SystemExit(run_com_worker_cli())

from outlook_assistant.desktop_shell import main

if __name__ == "__main__":
    raise SystemExit(main())
