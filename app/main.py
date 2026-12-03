from __future__ import annotations

import sys
from pathlib import Path


if __package__ in {None, ""}:
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
    from app.ui.main_window import run_app
else:
    from .ui.main_window import run_app


def main() -> None:
    if "--workspace" in sys.argv:
        from app.ui.main_window import CostosABCApp
        index=sys.argv.index("--workspace")
        app=CostosABCApp(Path(sys.argv[index+1]))
        if '--usuario' in sys.argv:
            name=sys.argv[sys.argv.index('--usuario')+1]
            app.nombre_registrado=name
            company=sys.argv[sys.argv.index('--empresa')+1] if '--empresa' in sys.argv else ''
            app.title(f'Sistema ABC · {company} · Bienvenido, {name}')
        from app.ui.nexobot_panel import install
        install(app)
        app.mainloop()
    else:
        from app.ui.nexobot_app import run
        run()


if __name__ == "__main__":
    main()

