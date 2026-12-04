"""Selección de carpeta y publicación de archivos generados desde Reportes."""
from pathlib import Path
from tempfile import TemporaryDirectory
from tkinter import filedialog, messagebox


def publish_reports(staging, destination):
    published = []
    try:
        for source in sorted(staging.iterdir()):
            target = destination / source.name
            version = 1
            while target.exists():
                version += 1
                target = destination / f'{source.stem} ({version}){source.suffix}'
            source.rename(target)
            published.append((source, target))
    except OSError:
        for source, target in reversed(published):
            target.rename(source)
        raise
    return [target for _, target in published]


class ReportOutputMixin:
    def report_context(self):
        if self.nexi_selection:
            return 'nexi', self.nexi_selection['id']
        return 'maestros', tuple((self.analisis or {}).get('meses', ()))

    def selected_report_paths(self):
        return self.exported_reports.get(self.report_context(), set())

    def can_export_costs(self):
        if self.calculo_ejecutado and not (self.cambios_pendientes or self.nexi_dirty):
            return True
        messagebox.showwarning('Reportes', 'Ejecuta los cálculos del periodo con las entradas actualizadas.',
                               parent=self)
        return False

    def generate_output(self, title, writer):
        initial = self.last_export_folder if self.last_export_folder.is_dir() else Path.home()
        path = filedialog.askdirectory(parent=self, title=f'Elegir carpeta · {title}', initialdir=str(initial),
                                       mustexist=True)
        if not path:
            return
        destination = Path(path)
        try:
            with TemporaryDirectory(prefix='.abc_', dir=destination) as temp:
                staging = Path(temp)
                note = writer(staging)
                paths = publish_reports(staging, destination)
                if not paths:
                    raise ValueError('No se generaron archivos en esta operación.')
        except Exception as exc:
            messagebox.showerror(title, str(exc), parent=self)
            return
        self.last_export_folder = destination
        self.report_folder_text.set(f'Última carpeta de exportación · {destination}')
        self.exported_reports.setdefault(self.report_context(), set()).update(paths)
        self.refresh_outputs()
        messagebox.showinfo(title, '\n\n'.join(filter(None, (note, '\n'.join(map(str, paths))))), parent=self)

    def render_report_files(self, internal_dir):
        paths = set(internal_dir.glob('*')) | self.selected_report_paths()
        self.populate_tree('salidas', [
            {'archivo': path.name, 'ruta': str(path), 'tipo': 'Carpeta' if path.is_dir() else path.suffix}
            for path in sorted(paths) if path.exists()
        ])
