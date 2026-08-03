"""
main.py – Exact Online XML Converter (memoriaalboekingen).
Windows desktop applicatie gebouwd met Python + tkinter.
"""
import os
import subprocess
import sys
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

from converter import read_file, normalize_columns, convert_to_xml
from validator import validate


def _native_open_file(title: str, initialdir: str = None) -> str:
    """Open een native bestandskiezer. Gebruikt kdialog op Linux, anders tkinter."""
    if sys.platform != 'win32' and _has_kdialog():
        cmd = ['kdialog', '--title', title, '--getopenfilename',
               initialdir or os.path.expanduser('~'),
               '*.xlsx *.xls *.csv']
        result = subprocess.run(cmd, capture_output=True, text=True)
        return result.stdout.strip() if result.returncode == 0 else ''
    return filedialog.askopenfilename(
        title=title,
        initialdir=initialdir or os.path.expanduser('~'),
        filetypes=[
            ("Excel/CSV bestanden", "*.xlsx *.xls *.csv"),
            ("Excel bestanden", "*.xlsx *.xls"),
            ("CSV bestanden", "*.csv"),
            ("Alle bestanden", "*.*"),
        ]
    )


def _native_save_file(title: str, initialfile: str = 'GLTransactions.xml') -> str:
    """Open een native bestand-opslaan-kiezer. Gebruikt kdialog op Linux, anders tkinter."""
    if sys.platform != 'win32' and _has_kdialog():
        cmd = ['kdialog', '--title', title, '--getsavefilename',
               os.path.expanduser('~') + '/' + initialfile, '*.xml']
        result = subprocess.run(cmd, capture_output=True, text=True)
        path = result.stdout.strip()
        if path and result.returncode == 0:
            if not path.endswith('.xml'):
                path += '.xml'
            return path
        return ''
    return filedialog.asksaveasfilename(
        title=title,
        defaultextension='.xml',
        filetypes=[("XML bestanden", "*.xml"), ("Alle bestanden", "*.*")],
        initialfile=initialfile
    )


def _native_open_directory(title: str) -> str:
    """Open een native map-kiezer. Gebruikt kdialog op Linux, anders tkinter."""
    if sys.platform != 'win32' and _has_kdialog():
        cmd = ['kdialog', '--title', title, '--getexistingdirectory',
               os.path.expanduser('~')]
        result = subprocess.run(cmd, capture_output=True, text=True)
        return result.stdout.strip() if result.returncode == 0 else ''
    return filedialog.askdirectory(title=title, initialdir=os.path.expanduser('~'))


def _has_kdialog() -> bool:
    """Controleer of kdialog beschikbaar is."""
    return subprocess.run(['which', 'kdialog'], capture_output=True).returncode == 0


class ExactXMLConverter:
    """Hoofdvenster van de Exact Online XML Converter applicatie."""

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Exact Online XML Converter – Memoriaalboekingen")
        self.root.geometry("740x680")
        self.root.minsize(640, 560)
        self.df = None
        self._has_errors = True
        self._build_ui()

    # ──────────────────────────────── UI opbouw ─────────────────────────────

    def _build_ui(self):
        """Bouw het volledige UI-scherm op."""
        self._build_header()
        ttk.Separator(self.root, orient='horizontal').pack(fill=tk.X)
        self._build_file_section()
        self._build_settings_section()
        self._build_result_section()
        self._build_button_bar()

    def _build_header(self):
        frame = ttk.Frame(self.root, padding=(15, 10, 15, 8))
        frame.pack(fill=tk.X)
        ttk.Label(
            frame, text="Exact Online XML Converter",
            font=('Segoe UI', 13, 'bold')
        ).pack(anchor=tk.W)
        ttk.Label(
            frame,
            text="Converteer Excel/CSV naar GLTransactions XML voor Exact Online import",
            font=('Segoe UI', 9), foreground='#666'
        ).pack(anchor=tk.W)

    def _build_file_section(self):
        frame = ttk.LabelFrame(self.root, text="1. Selecteer bronbestand", padding=10)
        frame.pack(fill=tk.X, padx=15, pady=(10, 5))

        self.file_var = tk.StringVar(value="Geen bestand geselecteerd")
        ttk.Label(
            frame, textvariable=self.file_var,
            foreground='#444', wraplength=580, anchor=tk.W
        ).pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(frame, text="Bladeren…", command=self._select_file).pack(side=tk.RIGHT)
        ttk.Button(frame, text="📁 Map…", command=self._select_directory).pack(side=tk.RIGHT, padx=(0, 5))

    def _build_settings_section(self):
        frame = ttk.LabelFrame(self.root, text="2. Boekingsinstellingen", padding=10)
        frame.pack(fill=tk.X, padx=15, pady=(0, 5))

        frame.columnconfigure(1, weight=0)
        frame.columnconfigure(3, weight=0)
        frame.columnconfigure(5, weight=1)

        # Rij 0: Dagboek, Boekingnr., Valuta
        ttk.Label(frame, text="Dagboek:").grid(row=0, column=0, sticky=tk.E, padx=(0, 4), pady=2)
        self.journal_var = tk.StringVar(value='80')
        ttk.Entry(frame, textvariable=self.journal_var, width=8).grid(row=0, column=1, sticky=tk.W, padx=(0, 16))

        ttk.Label(frame, text="Boekingnr.:").grid(row=0, column=2, sticky=tk.E, padx=(0, 4))
        self.entry_var = tk.StringVar()
        ttk.Entry(frame, textvariable=self.entry_var, width=10).grid(row=0, column=3, sticky=tk.W, padx=(0, 16))

        ttk.Label(frame, text="Valuta:").grid(row=0, column=4, sticky=tk.E, padx=(0, 4))
        self.currency_var = tk.StringVar(value='EUR')
        ttk.Entry(frame, textvariable=self.currency_var, width=6).grid(row=0, column=5, sticky=tk.W)

        # Rij 1: Datum, Boekjaar, Periode
        ttk.Label(frame, text="Datum:").grid(row=1, column=0, sticky=tk.E, padx=(0, 4), pady=2)
        date_frame = ttk.Frame(frame)
        date_frame.grid(row=1, column=1, sticky=tk.W, padx=(0, 16))
        self.date_var = tk.StringVar()
        ttk.Entry(date_frame, textvariable=self.date_var, width=12).pack(side=tk.LEFT)
        ttk.Label(date_frame, text=" dd-mm-jjjj", foreground='#888',
                  font=('Segoe UI', 8)).pack(side=tk.LEFT)

        ttk.Label(frame, text="Boekjaar:").grid(row=1, column=2, sticky=tk.E, padx=(0, 4))
        import datetime
        self.finyear_var = tk.StringVar(value=str(datetime.date.today().year))
        ttk.Entry(frame, textvariable=self.finyear_var, width=6).grid(row=1, column=3, sticky=tk.W, padx=(0, 16))

        ttk.Label(frame, text="Periode:").grid(row=1, column=4, sticky=tk.E, padx=(0, 4))
        self.finperiod_var = tk.StringVar()
        ttk.Entry(frame, textvariable=self.finperiod_var, width=6).grid(row=1, column=5, sticky=tk.W)

        # Rij 2: Koptekst, Afrondingsrekening
        ttk.Label(frame, text="Koptekst:").grid(row=2, column=0, sticky=tk.E, padx=(0, 4), pady=2)
        self.header_desc_var = tk.StringVar()
        ttk.Entry(frame, textvariable=self.header_desc_var).grid(
            row=2, column=1, columnspan=3, sticky=tk.EW, padx=(0, 16)
        )

        ttk.Label(frame, text="Afr.rekening:").grid(row=2, column=4, sticky=tk.E, padx=(0, 4))
        self.rounding_var = tk.StringVar(value='4015')
        ttk.Entry(frame, textvariable=self.rounding_var, width=10).grid(row=2, column=5, sticky=tk.W)

    def _build_result_section(self):
        frame = ttk.LabelFrame(self.root, text="3. Validatieresultaten", padding=10)
        frame.pack(fill=tk.BOTH, expand=True, padx=15, pady=5)

        self.result_text = scrolledtext.ScrolledText(
            frame, height=14,
            font=('Consolas', 9),
            state=tk.DISABLED,
            bg='#fafafa',
            relief=tk.FLAT,
            borderwidth=1
        )
        self.result_text.pack(fill=tk.BOTH, expand=True)

        # Tekst-tags voor kleuren
        self.result_text.tag_config('ok', foreground='#2e7d32')
        self.result_text.tag_config('error', foreground='#c62828')
        self.result_text.tag_config('warning', foreground='#e65100')
        self.result_text.tag_config('info', foreground='#555')
        self.result_text.tag_config('header', foreground='#1565c0', font=('Consolas', 9, 'bold'))

    def _build_button_bar(self):
        frame = ttk.Frame(self.root, padding=(15, 5, 15, 10))
        frame.pack(fill=tk.X)

        self.status_var = tk.StringVar(value="Selecteer een Excel- of CSV-bestand om te beginnen.")
        ttk.Label(frame, textvariable=self.status_var, foreground='#666').pack(side=tk.LEFT)

        self.gen_btn = ttk.Button(
            frame, text="💾 Genereer XML",
            command=self._generate_xml, state=tk.DISABLED
        )
        self.gen_btn.pack(side=tk.RIGHT, padx=(5, 0))

        self.val_btn = ttk.Button(
            frame, text="✔ Valideer",
            command=self._validate, state=tk.DISABLED
        )
        self.val_btn.pack(side=tk.RIGHT)

    # ──────────────────────────────── Acties ────────────────────────────────

    def _select_directory(self):
        """Laat gebruiker een map kiezen en verwerk alle Excel/CSV-bestanden daarin."""
        folder = _native_open_directory(title="Selecteer map met bronbestanden")
        if not folder:
            return

        # Zoek alle Excel/CSV bestanden in de map
        extensions = ('.xlsx', '.xls', '.csv')
        files = sorted([
            os.path.join(folder, f) for f in os.listdir(folder)
            if f.lower().endswith(extensions)
        ])

        if not files:
            messagebox.showwarning("Geen bestanden", f"Geen Excel- of CSV-bestanden gevonden in:\n{folder}")
            return

        self._log_clear()
        rounding = self.rounding_var.get().strip()
        output_dir = os.path.join(folder, 'xml_output')
        os.makedirs(output_dir, exist_ok=True)

        ok_count = 0
        fail_count = 0

        self._log(f"Map: {folder}\n", 'header')
        self._log(f"Bestanden gevonden: {len(files)}\n", 'info')
        self._log(f"XML-uitvoer naar: {output_dir}\n\n", 'info')
        self.root.update()

        overrides = dict(
            rounding_account=rounding,
            journal=self.journal_var.get().strip(),
            entry=self.entry_var.get().strip(),
            header_date=self.date_var.get().strip(),
            finyear=self.finyear_var.get().strip(),
            finperiod=self.finperiod_var.get().strip(),
        )
        xml_overrides = dict(
            rounding_account=rounding,
            header_description=self.header_desc_var.get().strip(),
            header_date=self.date_var.get().strip(),
            currency=self.currency_var.get().strip() or 'EUR',
            entry_nr=self.entry_var.get().strip(),
            journal=self.journal_var.get().strip(),
            finyear=self.finyear_var.get().strip(),
            finperiod=self.finperiod_var.get().strip(),
        )

        for filepath in files:
            fname = os.path.basename(filepath)
            self._log(f"── {fname}\n", 'header')
            try:
                df = normalize_columns(read_file(filepath))
                errors, warnings = validate(df, **overrides)

                for w in warnings:
                    self._log(f"   ⚠ {w}\n", 'warning')

                if errors:
                    for e in errors:
                        self._log(f"   ✗ {e}\n", 'error')
                    fail_count += 1
                else:
                    xml_name = os.path.splitext(fname)[0] + '.xml'
                    xml_path = os.path.join(output_dir, xml_name)
                    xml_content = convert_to_xml(df, **xml_overrides)
                    with open(xml_path, 'w', encoding='utf-8') as f:
                        f.write(xml_content)
                    self._log(f"   ✓ Opgeslagen: {xml_name}\n", 'ok')
                    ok_count += 1
            except Exception as exc:
                self._log(f"   ✗ Fout: {exc}\n", 'error')
                fail_count += 1
            self.root.update()

        self._log(f"\nKlaar: {ok_count} geslaagd, {fail_count} mislukt.\n", 'ok' if fail_count == 0 else 'warning')
        self.status_var.set(f"Batch klaar: {ok_count}/{len(files)} bestanden geconverteerd → {output_dir}")

        if ok_count > 0:
            messagebox.showinfo(
                "Batch voltooid",
                f"{ok_count} van {len(files)} bestanden geconverteerd.\n\nXML-bestanden staan in:\n{output_dir}"
            )

    def _select_file(self):
        """Laat gebruiker een Excel- of CSV-bestand kiezen en lees het in."""
        path = _native_open_file(
            title="Selecteer bronbestand",
            initialdir=os.path.expanduser('~')
        )
        if not path:
            return

        self.file_var.set(path)
        self._log_clear()
        self.df = None
        self._has_errors = True
        self.val_btn.config(state=tk.DISABLED)
        self.gen_btn.config(state=tk.DISABLED)

        try:
            df_raw = read_file(path)
            self.df = normalize_columns(df_raw)
            entries = self.df['entry'].nunique() if 'entry' in self.df.columns else '?'
            self._log(f"Bestand:  {os.path.basename(path)}\n", 'header')
            self._log(f"Regels:   {len(self.df)}\n", 'info')
            self._log(f"Entries:  {entries}\n", 'info')
            self._log(f"Kolommen: {', '.join(self.df.columns.tolist())}\n", 'info')

            # Toon hint over velden die ontbreken en via instellingen ingevuld moeten worden
            required_override = ['journal', 'entry', 'headerdate']
            missing_cols = [c for c in required_override if c not in self.df.columns]
            if missing_cols:
                self._log(f"\n\u2139  Kolom(men) niet in bestand: {', '.join(missing_cols)}\n", 'warning')
                self._log("   Vul deze in bij 'Boekingsinstellingen' hierboven.\n", 'info')

            self.val_btn.config(state=tk.NORMAL)
            self.status_var.set("Bestand ingelezen. Klik '\u2714 Valideer' om te controleren.")
        except Exception as exc:
            self._log(f"\n✗ Fout bij inlezen bestand:\n  {exc}\n", 'error')
            self.status_var.set("Fout bij inlezen. Controleer het bestand.")

    def _validate(self):
        """Valideer de ingelezen data en toon resultaten."""
        if self.df is None:
            return

        errors, warnings = validate(
            self.df,
            rounding_account=self.rounding_var.get().strip(),
            journal=self.journal_var.get().strip(),
            entry=self.entry_var.get().strip(),
            header_date=self.date_var.get().strip(),
            finyear=self.finyear_var.get().strip(),
            finperiod=self.finperiod_var.get().strip(),
        )
        self._log_clear()

        entries = self.df['entry'].nunique() if 'entry' in self.df.columns else '?'
        self._log(f"Bestand bevat {entries} boeking(en) met {len(self.df)} regel(s).\n\n", 'info')

        if not errors and not warnings:
            self._log("✓ Validatie geslaagd – geen fouten gevonden.\n", 'ok')

        if errors:
            self._log(f"FOUTEN ({len(errors)}):\n", 'error')
            for err in errors:
                self._log(f"  ✗ {err}\n", 'error')

        if warnings:
            self._log(f"\nWAARSCHUWINGEN ({len(warnings)}):\n", 'warning')
            for warn in warnings:
                self._log(f"  ⚠ {warn}\n", 'warning')

        if errors:
            self._has_errors = True
            self.gen_btn.config(state=tk.DISABLED)
            self.status_var.set(f"{len(errors)} fout(en) gevonden. Corrigeer het bronbestand.")
        else:
            self._has_errors = False
            self.gen_btn.config(state=tk.NORMAL)
            msg = "Validatie geslaagd"
            if warnings:
                msg += f" met {len(warnings)} waarschuwing(en)"
            self.status_var.set(f"{msg}. Klik '💾 Genereer XML' om het bestand aan te maken.")

    def _generate_xml(self):
        """Genereer de XML en laat de gebruiker een opslaglocatie kiezen."""
        if self.df is None or self._has_errors:
            return

        save_path = _native_save_file(title="XML opslaan als", initialfile="GLTransactions.xml")
        if not save_path:
            return

        try:
            xml_content = convert_to_xml(
                self.df,
                rounding_account=self.rounding_var.get().strip(),
                header_description=self.header_desc_var.get().strip(),
                header_date=self.date_var.get().strip(),
                currency=self.currency_var.get().strip() or 'EUR',
                entry_nr=self.entry_var.get().strip(),
                journal=self.journal_var.get().strip(),
                finyear=self.finyear_var.get().strip(),
                finperiod=self.finperiod_var.get().strip(),
            )
            with open(save_path, 'w', encoding='utf-8') as f:
                f.write(xml_content)
            self._log(f"\n✓ XML opgeslagen: {save_path}\n", 'ok')
            self.status_var.set("XML succesvol gegenereerd.")
            messagebox.showinfo(
                "Klaar",
                f"XML-bestand succesvol aangemaakt:\n\n{save_path}\n\n"
                "Importeer dit bestand via Exact Online:\n"
                "Financieel → Import/Export (XML) → Transacties → Import"
            )
        except Exception as exc:
            self._log(f"\n✗ Fout bij genereren XML:\n  {exc}\n", 'error')
            messagebox.showerror("Fout bij genereren", str(exc))

    # ──────────────────────────────── Helpers ────────────────────────────────

    def _log(self, msg: str, tag: str = 'info'):
        """Voeg een regel toe aan het resultaatvenster."""
        self.result_text.config(state=tk.NORMAL)
        self.result_text.insert(tk.END, msg, tag)
        self.result_text.see(tk.END)
        self.result_text.config(state=tk.DISABLED)

    def _log_clear(self):
        """Wis het resultaatvenster."""
        self.result_text.config(state=tk.NORMAL)
        self.result_text.delete(1.0, tk.END)
        self.result_text.config(state=tk.DISABLED)


def main():
    """Startpunt van de applicatie."""
    root = tk.Tk()
    try:
        # Windows: gebruik het ingebouwde Windows-thema
        ttk.Style().theme_use('vista')
    except tk.TclError:
        pass
    ExactXMLConverter(root)
    root.mainloop()


if __name__ == '__main__':
    main()
