#!/usr/bin/env python3
"""
Teams Verifica Downloader  v3
Scarica automaticamente gli elaborati degli studenti da Teams Assignments (SharePoint).

Struttura attesa in SharePoint:
  .../Student Work/Submitted files/
      ├── Mario Rossi/
      │   └── <Nome verifica>/
      │       └── elaborato.docx
      ├── Giulia Bianchi/
      │   └── <Nome verifica>/
      │       └── elaborato.pdf
      └── …

L'utente inserisce:
  - URL della cartella "Submitted files" (copiato da Teams/SharePoint)
  - Nome esatto della sottocartella verifica  (es. "Verifica 15_04_2026")
  - Cartella locale di destinazione
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os, sys, shutil, time, json, threading, zipfile, tempfile
import urllib.parse, subprocess, queue
from pathlib import Path

CONFIG_FILE = Path.home() / ".teams_downloader_config.json"

# ─────────────────────────────────────────────────────────────────────────────
# Utilità URL
# ─────────────────────────────────────────────────────────────────────────────

def _extract_folder_path(url: str):
    """Estrae il percorso server-relative dalla query string dell'URL SharePoint."""
    try:
        parsed = urllib.parse.urlparse(url)
        params = urllib.parse.parse_qs(parsed.query)
        if "id" in params:
            return urllib.parse.unquote(params["id"][0])
        if "RootFolder" in params:
            return urllib.parse.unquote(params["RootFolder"][0])
        path = urllib.parse.unquote(parsed.path)
        if "/Forms/" in path:
            return path.split("/Forms/")[0]
    except Exception:
        pass
    return None

def _ensure_playwright():
    try:
        import playwright  # noqa
        return True
    except ImportError:
        return False

# ─────────────────────────────────────────────────────────────────────────────
# Applicazione GUI
# ─────────────────────────────────────────────────────────────────────────────

class App:
    BG     = "#f0f4f8"
    ACCENT = "#0078d4"
    DANGER = "#c23838"
    FONT   = "Segoe UI"

    LOGIN_PATTERNS = (
        "login.microsoftonline", "login.live.com", "account.microsoft",
        "login.microsoft", "/oauth2/", "/common/oauth2", "microsoftonline.com/",
        "login?", "signin?", "/auth/",
    )

    def __init__(self):
        self.root = tk.Tk()
        self.root.title("Teams Verifica Downloader")
        self.root.geometry("720x640")
        self.root.resizable(False, False)
        self.root.configure(bg=self.BG)
        self.config    = self._load_config()
        self.running   = False
        self._login_q  = queue.Queue()
        self._build_ui()

    # ── Config ────────────────────────────────────────────────────────────────

    def _load_config(self):
        if CONFIG_FILE.exists():
            try:
                return json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
            except Exception:
                pass
        return {}

    def _save_config(self):
        try:
            CONFIG_FILE.write_text(
                json.dumps(self.config, indent=2, ensure_ascii=False), encoding="utf-8")
        except Exception:
            pass

    # ── UI ────────────────────────────────────────────────────────────────────

    def _build_ui(self):
        # Header
        hdr = tk.Frame(self.root, bg=self.ACCENT, height=64)
        hdr.pack(fill=tk.X)
        hdr.pack_propagate(False)
        tk.Label(hdr, text="📥  Teams Verifica Downloader",
                 font=(self.FONT, 13, "bold"), fg="white", bg=self.ACCENT
                 ).place(x=16, y=8)
        tk.Label(hdr, text="Scarica gli elaborati degli studenti da Teams Assignments / SharePoint",
                 font=(self.FONT, 9), fg="#b3d9ff", bg=self.ACCENT
                 ).place(x=18, y=38)

        body = tk.Frame(self.root, bg=self.BG, padx=18, pady=12)
        body.pack(fill=tk.BOTH, expand=True)
        body.columnconfigure(0, weight=1)

        row = 0

        # ── URL Submitted files ───────────────────────────────────────────────
        tk.Label(body, text="URL cartella 'Submitted files' (da Teams / SharePoint):",
                 bg=self.BG, font=(self.FONT, 9, "bold")).grid(
                     row=row, column=0, sticky="w"); row += 1

        self.url_var = tk.StringVar(value=self.config.get("url", ""))
        tk.Entry(body, textvariable=self.url_var, font=(self.FONT, 9), width=82
                 ).grid(row=row, column=0, sticky="ew", pady=(2, 0)); row += 1

        tip_url = ("💡  Come ottenere l'URL: apri Teams → compito → scheda 'Lavoro studenti' → "
                   "clicca i tre puntini → 'Apri in SharePoint'\n"
                   "    Oppure: in SharePoint, entra nella cartella 'Submitted files' e copia l'URL dalla barra.")
        tk.Label(body, text=tip_url, font=(self.FONT, 8), fg="#555", bg=self.BG,
                 justify=tk.LEFT, wraplength=680).grid(
                     row=row, column=0, sticky="w", pady=(3, 10)); row += 1

        # ── Nome verifica ─────────────────────────────────────────────────────
        tk.Label(body, text="Nome cartella verifica (sottocartella dentro ogni studente):",
                 bg=self.BG, font=(self.FONT, 9, "bold")).grid(
                     row=row, column=0, sticky="w"); row += 1

        self.verif_var = tk.StringVar(value=self.config.get("verif", ""))
        tk.Entry(body, textvariable=self.verif_var, font=(self.FONT, 9), width=60
                 ).grid(row=row, column=0, sticky="w", pady=(2, 0)); row += 1

        tip_verif = ("💡  Esempio: \"Verifica 15_04_2026\"  —  deve corrispondere esattamente al nome "
                     "della cartella che vedi dentro ogni studente.\n"
                     "    Lascia vuoto per scaricare tutti i file direttamente dalla cartella dello studente.")
        tk.Label(body, text=tip_verif, font=(self.FONT, 8), fg="#555", bg=self.BG,
                 justify=tk.LEFT, wraplength=680).grid(
                     row=row, column=0, sticky="w", pady=(3, 10)); row += 1

        # ── Destinazione ──────────────────────────────────────────────────────
        tk.Label(body, text="Cartella di destinazione (locale):",
                 bg=self.BG, font=(self.FONT, 9, "bold")).grid(
                     row=row, column=0, sticky="w"); row += 1

        dest_row = tk.Frame(body, bg=self.BG)
        dest_row.grid(row=row, column=0, sticky="ew", pady=(2, 10))
        dest_row.columnconfigure(0, weight=1); row += 1

        self.dest_var = tk.StringVar(value=self.config.get("dest", ""))
        tk.Entry(dest_row, textvariable=self.dest_var, font=(self.FONT, 9)
                 ).grid(row=0, column=0, sticky="ew")
        tk.Button(dest_row, text=" 📁 Sfoglia ", command=self._browse_dest,
                  font=(self.FONT, 9), relief=tk.FLAT, bg="#dde5ee", cursor="hand2"
                  ).grid(row=0, column=1, padx=(6, 0))

        # ── Opzioni ───────────────────────────────────────────────────────────
        opt = tk.LabelFrame(body, text=" Opzioni ", bg=self.BG,
                             font=(self.FONT, 9, "bold"), padx=10, pady=6)
        opt.grid(row=row, column=0, sticky="ew", pady=(0, 8)); row += 1

        self.use_profile_var = tk.BooleanVar(value=self.config.get("use_profile", True))
        tk.Checkbutton(opt,
                       text="Usa il profilo Chrome esistente  (consigliato – sei già loggato a Office 365)",
                       variable=self.use_profile_var, bg=self.BG,
                       font=(self.FONT, 9)).pack(anchor="w")

        self.prefix_student_var = tk.BooleanVar(value=self.config.get("prefix_student", True))
        tk.Checkbutton(opt,
                       text="Rinomina i file aggiungendo il nome dello studente come prefisso  "
                            "(es. 'Mario Rossi - elaborato.docx')",
                       variable=self.prefix_student_var, bg=self.BG,
                       font=(self.FONT, 9)).pack(anchor="w")

        self.open_after_var = tk.BooleanVar(value=self.config.get("open_after", True))
        tk.Checkbutton(opt,
                       text="Apri la cartella di destinazione al termine del download",
                       variable=self.open_after_var, bg=self.BG,
                       font=(self.FONT, 9)).pack(anchor="w")

        # ── Avviso Chrome ─────────────────────────────────────────────────────
        warn = tk.Frame(body, bg="#fff8e1", relief=tk.FLAT, bd=1)
        warn.grid(row=row, column=0, sticky="ew", pady=(0, 8)); row += 1
        tk.Label(warn,
                 text="⚠  Chiudi tutte le finestre di Chrome prima di cliccare Scarica "
                      "(necessario per usare il tuo profilo già autenticato).",
                 font=(self.FONT, 8), fg="#7a5c00", bg="#fff8e1",
                 wraplength=680, justify=tk.LEFT, padx=8, pady=5).pack(anchor="w")

        # ── Pulsante ──────────────────────────────────────────────────────────
        self.btn = tk.Button(body, text="⬇   SCARICA VERIFICHE",
                             command=self._toggle,
                             font=(self.FONT, 11, "bold"),
                             bg=self.ACCENT, fg="white",
                             activebackground="#005fa3", activeforeground="white",
                             relief=tk.FLAT, padx=24, pady=9, cursor="hand2")
        self.btn.grid(row=row, column=0, pady=(0, 8)); row += 1

        # ── Progress / status ─────────────────────────────────────────────────
        self.status_lbl = tk.Label(body, text="", font=(self.FONT, 9),
                                    bg=self.BG, fg="#444")
        self.status_lbl.grid(row=row, column=0, sticky="w"); row += 1
        self.progress_var = tk.DoubleVar()
        ttk.Progressbar(body, variable=self.progress_var, maximum=100
                        ).grid(row=row, column=0, sticky="ew", pady=(2, 6)); row += 1

        # ── Log ───────────────────────────────────────────────────────────────
        tk.Label(body, text="Log:", font=(self.FONT, 9, "bold"),
                 bg=self.BG).grid(row=row, column=0, sticky="w"); row += 1
        log_frame = tk.Frame(body)
        log_frame.grid(row=row, column=0, sticky="nsew")
        body.rowconfigure(row, weight=1)
        self.log_box = tk.Text(log_frame, height=6, font=("Consolas", 8),
                               bg="#1e1e1e", fg="#d4d4d4", state=tk.DISABLED, relief=tk.FLAT)
        sb = tk.Scrollbar(log_frame, command=self.log_box.yview)
        self.log_box.configure(yscrollcommand=sb.set)
        self.log_box.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

    # ── Helpers UI ────────────────────────────────────────────────────────────

    def _browse_dest(self):
        p = filedialog.askdirectory(title="Seleziona cartella di destinazione")
        if p:
            self.dest_var.set(p.replace("/", "\\"))

    def _log(self, msg: str):
        def _do():
            self.log_box.configure(state=tk.NORMAL)
            self.log_box.insert(tk.END, f"  {msg}\n")
            self.log_box.see(tk.END)
            self.log_box.configure(state=tk.DISABLED)
        self.root.after(0, _do)

    def _status(self, msg: str):
        self.root.after(0, lambda: self.status_lbl.configure(text=msg))

    def _progress(self, val: float):
        self.root.after(0, lambda: self.progress_var.set(val))

    # ── Login helpers ─────────────────────────────────────────────────────────

    def _is_login_page(self, url: str) -> bool:
        u = url.lower()
        return any(p in u for p in self.LOGIN_PATTERNS)

    def _prompt_login_dialog(self):
        messagebox.showinfo(
            "Login richiesto",
            "Teams / SharePoint richiede il login.\n\n"
            "1️⃣  Completa il login nella finestra Chrome che si è aperta\n"
            "2️⃣  Attendi che la pagina della cartella si carichi\n"
            "3️⃣  Poi clicca OK qui per avviare il download"
        )
        self._login_q.put("ok")

    def _wait_for_login(self, page, timeout_sec: int = 300) -> bool:
        if not self._is_login_page(page.url):
            return False
        self._log("🔐 Login richiesto — attendo…")
        self._status("⏳ Completa il login in Chrome, poi clicca OK")
        while not self._login_q.empty():
            self._login_q.get_nowait()
        self.root.after(0, self._prompt_login_dialog)
        try:
            self._login_q.get(timeout=timeout_sec)
        except queue.Empty:
            self._log("⚠  Timeout login.")
            return True
        self._log("✅ Login confermato")
        try:
            page.wait_for_load_state("networkidle", timeout=20_000)
        except Exception:
            pass
        page.wait_for_timeout(2_000)
        return True

    # ── Orchestrazione ────────────────────────────────────────────────────────

    def _toggle(self):
        if self.running:
            self.running = False
            self.btn.configure(text="⬇   SCARICA VERIFICHE", bg=self.ACCENT)
            return

        url   = self.url_var.get().strip()
        verif = self.verif_var.get().strip()
        dest  = self.dest_var.get().strip()

        if not url:
            messagebox.showerror("URL mancante",
                                 "Incolla l'URL della cartella 'Submitted files'.")
            return
        if not dest:
            messagebox.showerror("Destinazione mancante",
                                 "Scegli la cartella dove salvare i file.")
            return

        self.config.update({
            "url":            url,
            "verif":          verif,
            "dest":           dest,
            "use_profile":    self.use_profile_var.get(),
            "prefix_student": self.prefix_student_var.get(),
            "open_after":     self.open_after_var.get(),
        })
        self._save_config()

        self.running = True
        self.btn.configure(text="⏹   INTERROMPI", bg=self.DANGER)
        self._progress(0)
        self.log_box.configure(state=tk.NORMAL)
        self.log_box.delete("1.0", tk.END)
        self.log_box.configure(state=tk.DISABLED)
        self._log("═" * 55)
        self._log(f"▶ Avvio  |  {time.strftime('%H:%M:%S')}")
        self._log(f"  URL:    {url[:70]}{'…' if len(url)>70 else ''}")
        self._log(f"  Verif:  {verif or '(tutti i file diretti)' }")
        self._log(f"  Dest:   {dest}")
        self._log("═" * 55)

        threading.Thread(
            target=self._worker, args=(url, verif, dest), daemon=True).start()

    def _worker(self, url, verif, dest):
        try:
            self._run(url, verif, dest)
        except Exception as exc:
            self._log(f"❌ Errore inatteso: {exc}")
            self.root.after(0, lambda: messagebox.showerror("Errore", str(exc)))
        finally:
            self.running = False
            self.root.after(0, lambda: self.btn.configure(
                text="⬇   SCARICA VERIFICHE", bg=self.ACCENT))

    # ── Core ──────────────────────────────────────────────────────────────────

    def _run(self, url: str, verif: str, dest: str):
        # Installa Playwright se mancante
        if not _ensure_playwright():
            self._log("⚙  Installazione Playwright…")
            subprocess.run([sys.executable, "-m", "pip", "install", "playwright", "--quiet"],
                           check=True)
            subprocess.run([sys.executable, "-m", "playwright", "install", "chromium", "--quiet"],
                           check=True)
            self._log("✅ Playwright installato")

        from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout

        temp_dir = tempfile.mkdtemp(prefix="teams_dl_")
        try:
            chrome_profile = (
                Path.home() / "AppData" / "Local" / "Google" / "Chrome" / "User Data"
            )
            use_profile = self.use_profile_var.get() and chrome_profile.exists()

            with sync_playwright() as p:
                if use_profile:
                    self._log("🌐 Apertura Chrome con il tuo profilo…")
                    try:
                        ctx = p.chromium.launch_persistent_context(
                            user_data_dir=str(chrome_profile),
                            channel="chrome",
                            headless=False,
                            accept_downloads=True,
                            downloads_path=temp_dir,
                            args=["--start-maximized"],
                            ignore_default_args=["--enable-automation"],
                        )
                        page = ctx.pages[0] if ctx.pages else ctx.new_page()
                        self._log("✅ Profilo Chrome caricato")
                    except Exception as e:
                        self._log(f"⚠  Chrome non disponibile ({e}) — uso Chromium")
                        browser = p.chromium.launch(headless=False, downloads_path=temp_dir)
                        ctx = browser.new_context(accept_downloads=True)
                        page = ctx.new_page()
                else:
                    self._log("🌐 Apertura Chromium…")
                    browser = p.chromium.launch(headless=False, downloads_path=temp_dir)
                    ctx = browser.new_context(accept_downloads=True)
                    page = ctx.new_page()

                # Naviga all'URL fornito
                self._log("↪  Navigazione in corso…")
                try:
                    page.goto(url, wait_until="domcontentloaded", timeout=30_000)
                except PWTimeout:
                    self._log("⚠  Timeout caricamento, continuo…")
                page.wait_for_timeout(3_000)

                # Gestione login
                login_done = self._wait_for_login(page)
                if login_done:
                    if self._is_login_page(page.url):
                        self._log("❌ Login non completato.")
                        self.root.after(0, lambda: messagebox.showerror(
                            "Login non completato",
                            "Riprova: completa il login in Chrome e poi clicca OK."))
                        ctx.close()
                        return
                    # Dopo OAuth, Microsoft redirige → torna alla cartella
                    self._log("↪  Rinavigo alla cartella dopo il login…")
                    try:
                        page.goto(url, wait_until="domcontentloaded", timeout=30_000)
                    except PWTimeout:
                        self._log("⚠  Timeout, continuo…")
                    page.wait_for_timeout(3_000)
                    self._wait_for_login(page)

                current_url = page.url
                self._log(f"📂 URL attuale: {current_url[:90]}…")

                # Estrai percorso base (Submitted files)
                base_path = _extract_folder_path(current_url)
                if not base_path:
                    self._log("❌ Impossibile estrarre il percorso dall'URL.")
                    ctx.close()
                    return

                self._log(f"📁 Percorso base: {base_path}")

                parsed = urllib.parse.urlparse(current_url)
                origin = f"{parsed.scheme}://{parsed.netloc}"

                # Download per studente
                ok_students = self._download_students(
                    page, origin, base_path, verif, dest,
                    prefix=self.prefix_student_var.get()
                )

                ctx.close()

        finally:
            shutil.rmtree(temp_dir, ignore_errors=True)

        # Conta file scaricati
        files_dl = [f for f in os.listdir(dest)
                    if os.path.isfile(os.path.join(dest, f))] if os.path.exists(dest) else []

        self._log("═" * 55)
        if files_dl:
            if self.open_after_var.get():
                os.startfile(dest)
            self._log(f"✅ Completato!  {len(files_dl)} file in: {dest}")
            self._status(f"✅ {len(files_dl)} file salvati")
            self.root.after(0, lambda: messagebox.showinfo(
                "Download completato",
                f"✅ Scaricati {len(files_dl)} elaborati da {ok_students} studenti!\n\n"
                f"Cartella:\n{dest}"))
        else:
            self._log("❌ Nessun file scaricato.")
            self._status("❌ Nessun file scaricato — controlla il log")
            self.root.after(0, lambda: messagebox.showerror(
                "Nessun file scaricato",
                "Il download non ha prodotto file.\n\n"
                "Controlla il log per i dettagli."))

    # ── Utilità ricerca file ──────────────────────────────────────────────────

    def _sp_items(self, page, origin: str, folder_path: str) -> dict:
        """
        Chiama la SharePoint REST API per ottenere il contenuto di folder_path.
        Restituisce {'files': [...], 'folders': [...], 'not_found': bool}.
        not_found=True indica che la cartella non esiste (HTTP 404).
        Se l'API restituisce lista vuota o fallisce, restituisce file/folders vuoti.
        """
        enc = urllib.parse.quote(folder_path, safe="/")
        api_url = (f"{origin}/_api/web/GetFolderByServerRelativeUrl"
                   f"('{enc}')/Items"
                   f"?$select=FileLeafRef,ServerRelativeUrl,FSObjType&$orderby=FileLeafRef")
        result = page.evaluate("""
            async (url) => {
                try {
                    const r = await fetch(url, {
                        headers: {'Accept': 'application/json;odata=verbose'},
                        credentials: 'same-origin'
                    });
                    const t = await r.text();
                    return {status: r.status, text: t};
                } catch(e) { return {error: e.message}; }
            }
        """, api_url)
        out = {"files": [], "folders": [], "not_found": False}
        if not result:
            return out
        status = result.get("status", 0)
        if status == 404:
            out["not_found"] = True
            return out
        if status == 200:
            try:
                data  = json.loads(result["text"])
                items = data.get("d", {}).get("results", [])
                for x in items:
                    entry = {"name": x["FileLeafRef"], "rel": x["ServerRelativeUrl"]}
                    if x.get("FSObjType") == 0:
                        out["files"].append(entry)
                    else:
                        out["folders"].append(entry)
            except Exception:
                pass
        return out

    def _collect_files(self, page, origin: str, folder_path: str,
                       library_url: str, depth: int = 0) -> list:
        """
        Raccoglie ricorsivamente tutti i file presenti in folder_path e nelle
        sue sottocartelle (qualunque profondità, max 6 livelli).
        Prova prima la REST API; se restituisce vuoto, usa la navigazione browser.
        Restituisce lista di dict: {name, url}  (url = URL di download diretto).
        """
        MAX_DEPTH = 6
        if depth > MAX_DEPTH:
            return []

        indent = "  " * (depth + 2)
        found_files   = []
        found_folders = []

        # ── Tenta REST API (Items) ────────────────────────────────────────────
        sp = self._sp_items(page, origin, folder_path)

        # Cartella inesistente (404): studente non ha consegnato
        if sp["not_found"]:
            if depth == 0:
                self._log(f"{indent}⚠  Cartella non trovata — probabilmente non ha consegnato")
            return []

        if sp["files"] or sp["folders"]:
            found_files   = sp["files"]
            found_folders = sp["folders"]
            if depth == 0:
                self._log(f"{indent}📋 API Items: {len(found_files)} file, "
                          f"{len(found_folders)} cartelle")
        else:
            # ── Fallback: naviga nel browser e usa heroField ──────────────────
            nav_url = f"{library_url}?id={urllib.parse.quote(folder_path)}"
            try:
                page.goto(nav_url, wait_until="domcontentloaded", timeout=25_000)
                page.wait_for_timeout(2_500)
            except Exception as e:
                self._log(f"{indent}⚠  Navigazione fallita: {e}")
                return []

            # Controlla se SharePoint mostra una pagina d'errore (404 / "Spiacenti")
            is_error_page = page.evaluate("""
                () => {
                    const b = (document.body.innerText || '').toLowerCase();
                    return b.includes('spiacenti') ||
                           b.includes('something went wrong') ||
                           b.includes('page not found') ||
                           b.includes('pagina non trovata') ||
                           b.includes("we couldn't find");
                }
            """)
            if is_error_page:
                if depth == 0:
                    self._log(f"{indent}⚠  Pagina d'errore — cartella non trovata"
                              f" (studente non ha consegnato?)")
                return []

            items = page.evaluate("""
                () => {
                    const files = [], folders = [];
                    const seen  = new Set();
                    document.querySelectorAll(
                        'span[data-id="heroField"], div[data-id="heroField"]'
                    ).forEach(el => {
                        const n = el.textContent?.trim();
                        if (!n || seen.has(n)) return;
                        seen.add(n);
                        // I file hanno sempre un'estensione (punto nel nome)
                        if (/\\.\\w{1,6}$/.test(n)) files.push(n);
                        else                         folders.push(n);
                    });
                    return {files, folders};
                }
            """)
            for fname in items.get("files", []):
                found_files.append({
                    "name": fname,
                    "rel":  f"{folder_path}/{fname}",   # percorso calcolato
                    "direct": True,
                })
            for fname in items.get("folders", []):
                found_folders.append({
                    "name": fname,
                    "rel":  f"{folder_path}/{fname}",
                })
            if depth == 0:
                self._log(f"{indent}🌐 DOM: {len(found_files)} file, "
                          f"{len(found_folders)} cartelle")

        # ── File trovati a questo livello ─────────────────────────────────────
        result = []
        for f in found_files:
            dl_url = f"{origin}{urllib.parse.quote(f['rel'], safe='/')}"
            result.append({"name": f["name"], "url": dl_url})

        # ── Ricorsione nelle sottocartelle ────────────────────────────────────
        for sub in found_folders:
            self._log(f"{indent}📂 Entro in: {sub['name']}")
            deeper = self._collect_files(
                page, origin, sub["rel"], library_url, depth + 1)
            result.extend(deeper)

        return result

    def _api_list(self, page, endpoint: str) -> list | None:
        """
        Chiama un endpoint SharePoint REST e restituisce la lista results,
        oppure None in caso di errore.
        """
        result = page.evaluate("""
            async (url) => {
                try {
                    const r = await fetch(url, {
                        headers: {'Accept': 'application/json;odata=verbose'}
                    });
                    const text = await r.text();
                    if (!r.ok)
                        return {error: r.status + ' ' + r.statusText, body: text.substring(0,400)};
                    let d;
                    try { d = JSON.parse(text); } catch(e) {
                        return {error: 'JSON non valido', body: text.substring(0,300)};
                    }
                    if (!d.d || !d.d.results)
                        return {error: 'Struttura inattesa', body: JSON.stringify(d).substring(0,300)};
                    return {ok: true, results: d.d.results};
                } catch(e) { return {error: e.message}; }
            }
        """, endpoint)

        if result and result.get("ok"):
            return result["results"]

        err  = (result or {}).get("error", "?")
        body = (result or {}).get("body",  "")
        self._log(f"    ⚠  API: {err}")
        if body:
            self._log(f"    ⚠  Risposta: {body[:200]}")
        return None

    def _download_students(self, page, origin: str, base_path: str,
                           verif: str, dest: str, prefix: bool) -> int:
        """
        1. Estrae i nomi studenti dal DOM (heroField) – già sulla pagina.
        2. Per ogni studente naviga nella sua cartella (e nella sottocartella
           verifica se specificata) usando l'URL ?id= di SharePoint.
        3. Prova prima la REST API per i file; se vuota, usa heroField dal DOM.
        4. Costruisce l'URL di download diretto e salva in dest.
        """
        # ── 1. Estrai nomi studenti dalla pagina (heroField) ─────────────────────
        self._log("👥 Recupero nomi studenti dalla pagina (heroField)…")
        page.wait_for_timeout(2_000)

        student_names = page.evaluate("""
            () => {
                const names = [];
                const seen  = new Set();
                document.querySelectorAll(
                    'span[data-id="heroField"], div[data-id="heroField"]'
                ).forEach(el => {
                    const n = el.textContent?.trim();
                    if (n && n.length > 1 && !seen.has(n)) {
                        seen.add(n);
                        names.push(n);
                    }
                });
                return names;
            }
        """)

        if not student_names:
            self._log("❌ Nessun nome trovato nel DOM. "
                      "Assicurati di essere nella cartella 'Submitted files'.")
            return 0

        self._log(f"👥 Trovati {len(student_names)} studenti: {student_names[:4]}…")
        os.makedirs(dest, exist_ok=True)

        # ── 2. Costruisci URL base per la navigazione SharePoint ──────────────
        # Pattern originale:  /sites/XXX/Student Work/Forms/AllItems.aspx?id={path}
        parts = base_path.split("/")
        try:
            sw_idx = next(
                i for i, p in enumerate(parts)
                if p.lower().replace(" ", "_") in ("student_work", "student work")
            )
            library_rel = "/".join(parts[:sw_idx + 1])
        except StopIteration:
            library_rel = "/".join(parts[:-2])   # fallback

        library_url = (f"{origin}"
                       f"{urllib.parse.quote(library_rel, safe='/')}"
                       f"/Forms/AllItems.aspx")

        ok_students = 0
        total = len(student_names)

        for idx, student_name in enumerate(student_names):
            if not self.running:
                self._log("⏹  Interrotto")
                break

            self._log(f"\n[{idx+1}/{total}] 👤 {student_name}")
            self._status(f"[{idx+1}/{total}] {student_name}")

            # Percorso cartella target  (con o senza sottocartella verifica)
            if verif:
                target_path = f"{base_path}/{student_name}/{verif}"
            else:
                target_path = f"{base_path}/{student_name}"

            # ── 3. Raccolta ricorsiva di tutti i file (API + browser) ──────────
            all_files = self._collect_files(
                page, origin, target_path, library_url, depth=0)

            if not all_files:
                self._log(f"    ⚠  Nessun file trovato (neanche nelle sottocartelle)")
                self._progress((idx + 1) / total * 100)
                continue

            self._log(f"    📦 {len(all_files)} file totali da scaricare")

            for f in all_files:
                fname      = f["name"]
                dl_url     = f["url"]
                dest_fname = f"{student_name} - {fname}" if prefix else fname
                dest_file  = os.path.join(dest, dest_fname)
                self._log(f"    ⬇  {fname}")
                try:
                    with page.expect_download(timeout=90_000) as dl_info:
                        page.evaluate("""
                            (args) => {
                                const a = document.createElement('a');
                                a.href = args.url; a.download = args.name;
                                document.body.appendChild(a);
                                a.click();
                                document.body.removeChild(a);
                            }
                        """, {"url": dl_url, "name": fname})
                    dl_info.value.save_as(dest_file)
                    self._log("    ✅ Salvato")
                    ok_students += 1
                except Exception as e:
                    self._log(f"    ❌ {e}")

            self._progress((idx + 1) / total * 100)

        return ok_students

    # ── Run ───────────────────────────────────────────────────────────────────

    def run(self):
        self.root.mainloop()


# ─────────────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    app = App()
    app.run()
