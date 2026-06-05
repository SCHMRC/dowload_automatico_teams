#!/usr/bin/env python3
"""
Teams Verifica Downloader v5
Scarica automaticamente gli elaborati degli studenti da Teams Assignments (SharePoint).

Struttura attesa in SharePoint:
.../Student Work/Submitted files/
├── Mario Rossi/
│   └── <Nome verifica>/
│       └── elaborato.docx
└── …
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os, sys, shutil, time, json, threading, tempfile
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
        self.config  = self._load_config()
        self.running = False
        self._login_q = queue.Queue()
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
                json.dumps(self.config, indent=2, ensure_ascii=False),
                encoding="utf-8")
        except Exception:
            pass

    # ── UI ────────────────────────────────────────────────────────────────────
    def _build_ui(self):
        hdr = tk.Frame(self.root, bg=self.ACCENT, height=64)
        hdr.pack(fill=tk.X)
        hdr.pack_propagate(False)
        tk.Label(hdr, text="📥 Teams Verifica Downloader",
                 font=(self.FONT, 13, "bold"), fg="white", bg=self.ACCENT
                 ).place(x=16, y=8)
        tk.Label(hdr,
                 text="Scarica gli elaborati degli studenti da Teams Assignments / SharePoint",
                 font=(self.FONT, 9), fg="#b3d9ff", bg=self.ACCENT
                 ).place(x=18, y=38)

        body = tk.Frame(self.root, bg=self.BG, padx=18, pady=12)
        body.pack(fill=tk.BOTH, expand=True)
        body.columnconfigure(0, weight=1)
        row = 0

        tk.Label(body, text="URL cartella 'Submitted files' (da Teams / SharePoint):",
                 bg=self.BG, font=(self.FONT, 9, "bold")).grid(
                 row=row, column=0, sticky="w"); row += 1
        self.url_var = tk.StringVar(value=self.config.get("url", ""))
        tk.Entry(body, textvariable=self.url_var, font=(self.FONT, 9), width=82
                 ).grid(row=row, column=0, sticky="ew", pady=(2, 0)); row += 1
        tip_url = ("💡 Apri Teams → compito → 'Lavoro studenti' → ··· → 'Apri in SharePoint'\n"
                   "   Entra nella cartella 'Submitted files' e copia l'URL dalla barra del browser.")
        tk.Label(body, text=tip_url, font=(self.FONT, 8), fg="#555", bg=self.BG,
                 justify=tk.LEFT, wraplength=680).grid(
                 row=row, column=0, sticky="w", pady=(3, 10)); row += 1

        tk.Label(body, text="Nome cartella verifica (sottocartella dentro ogni studente):",
                 bg=self.BG, font=(self.FONT, 9, "bold")).grid(
                 row=row, column=0, sticky="w"); row += 1
        self.verif_var = tk.StringVar(value=self.config.get("verif", ""))
        tk.Entry(body, textvariable=self.verif_var, font=(self.FONT, 9), width=60
                 ).grid(row=row, column=0, sticky="w", pady=(2, 0)); row += 1
        tip_verif = ("💡 Es: \"Verifica 15_04_2026\" — nome esatto della cartella dentro ogni studente.\n"
                     "   Lascia vuoto per scaricare tutti i file direttamente dalla cartella studente.")
        tk.Label(body, text=tip_verif, font=(self.FONT, 8), fg="#555", bg=self.BG,
                 justify=tk.LEFT, wraplength=680).grid(
                 row=row, column=0, sticky="w", pady=(3, 10)); row += 1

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

        opt = tk.LabelFrame(body, text=" Opzioni ", bg=self.BG,
                            font=(self.FONT, 9, "bold"), padx=10, pady=6)
        opt.grid(row=row, column=0, sticky="ew", pady=(0, 8)); row += 1

        self.use_profile_var = tk.BooleanVar(value=self.config.get("use_profile", True))
        tk.Checkbutton(opt,
                       text="Usa il profilo Chrome esistente (consigliato — sei già loggato a Office 365)",
                       variable=self.use_profile_var, bg=self.BG,
                       font=(self.FONT, 9)).pack(anchor="w")

        self.prefix_student_var = tk.BooleanVar(value=self.config.get("prefix_student", True))
        tk.Checkbutton(opt,
                       text="Rinomina i file aggiungendo il nome studente come prefisso",
                       variable=self.prefix_student_var, bg=self.BG,
                       font=(self.FONT, 9)).pack(anchor="w")

        self.open_after_var = tk.BooleanVar(value=self.config.get("open_after", True))
        tk.Checkbutton(opt,
                       text="Apri la cartella di destinazione al termine del download",
                       variable=self.open_after_var, bg=self.BG,
                       font=(self.FONT, 9)).pack(anchor="w")

        warn = tk.Frame(body, bg="#fff8e1", relief=tk.FLAT, bd=1)
        warn.grid(row=row, column=0, sticky="ew", pady=(0, 8)); row += 1
        tk.Label(warn,
                 text="⚠ Chiudi tutte le finestre di Chrome prima di cliccare Scarica.",
                 font=(self.FONT, 8), fg="#7a5c00", bg="#fff8e1",
                 wraplength=680, justify=tk.LEFT, padx=8, pady=5).pack(anchor="w")

        self.btn = tk.Button(body, text="⬇ SCARICA VERIFICHE",
                             command=self._toggle,
                             font=(self.FONT, 11, "bold"),
                             bg=self.ACCENT, fg="white",
                             activebackground="#005fa3", activeforeground="white",
                             relief=tk.FLAT, padx=24, pady=9, cursor="hand2")
        self.btn.grid(row=row, column=0, pady=(0, 8)); row += 1

        self.status_lbl = tk.Label(body, text="", font=(self.FONT, 9),
                                   bg=self.BG, fg="#444")
        self.status_lbl.grid(row=row, column=0, sticky="w"); row += 1
        self.progress_var = tk.DoubleVar()
        ttk.Progressbar(body, variable=self.progress_var, maximum=100
                        ).grid(row=row, column=0, sticky="ew", pady=(2, 6)); row += 1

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
            self._log("⚠ Timeout login.")
            return True
        self._log("✅ Login confermato")
        try:
            page.wait_for_load_state("networkidle", timeout=20_000)
        except Exception:
            pass
        page.wait_for_timeout(2_000)
        return True

    # ── Toggle avvio/stop ─────────────────────────────────────────────────────
    def _toggle(self):
        if self.running:
            self.running = False
            self.btn.configure(text="⬇ SCARICA VERIFICHE", bg=self.ACCENT)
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
            "url": url, "verif": verif, "dest": dest,
            "use_profile":    self.use_profile_var.get(),
            "prefix_student": self.prefix_student_var.get(),
            "open_after":     self.open_after_var.get(),
        })
        self._save_config()

        self.running = True
        self.btn.configure(text="⏹ INTERROMPI", bg=self.DANGER)
        self._progress(0)
        self.log_box.configure(state=tk.NORMAL)
        self.log_box.delete("1.0", tk.END)
        self.log_box.configure(state=tk.DISABLED)
        self._log("═" * 55)
        self._log(f"▶ Avvio  |  {time.strftime('%H:%M:%S')}")
        self._log(f"  URL:    {url[:70]}{'…' if len(url)>70 else ''}")
        self._log(f"  Verif:  {verif or '(tutti i file diretti)'}")
        self._log(f"  Dest:   {dest}")
        self._log("═" * 55)
        threading.Thread(target=self._worker, args=(url, verif, dest), daemon=True).start()

    def _worker(self, url, verif, dest):
        try:
            self._run(url, verif, dest)
        except Exception as exc:
            self._log(f"❌ Errore inatteso: {exc}")
            self.root.after(0, lambda: messagebox.showerror("Errore", str(exc)))
        finally:
            self.running = False
            self.root.after(0, lambda: self.btn.configure(
                text="⬇ SCARICA VERIFICHE", bg=self.ACCENT))

    # ── Core ──────────────────────────────────────────────────────────────────
    def _run(self, url: str, verif: str, dest: str):
        if not _ensure_playwright():
            self._log("⚙ Installazione Playwright…")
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
                        self._log(f"⚠ Chrome non disponibile ({e}) — uso Chromium")
                        browser = p.chromium.launch(headless=False, downloads_path=temp_dir)
                        ctx  = browser.new_context(accept_downloads=True)
                        page = ctx.new_page()
                else:
                    self._log("🌐 Apertura Chromium…")
                    browser = p.chromium.launch(headless=False, downloads_path=temp_dir)
                    ctx  = browser.new_context(accept_downloads=True)
                    page = ctx.new_page()

                self._log("↪ Navigazione in corso…")
                try:
                    page.goto(url, wait_until="networkidle", timeout=45_000)
                except PWTimeout:
                    self._log("⚠ Timeout caricamento, continuo…")
                page.wait_for_timeout(2_000)

                login_done = self._wait_for_login(page)
                if login_done:
                    if self._is_login_page(page.url):
                        self._log("❌ Login non completato.")
                        self.root.after(0, lambda: messagebox.showerror(
                            "Login non completato",
                            "Riprova: completa il login in Chrome e poi clicca OK."))
                        ctx.close()
                        return

                    self._log("↪ Rinavigo alla cartella dopo il login…")
                    try:
                        page.goto(url, wait_until="networkidle", timeout=45_000)
                    except PWTimeout:
                        self._log("⚠ Timeout, continuo…")
                    page.wait_for_timeout(2_000)
                    self._wait_for_login(page)

                self._log("⏳ Attendo URL definitivo SharePoint…")
                try:
                    page.wait_for_url(
                        lambda u: "/sites/" in u or "/personal/" in u,
                        timeout=15_000
                    )
                except Exception:
                    self._log("⚠ URL potrebbe non essere quello finale — procedo comunque")
                page.wait_for_timeout(1_500)

                current_url = page.url
                self._log(f"📂 URL attuale: {current_url[:90]}{'…' if len(current_url)>90 else ''}")

                parsed_current = urllib.parse.urlparse(current_url)
                origin = f"{parsed_current.scheme}://{parsed_current.netloc}"
                self._log(f"🌐 Origin rilevato: {origin}")

                base_path = _extract_folder_path(current_url)
                if not base_path:
                    self._log("❌ Impossibile estrarre il percorso dall'URL.")
                    self._log("   Assicurati che l'URL punti a 'Submitted files' in SharePoint.")
                    ctx.close()
                    return

                self._log(f"📁 Percorso base: {base_path}")

                ok_students = self._download_students(
                    page, origin, base_path, verif, dest,
                    prefix=self.prefix_student_var.get()
                )
                ctx.close()

        finally:
            shutil.rmtree(temp_dir, ignore_errors=True)

        files_dl = ([f for f in os.listdir(dest)
                     if os.path.isfile(os.path.join(dest, f))]
                    if os.path.exists(dest) else [])
        self._log("═" * 55)
        if files_dl:
            if self.open_after_var.get():
                os.startfile(dest)
            self._log(f"✅ Completato! {len(files_dl)} file in: {dest}")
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
                "Il download non ha prodotto file.\n\nControlla il log per i dettagli."))

    # ── REST API: endpoint principale (GetFolderByServerRelativePath) ─────────
    def _sp_items(self, page, origin: str, folder_path: str,
                  debug: bool = False) -> dict:
        """
        Usa GetFolderByServerRelativePath(decodedurl=...) — più robusto con
        caratteri speciali (trattini em, apostrofi, accenti, spazi).
        """
        # decodedurl vuole il path URL-encoded come valore del parametro
        encoded = urllib.parse.quote(folder_path)
        api_url = (f"{origin}/_api/web/GetFolderByServerRelativePath"
                   f"(decodedurl='{encoded}')/Items"
                   f"?$select=FileLeafRef,ServerRelativeUrl,FSObjType"
                   f"&$orderby=FileLeafRef")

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

        return self._parse_sp_result(result, api_url, debug)

    # ── REST API: endpoint alternativo (GetFolderByServerRelativeUrl, OData) ──
    def _sp_items_classic(self, page, origin: str, folder_path: str,
                          debug: bool = False) -> dict:
        """
        Usa GetFolderByServerRelativeUrl con apostrofi OData-escaped ('' per ').
        Fallback quando il primo endpoint restituisce 404.
        """
        # Escape apostrofo OData: ' → ''
        path_esc = folder_path.replace("'", "''")
        enc      = urllib.parse.quote(path_esc, safe="/")
        api_url  = (f"{origin}/_api/web/GetFolderByServerRelativeUrl"
                    f"('{enc}')/Items"
                    f"?$select=FileLeafRef,ServerRelativeUrl,FSObjType"
                    f"&$orderby=FileLeafRef")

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

        return self._parse_sp_result(result, api_url, debug)

    def _parse_sp_result(self, result, api_url: str, debug: bool) -> dict:
        """Parsing comune per entrambi gli endpoint REST."""
        out = {"files": [], "folders": [], "not_found": False}
        if not result:
            if debug:
                self._log("      🔍 API: nessuna risposta")
            return out

        status = result.get("status", 0)
        if debug:
            preview = result.get("text", "")[:300]
            self._log(f"      🔍 API status={status}")
            self._log(f"      🔍 Risposta: {preview}")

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
            except Exception as e:
                if debug:
                    self._log(f"      🔍 Errore parsing JSON: {e}")
        else:
            out["not_found"] = True   # 401, 403, 500 → tratta come non trovato
        return out

    # ── Raccolta ricorsiva file ────────────────────────────────────────────────
    def _collect_files(self, page, origin: str, folder_path: str,
                       library_url: str, depth: int = 0) -> list:
        """
        Raccoglie tutti i file in folder_path (ricorsivo, max 6 livelli).
        Strategia:
          1. REST API GetFolderByServerRelativePath
          2. REST API GetFolderByServerRelativeUrl (OData escape)
          3. Fallback: naviga nel browser e legge heroField dal DOM
        """
        MAX_DEPTH = 6
        if depth > MAX_DEPTH:
            return []

        indent = "  " * (depth + 2)
        dbg    = (depth == 0)     # log dettagliato solo al livello radice

        # ── 1. Endpoint principale ────────────────────────────────────────────
        sp = self._sp_items(page, origin, folder_path, debug=dbg)

        # ── 2. Endpoint alternativo ───────────────────────────────────────────
        if sp["not_found"]:
            if dbg:
                self._log(f"{indent}↪ Provo endpoint alternativo (OData escape)…")
            sp = self._sp_items_classic(page, origin, folder_path, debug=dbg)

        # ── 3. Fallback browser ───────────────────────────────────────────────
        if sp["not_found"]:
            if dbg:
                self._log(f"{indent}↪ API fallita — navigazione browser…")

            nav_url = f"{library_url}?id={urllib.parse.quote(folder_path)}"
            try:
                page.goto(nav_url, wait_until="networkidle", timeout=30_000)
                page.wait_for_timeout(2_500)
            except Exception as e:
                self._log(f"{indent}⚠ Navigazione fallita: {e}")
                return []

            is_error = page.evaluate("""
                () => {
                    const b = (document.body.innerText || '').toLowerCase();
                    return b.includes('spiacenti') ||
                           b.includes('something went wrong') ||
                           b.includes('page not found') ||
                           b.includes('pagina non trovata') ||
                           b.includes("we couldn't find");
                }
            """)
            if is_error:
                if depth == 0:
                    self._log(f"{indent}⚠ Cartella non trovata (studente non ha consegnato?)")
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
                        if (/\\.\\w{1,6}$/.test(n)) files.push(n);
                        else folders.push(n);
                    });
                    return {files, folders};
                }
            """)

            found_files   = [{"name": f, "rel": f"{folder_path}/{f}", "direct": True}
                             for f in items.get("files", [])]
            found_folders = [{"name": f, "rel": f"{folder_path}/{f}"}
                             for f in items.get("folders", [])]

            if depth == 0:
                self._log(f"{indent}🌐 DOM: {len(found_files)} file, "
                          f"{len(found_folders)} cartelle")

        else:
            # API ha risposto con dati
            found_files   = sp["files"]
            found_folders = sp["folders"]
            if depth == 0:
                self._log(f"{indent}📋 API: {len(found_files)} file, "
                          f"{len(found_folders)} cartelle")

        # ── Costruisci risultati ──────────────────────────────────────────────
        result = []
        for f in found_files:
            dl_url = f"{origin}{urllib.parse.quote(f['rel'], safe='/')}"
            result.append({"name": f["name"], "url": dl_url})

        for sub in found_folders:
            self._log(f"{indent}📂 Entro in: {sub['name']}")
            deeper = self._collect_files(
                page, origin, sub["rel"], library_url, depth + 1)
            result.extend(deeper)

        return result

    # ── Download studenti ─────────────────────────────────────────────────────
    def _download_students(self, page, origin: str, base_path: str,
                           verif: str, dest: str, prefix: bool) -> int:

        # Estrai nomi studenti dal DOM (heroField) sulla pagina corrente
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
            self._log("❌ Nessun nome trovato nel DOM.")
            self._log("   Assicurati che l'URL punti esattamente a 'Submitted files'.")
            return 0

        self._log(f"👥 Trovati {len(student_names)} studenti: {student_names[:4]}…")
        os.makedirs(dest, exist_ok=True)

        # Costruisci library_url per la navigazione browser fallback
        parts = base_path.split("/")
        try:
            sw_idx = next(
                i for i, p in enumerate(parts)
                if p.lower().replace(" ", "_") in ("student_work", "student work",
                                                    "student%20work")
            )
            library_rel = "/".join(parts[:sw_idx + 1])
        except StopIteration:
            library_rel = "/".join(parts[:-2])
            self._log(f"⚠ 'Student Work' non trovato — uso: {library_rel}")

        library_url = (f"{origin}"
                       f"{urllib.parse.quote(library_rel, safe='/')}"
                       f"/Forms/AllItems.aspx")
        self._log(f"📚 Library URL: {library_url}")

        ok_students = 0
        total       = len(student_names)

        for idx, student_name in enumerate(student_names):
            if not self.running:
                self._log("⏹ Interrotto")
                break

            self._log(f"\n[{idx+1}/{total}] 👤 {student_name}")
            self._status(f"[{idx+1}/{total}] {student_name}")

            target_path = (f"{base_path}/{student_name}/{verif}"
                           if verif else f"{base_path}/{student_name}")

            all_files = self._collect_files(
                page, origin, target_path, library_url, depth=0)

            if not all_files:
                self._log(f"    ⚠ Nessun file trovato (neanche nelle sottocartelle)")
                self._progress((idx + 1) / total * 100)
                continue

            self._log(f"    📦 {len(all_files)} file da scaricare")

            for f in all_files:
                fname      = f["name"]
                dl_url     = f["url"]
                dest_fname = f"{student_name} - {fname}" if prefix else fname
                dest_file  = os.path.join(dest, dest_fname)

                self._log(f"    ⬇ {fname}")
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
                    self._log("       ✅ Salvato")
                    ok_students += 1
                except Exception as e:
                    self._log(f"       ❌ {e}")

            self._progress((idx + 1) / total * 100)

        return ok_students

    # ── Run ───────────────────────────────────────────────────────────────────
    def run(self):
        self.root.mainloop()


# ─────────────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    app = App()
    app.run()
