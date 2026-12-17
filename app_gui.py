# app_gui.py
import os, json, threading
import tkinter.filedialog as fd
import tkinter.messagebox as mb
import customtkinter as ctk

from general_project_pipeline import (
    OllamaClient,
    run_pipeline,
    export_ideas_docx,
    export_ideas_pdf,
)

APP_TITLE = "Mini-RAG — Local Planner"
SETTINGS_FILE = os.path.join(os.path.dirname(__file__), ".mini_rag_gui_settings.json")

class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        ctk.set_appearance_mode("System")
        ctk.set_default_color_theme("blue")

        self.title(APP_TITLE)
        self.geometry("940x760")
        self.minsize(820, 620)

        cfg = self._load_settings()
        self.results = None

        self.columnconfigure(0, weight=1)
        self.rowconfigure(0, weight=1)
        main = ctk.CTkFrame(self, corner_radius=10)
        main.grid(row=0, column=0, sticky="nsew", padx=12, pady=12)
        for r in range(16): main.rowconfigure(r, weight=0)
        main.rowconfigure(15, weight=1)
        main.columnconfigure(0, weight=1)

        # 1) Folder
        ctk.CTkLabel(main, text="1) Materials folder").grid(row=0, column=0, sticky="w", padx=8, pady=(8,2))
        row1 = ctk.CTkFrame(main); row1.grid(row=1, column=0, sticky="ew", padx=8); row1.columnconfigure(0, weight=1)
        self.var_folder = ctk.StringVar(value=cfg.get("folder",""))
        ctk.CTkEntry(row1, textvariable=self.var_folder).grid(row=0, column=0, sticky="ew", padx=(0,6), pady=(0,6))
        ctk.CTkButton(row1, text="Browse", command=self._choose_folder).grid(row=0, column=1, pady=(0,6))

        # 2) Theme
        ctk.CTkLabel(main, text="2) Theme").grid(row=2, column=0, sticky="w", padx=8, pady=(6,2))
        self.var_theme = ctk.StringVar(value=cfg.get("theme","General project generation"))
        ctk.CTkEntry(main, textvariable=self.var_theme).grid(row=3, column=0, sticky="ew", padx=8)

        # 3) Description
        ctk.CTkLabel(main, text="3) Brief description (what do you want?)").grid(row=4, column=0, sticky="w", padx=8, pady=(6,2))
        self.txt_desc = ctk.CTkTextbox(main, height=120)
        self.txt_desc.grid(row=5, column=0, sticky="nsew", padx=8)
        if cfg.get("desc"): self.txt_desc.insert("1.0", cfg["desc"])

        # 4) Model & run row
        rowm = ctk.CTkFrame(main); rowm.grid(row=6, column=0, sticky="ew", padx=8, pady=(6,0))
        for c in range(8): rowm.columnconfigure(c, weight=0)
        rowm.columnconfigure(3, weight=1)
        ctk.CTkLabel(rowm, text="Model").grid(row=0, column=0, padx=(0,6))
        self.var_model = ctk.StringVar(value=cfg.get("model","llama3.1:8b"))
        self.model_menu = ctk.CTkOptionMenu(
            rowm,
            values=["llama3.1:8b","llama3.2:3b","mistral:7b","qwen2.5:7b","gemma2:9b","phi3:3.8b","custom (type below)"],
            command=self._apply_model_choice
        )
        self.model_menu.grid(row=0, column=1, padx=(0,8))
        self.ent_model = ctk.CTkEntry(rowm, textvariable=self.var_model, width=220)
        self.ent_model.grid(row=0, column=2, padx=(0,8), sticky="ew")
        self.btn_run = ctk.CTkButton(rowm, text="Run", command=self._run_clicked)
        self.btn_run.grid(row=0, column=4, padx=(0,8))

        # Export buttons (PDF + DOCX)
        self.btn_export = ctk.CTkButton(rowm, text="Export Ideas PDF", command=self._export_pdf_clicked)
        self.btn_export.grid(row=0, column=5, padx=(0,8))
        self.btn_export_docx = ctk.CTkButton(rowm, text="Export Ideas DOCX", command=self._export_docx_clicked)
        self.btn_export_docx.grid(row=0, column=6)

        # 5) Creativity & flags
        rowc = ctk.CTkFrame(main); rowc.grid(row=7, column=0, sticky="ew", padx=8, pady=(6,0))
        for c in range(8): rowc.columnconfigure(c, weight=0)
        ctk.CTkLabel(rowc, text="Creativity").grid(row=0, column=0, padx=(0,6))
        self.var_temp = ctk.DoubleVar(value=float(cfg.get("temperature", 0.2)))
        self.sld_temp = ctk.CTkSlider(rowc, from_=0.0, to=1.2, number_of_steps=24, variable=self.var_temp, width=220)
        self.sld_temp.grid(row=0, column=1, padx=(0,8))
        self.temp_label_var = ctk.StringVar(value=f"{self.var_temp.get():.2f}")
        ctk.CTkLabel(rowc, textvariable=self.temp_label_var).grid(row=0, column=2, padx=(0,12))
        def _update_temp_label(_=None): self.temp_label_var.set(f"{self.var_temp.get():.2f}")
        self.sld_temp.bind("<B1-Motion>", _update_temp_label); self.sld_temp.bind("<ButtonRelease-1>", _update_temp_label)

        self.var_blue = ctk.BooleanVar(value=bool(cfg.get("blue_sky", False)))
        ctk.CTkSwitch(rowc, text="Blue-sky mode (allow hedged speculation)", variable=self.var_blue).grid(row=0, column=3, padx=(0,8))

        self.var_debug = ctk.BooleanVar(value=bool(cfg.get("debug", False)))
        ctk.CTkCheckBox(rowc, text="Debug mode (save raw outputs)", variable=self.var_debug).grid(row=0, column=4, padx=(12,0))

        # 6) Advanced sampling
        adv_row = ctk.CTkFrame(main); adv_row.grid(row=8, column=0, sticky="ew", padx=8, pady=(6,0))
        adv_row.columnconfigure(0, weight=1)
        self.var_adv_open = ctk.BooleanVar(value=bool(cfg.get("adv_open", False)))
        self.btn_adv_toggle = ctk.CTkButton(adv_row, text=self._adv_button_text(), command=self._toggle_adv)
        self.btn_adv_toggle.grid(row=0, column=0, sticky="w")
        self.adv_frame = ctk.CTkFrame(main)
        self._build_advanced_controls(self.adv_frame, cfg)
        if self.var_adv_open.get(): self.adv_frame.grid(row=9, column=0, sticky="ew", padx=8, pady=(6,0))

        # 7) Progress + Log
        rowp = ctk.CTkFrame(main); rowp.grid(row=10, column=0, sticky="ew", padx=8, pady=(8,4))
        rowp.columnconfigure(0, weight=1)
        self.progress = ctk.CTkProgressBar(rowp); self.progress.grid(row=0, column=0, sticky="ew", padx=(0,8)); self.progress.set(0.0)
        self.var_stage = ctk.StringVar(value="idle"); ctk.CTkLabel(rowp, textvariable=self.var_stage).grid(row=0, column=1, sticky="e")
        ctk.CTkLabel(main, text="Log").grid(row=11, column=0, sticky="w", padx=8, pady=(4,2))
        self.txt_log = ctk.CTkTextbox(main); self.txt_log.grid(row=12, column=0, sticky="nsew", padx=8, pady=(0,8))

        self._bind_save_settings()

    # ---------- advanced controls ----------
    def _build_advanced_controls(self, parent, cfg):
        for c in range(8): parent.columnconfigure(c, weight=0)
        self.var_topp = ctk.DoubleVar(value=float(cfg.get("top_p", 0.95)))
        self.var_topk = ctk.IntVar(value=int(cfg.get("top_k", 40)))
        self.var_rpen = ctk.DoubleVar(value=float(cfg.get("repeat_penalty", 1.1)))
        self.var_miro = ctk.BooleanVar(value=bool(cfg.get("mirostat", False)))
        ctk.CTkLabel(parent, text="top-p").grid(row=0, column=0, padx=(0,6), pady=4, sticky="w")
        ctk.CTkEntry(parent, textvariable=self.var_topp, width=80).grid(row=0, column=1, padx=(0,12))
        ctk.CTkLabel(parent, text="top-k").grid(row=0, column=2, padx=(0,6), pady=4, sticky="w")
        ctk.CTkEntry(parent, textvariable=self.var_topk, width=80).grid(row=0, column=3, padx=(0,12))
        ctk.CTkLabel(parent, text="repeat_penalty").grid(row=0, column=4, padx=(0,6), pady=4, sticky="w")
        ctk.CTkEntry(parent, textvariable=self.var_rpen, width=80).grid(row=0, column=5, padx=(0,12))
        ctk.CTkCheckBox(parent, text="Enable Mirostat", variable=self.var_miro).grid(row=0, column=6, padx=(0,12))

    def _adv_button_text(self): return "▲ Hide advanced sampling" if self.var_adv_open.get() else "▼ Show advanced sampling"
    def _toggle_adv(self):
        self.var_adv_open.set(not self.var_adv_open.get())
        self.btn_adv_toggle.configure(text=self._adv_button_text())
        if self.var_adv_open.get(): self.adv_frame.grid(row=9, column=0, sticky="ew", padx=8, pady=(6,0))
        else: self.adv_frame.grid_forget()
        self._save_settings()

    # ---------- settings ----------
    def _load_settings(self):
        try:
            if os.path.isfile(SETTINGS_FILE):
                with open(SETTINGS_FILE, "r", encoding="utf-8") as f:
                    return json.load(f)
        except Exception:
            pass
        return {}

    def _save_settings(self):
        cfg = {
            "folder": self.var_folder.get(),
            "theme": self.var_theme.get(),
            "model": self.var_model.get(),
            "desc": self.txt_desc.get("1.0","end").strip(),
            "temperature": self.var_temp.get(),
            "blue_sky": self.var_blue.get(),
            "top_p": self.var_topp.get() if hasattr(self,"var_topp") else 0.95,
            "top_k": self.var_topk.get() if hasattr(self,"var_topk") else 40,
            "repeat_penalty": self.var_rpen.get() if hasattr(self,"var_rpen") else 1.1,
            "mirostat": self.var_miro.get() if hasattr(self,"var_miro") else False,
            "adv_open": self.var_adv_open.get() if hasattr(self,"var_adv_open") else False,
            "debug": getattr(self,"var_debug", ctk.BooleanVar(value=False)).get(),
        }
        try:
            with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
                json.dump(cfg, f, indent=2)
        except Exception:
            pass

    def _bind_save_settings(self):
        def schedule(*_): self.after(0, self._save_settings)
        self.var_folder.trace_add("write", schedule)
        self.var_theme.trace_add("write", schedule)
        self.var_model.trace_add("write", schedule)
        self.var_temp.trace_add("write", schedule)
        self.var_blue.trace_add("write", schedule)
        for v in [getattr(self,a,None) for a in ("var_topp","var_topk","var_rpen","var_miro","var_adv_open","var_debug")]:
            if v is not None:
                try: v.trace_add("write", schedule)
                except Exception: pass

    # ---------- events ----------
    def _apply_model_choice(self, choice: str):
        if choice and choice != "custom (type below)": self.var_model.set(choice)

    def _choose_folder(self):
        d = fd.askdirectory(mustexist=True)
        if d: self.var_folder.set(d)

    def _run_clicked(self):
        folder = (self.var_folder.get() or "").strip()
        if not folder or not os.path.isdir(folder):
            mb.showwarning("Pick folder", "Please select a valid materials folder.")
            return
        theme = (self.var_theme.get() or "").strip()
        if not theme:
            mb.showwarning("Missing theme", "Please enter a theme.")
            return

        desc_text = self.txt_desc.get("1.0","end").strip()
        descriptions = [line.strip() for line in desc_text.splitlines() if line.strip()] or ["Create a useful plan strictly from the provided materials."]

        gen = {
            "temperature": float(self.var_temp.get()),
            "num_ctx": 4096,
            "top_p": float(getattr(self,"var_topp",ctk.DoubleVar(value=0.95)).get()),
            "top_k": int(getattr(self,"var_topk",ctk.IntVar(value=40)).get()),
            "repeat_penalty": float(getattr(self,"var_rpen",ctk.DoubleVar(value=1.1)).get()),
        }
        if getattr(self,"var_miro",ctk.BooleanVar(value=False)).get():
            gen.update({"mirostat":2,"mirostat_tau":5.0,"mirostat_eta":0.1})

        model = self.var_model.get().strip()
        if not model:
            mb.showwarning("Missing model", "Enter the name of a model installed in Ollama.")
            return
        client = OllamaClient(model)
        blue_sky = bool(self.var_blue.get())

        self._set_running(True)
        self._set_progress("Starting…", 0)
        self._log(f"Creativity (temperature): {gen['temperature']:.2f} | Blue-sky: {blue_sky}")

        def _work():
            try:
                def progress_cb(stage, pct):
                    self.after(0, lambda: self._set_progress(stage, pct))

                self._log("Pipeline started.")
                self.results = run_pipeline(
                    llm=client,
                    materials_folder=folder,
                    program_theme=theme,
                    descriptions=descriptions,
                    template_text=None,
                    progress_cb=progress_cb,
                    gen=gen,
                    blue_sky=blue_sky,
                )
                ideas = (self.results or {}).get("ideas") or []
                self._log(f"Got {len(ideas)} ideas (ranked).")
                if ideas:
                    best = ideas[0]; j = best.get("judge", {}) or {}
                    self._log(f"Winner: #{best.get('rank','?')} “{best.get('title','')}” — avg {j.get('avg','-')}")
                self.after(0, lambda: self._set_progress("Done", 100))
            except Exception as e:
                self.after(0, mb.showerror, "Pipeline error", str(e))
                self._log(f"Error: {e}")
            finally:
                self.after(0, lambda: self._set_running(False))

        threading.Thread(target=_work, daemon=True).start()

    def _export_pdf_clicked(self):
        if not self.results:
            mb.showinfo("Nothing to export", "Run the pipeline first.")
            return
        ideas = self.results.get("ideas", []) or []
        if not ideas:
            mb.showinfo("No ideas", "No ideas available in results.")
            return
        out = fd.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF", "*.pdf")], title="Save Ideas PDF")
        if not out: return
        try:
            packs = self.results.get("packs") or []
            export_ideas_pdf(ideas, out, self.results.get("program_theme", "Grounded Ideas"), packs=packs)
            mb.showinfo("Saved", f"Exported: {out}")
        except Exception as e:
            mb.showerror("Export error", str(e))

    def _export_docx_clicked(self):
        if not self.results:
            mb.showinfo("Nothing to export", "Run the pipeline first.")
            return
        ideas = self.results.get("ideas", []) or []
        if not ideas:
            mb.showinfo("No ideas", "No ideas available in results.")
            return
        out = fd.asksaveasfilename(defaultextension=".docx", filetypes=[("Word Document", "*.docx")], title="Save Ideas DOCX")
        if not out: return
        try:
            packs = self.results.get("packs") or []
            export_ideas_docx(ideas, out, self.results.get("program_theme", "Grounded Ideas"), packs=packs)
            mb.showinfo("Saved", f"Exported: {out}")
        except Exception as e:
            mb.showerror("Export error", str(e))

    # ---------- helpers ----------
    def _set_running(self, running: bool):
        state = "disabled" if running else "normal"
        for w in (self.btn_run, self.btn_export, self.btn_export_docx, self.model_menu, self.ent_model):
            w.configure(state=state)

    def _set_progress(self, stage: str, pct: int):
        pct = max(0, min(100, int(pct)))
        try:
            self.progress.set(pct/100.0)
        except Exception:
            pass
        self._log(f"[{pct:3d}%] {stage}")
        self.var_stage.set(stage)

    def _log(self, text: str):
        try:
            self.txt_log.insert("end", str(text) + "\n")
            self.txt_log.see("end")
        except Exception:
            pass

if __name__ == "__main__":
    app = App()
    app.mainloop()
