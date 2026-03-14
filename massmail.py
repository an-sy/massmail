"""
Massen-Mail Tool mit Anhang
Läuft auf Mac und Windows – benötigt Outlook
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import csv
import os
import sys
import threading
import subprocess
import platform


BG       = "#0e0e11"
SURFACE  = "#16161a"
SURFACE2 = "#1e1e24"
BORDER   = "#2a2a35"
ACCENT   = "#5cffb0"
MUTED    = "#6b6b7e"
TEXT     = "#e8e8f0"
ERROR    = "#ff6b6b"

IS_MAC   = platform.system() == "Darwin"
IS_WIN   = platform.system() == "Windows"


def applescript_str(s):
    """Escaped String für AppleScript – einzeilig."""
    return s.replace("\\", "\\\\").replace('"', '\\"')


def applescript_body(s):
    """Konvertiert mehrzeiligen Text zu AppleScript-kompatiblem Ausdruck."""
    lines = s.replace("\\", "\\\\").replace('"', '\\"').split("\n")
    if len(lines) == 1:
        return f'"{lines[0]}"'
    # Verbinde Zeilen mit & return & für AppleScript
    parts = [f'"{line}"' for line in lines]
    return " & return & ".join(parts)


def send_mail_mac(to, subject, body, attachments, display_only):
    """
    Sendet Mail auf Mac über AppleScript.
    attachments = Liste von Pfaden (kann leer sein)
    """
    import tempfile as tf

    action = "open" if display_only else "send"

    to_s      = applescript_str(to)
    subject_s = applescript_str(subject)
    body_s    = applescript_body(body)

    # Mehrere Anhänge
    attach_script = ""
    for path in attachments:
        if path and os.path.exists(path):
            attach_script += f'''
        set theFile to POSIX file "{applescript_str(path)}"
        make new attachment at m with properties {{file:theFile}}'''

    script = f'''
    tell application "Microsoft Outlook"
        set m to make new outgoing message with properties {{subject:"{subject_s}", plain text content:{body_s}}}
        make new to recipient at m with properties {{email address:{{address:"{to_s}"}}}}
        {attach_script}
        if "{action}" is "open" then
            open m
            activate
        else
            send m
        end if
    end tell'''

    script_file = tf.NamedTemporaryFile(mode='w', suffix='.applescript',
                                        delete=False, encoding='utf-8')
    script_file.write(script)
    script_file.close()

    try:
        result = subprocess.run(
            ["osascript", script_file.name],
            capture_output=True,
            text=True
        )
        if result.returncode != 0:
            raise Exception(result.stderr.strip() or "AppleScript Fehler")
    finally:
        if os.path.exists(script_file.name):
            os.unlink(script_file.name)


def send_mail_win(outlook_app, to, subject, body, attachments, display_only):
    mail = outlook_app.CreateItem(0)
    mail.To = to
    mail.Subject = subject
    mail.Body = body
    for path in attachments:
        if path and os.path.exists(path):
            mail.Attachments.Add(path)
    if display_only:
        mail.Display()
    else:
        mail.Send()


class MassenMailApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Massen-Mail Tool")
        self.geometry("800x860")
        self.resizable(True, True)
        self.configure(bg=BG)
        self.recipients    = []
        self.attachments   = []   # Liste von Anhang-Pfaden
        self.subject_var   = tk.StringVar()
        self.display_only  = tk.BooleanVar(value=True)
        self._build_ui()

    def _build_ui(self):
        # Header
        hdr = tk.Frame(self, bg=BG)
        hdr.pack(fill="x", padx=32, pady=(28, 0))
        tk.Label(hdr, text="✉  Massen-Mail Tool",
                 font=("Helvetica", 22, "bold"), bg=BG, fg="#fff").pack(anchor="w")
        tk.Label(hdr, text="CSV laden · E-Mail verfassen · Über Outlook senden",
                 font=("Helvetica", 12), bg=BG, fg=MUTED).pack(anchor="w", pady=(4, 0))
        tk.Frame(self, bg=BORDER, height=1).pack(fill="x", padx=32, pady=18)

        # Scroll-Canvas
        cv = tk.Canvas(self, bg=BG, highlightthickness=0)
        sb = ttk.Scrollbar(self, orient="vertical", command=cv.yview)
        self.sf = tk.Frame(cv, bg=BG)
        self.sf.bind("<Configure>",
                     lambda e: cv.configure(scrollregion=cv.bbox("all")))
        cv.create_window((0, 0), window=self.sf, anchor="nw")
        cv.configure(yscrollcommand=sb.set)
        cv.pack(side="left", fill="both", expand=True, padx=(32, 0))
        sb.pack(side="right", fill="y")
        cv.bind_all("<MouseWheel>",
                    lambda e: cv.yview_scroll(-1*(e.delta//120), "units"))
        cv.bind_all("<Button-4>", lambda e: cv.yview_scroll(-1, "units"))
        cv.bind_all("<Button-5>", lambda e: cv.yview_scroll(1, "units"))

        f = self.sf

        # ── 01 Empfänger ──
        self._sec(f, "01", "Empfänger laden (CSV)")
        bf = tk.Frame(f, bg=BG)
        bf.pack(fill="x", pady=(0, 8))
        self._btn(bf, "📂  CSV laden", self._load_csv, accent=True).pack(side="left")
        self._btn(bf, "🗑  Leeren", self._clear).pack(side="left", padx=(10, 0))
        tk.Label(f, text="CSV Format: Spalte A = Name, Spalte B = E-Mail (Zeile 1 = Überschrift)",
                 font=("Helvetica", 11), bg=BG, fg=MUTED).pack(anchor="w", pady=(0, 8))

        st = ttk.Style()
        st.theme_use("clam")
        st.configure("T.Treeview",
                     background=SURFACE2, foreground=TEXT,
                     fieldbackground=SURFACE2, borderwidth=0,
                     rowheight=28, font=("Helvetica", 11))
        st.configure("T.Treeview.Heading",
                     background=SURFACE, foreground=MUTED,
                     borderwidth=0, font=("Helvetica", 10, "bold"))
        st.map("T.Treeview", background=[("selected", "#2a2a45")])

        tf = tk.Frame(f, bg=SURFACE)
        tf.pack(fill="x")
        self.tree = ttk.Treeview(tf, columns=("nr", "name", "email"),
                                  show="headings", height=7, style="T.Treeview")
        self.tree.heading("nr",    text="#")
        self.tree.heading("name",  text="Name")
        self.tree.heading("email", text="E-Mail")
        self.tree.column("nr",    width=40,  stretch=False)
        self.tree.column("name",  width=220)
        self.tree.column("email", width=300)
        self.tree.pack(fill="x", padx=1, pady=1)

        self.rec_lbl = tk.Label(f, text="0 Empfänger",
                                 font=("Helvetica", 11), bg=BG, fg=MUTED)
        self.rec_lbl.pack(anchor="w", pady=(6, 0))
        self._div(f)

        # ── 02 Anhang ──
        self._sec(f, "02", "Anhänge (optional, mehrere möglich)")
        att_btn_row = tk.Frame(f, bg=BG)
        att_btn_row.pack(fill="x", pady=(0, 8))
        self._btn(att_btn_row, "📎  Anhang hinzufügen", self._pick_attach, accent=True).pack(side="left")
        self._btn(att_btn_row, "🗑  Alle entfernen", self._clear_attachments).pack(side="left", padx=(10, 0))

        self.attach_frame = tk.Frame(f, bg=BG)
        self.attach_frame.pack(fill="x", pady=(0, 4))

        self.attach_lbl = tk.Label(f, text="Keine Anhänge",
                                    font=("Helvetica", 11), bg=BG, fg=MUTED)
        self.attach_lbl.pack(anchor="w")
        self._div(f)

        # ── 03 E-Mail ──
        self._sec(f, "03", "E-Mail verfassen")
        tk.Label(f, text="Betreff", font=("Helvetica", 11, "bold"),
                 bg=BG, fg=MUTED).pack(anchor="w")
        tk.Entry(f, textvariable=self.subject_var,
                 bg=SURFACE2, fg=TEXT, insertbackground=TEXT,
                 font=("Helvetica", 13), relief="flat",
                 highlightthickness=1, highlightbackground=BORDER,
                 highlightcolor=ACCENT).pack(fill="x", ipady=9, ipadx=8, pady=(4, 12))
        tk.Label(f, text="Text  (Platzhalter: {Name}  {Email})",
                 font=("Helvetica", 11, "bold"), bg=BG, fg=MUTED).pack(anchor="w")
        self.body = tk.Text(f, bg=SURFACE2, fg=TEXT, insertbackground=TEXT,
                             font=("Helvetica", 12), relief="flat", height=8,
                             highlightthickness=1, highlightbackground=BORDER,
                             highlightcolor=ACCENT, wrap="word")
        self.body.pack(fill="x", pady=(4, 4))
        self.body.insert("1.0",
                         "Hallo {Name},\n\nhier ist dein Text.\n\nMit freundlichen Grüssen")
        self._div(f)

        # ── 04 Senden ──
        self._sec(f, "04", "Senden")
        mf = tk.Frame(f, bg=BG)
        mf.pack(fill="x", pady=(0, 12))
        tk.Radiobutton(mf, text="Vorschau – jede Mail einzeln prüfen vor dem Senden",
                       variable=self.display_only, value=True,
                       bg=BG, fg=TEXT, selectcolor=SURFACE2,
                       activebackground=BG, font=("Helvetica", 12)).pack(anchor="w")
        tk.Radiobutton(mf, text="Direkt senden – alle Mails automatisch absenden",
                       variable=self.display_only, value=False,
                       bg=BG, fg=TEXT, selectcolor=SURFACE2,
                       activebackground=BG, font=("Helvetica", 12)).pack(anchor="w")

        self.prog = tk.DoubleVar()
        st.configure("A.Horizontal.TProgressbar",
                     troughcolor=SURFACE2, background=ACCENT, borderwidth=0)
        ttk.Progressbar(f, variable=self.prog, maximum=100,
                        style="A.Horizontal.TProgressbar").pack(fill="x", pady=(12, 4))

        self.stat = tk.Label(f, text="Bereit",
                              font=("Helvetica", 11), bg=BG, fg=MUTED)
        self.stat.pack(anchor="w", pady=(0, 12))

        self._btn(f, "⚡  Mails senden", self._start,
                  accent=True, big=True).pack(anchor="w")

        tk.Label(f, text="Log", font=("Helvetica", 11, "bold"),
                 bg=BG, fg=MUTED).pack(anchor="w", pady=(20, 4))
        self.log_box = tk.Text(f, bg="#0a0a0d", fg=MUTED,
                                font=("Courier", 11), height=8,
                                relief="flat", state="disabled",
                                highlightthickness=1, highlightbackground=BORDER)
        self.log_box.pack(fill="x", pady=(0, 32))

    # ── Helpers ───────────────────────────────────────────────────────────────
    def _sec(self, p, n, t):
        r = tk.Frame(p, bg=BG)
        r.pack(fill="x", pady=(0, 10))
        tk.Label(r, text=n, font=("Courier", 11, "bold"),
                 bg=SURFACE2, fg=MUTED, width=3, pady=4).pack(side="left")
        tk.Label(r, text=f"  {t}", font=("Helvetica", 15, "bold"),
                 bg=BG, fg="#fff").pack(side="left")

    def _div(self, p):
        tk.Frame(p, bg=BORDER, height=1).pack(fill="x", pady=18)

    def _btn(self, p, text, cmd, accent=False, big=False):
        return tk.Button(p, text=text, command=cmd,
                         bg=ACCENT if accent else SURFACE2,
                         fg="#000" if accent else TEXT,
                         activebackground=ACCENT if accent else SURFACE2,
                         activeforeground="#000" if accent else TEXT,
                         font=("Helvetica", 14 if big else 12, "bold"),
                         relief="flat", cursor="hand2",
                         padx=18 if big else 14,
                         pady=10 if big else 7, bd=0)

    # ── CSV ───────────────────────────────────────────────────────────────────
    def _load_csv(self):
        path = filedialog.askopenfilename(
            title="CSV wählen",
            filetypes=[("CSV", "*.csv"), ("Alle", "*.*")])
        if not path:
            return
        try:
            self.recipients = []
            with open(path, newline="", encoding="utf-8-sig") as f:
                for i, row in enumerate(csv.reader(f)):
                    if i == 0:
                        continue
                    if len(row) >= 2 and "@" in row[1]:
                        self.recipients.append((row[0].strip(), row[1].strip()))
            self._refresh()
            self._log(f"✓ {len(self.recipients)} Empfänger geladen", ACCENT)
        except Exception as e:
            messagebox.showerror("Fehler", str(e))

    def _clear(self):
        self.recipients = []
        self._refresh()

    def _refresh(self):
        for i in self.tree.get_children():
            self.tree.delete(i)
        for i, (n, e) in enumerate(self.recipients):
            self.tree.insert("", "end", values=(i+1, n, e))
        self.rec_lbl.config(
            text=f"{len(self.recipients)} Empfänger geladen",
            fg=ACCENT if self.recipients else MUTED)

    def _pick_attach(self):
        paths = filedialog.askopenfilenames(title="Anhänge auswählen")
        for p in paths:
            if p and p not in self.attachments:
                self.attachments.append(p)
        self._refresh_attachments()

    def _clear_attachments(self):
        self.attachments = []
        self._refresh_attachments()

    def _remove_attachment(self, path):
        if path in self.attachments:
            self.attachments.remove(path)
        self._refresh_attachments()

    def _refresh_attachments(self):
        for w in self.attach_frame.winfo_children():
            w.destroy()
        for path in self.attachments:
            row = tk.Frame(self.attach_frame, bg=SURFACE2)
            row.pack(fill="x", pady=2)
            tk.Label(row, text=f"📎  {os.path.basename(path)}",
                     font=("Helvetica", 11), bg=SURFACE2, fg=ACCENT,
                     padx=10, pady=5).pack(side="left")
            tk.Button(row, text="✕", command=lambda p=path: self._remove_attachment(p),
                      bg=SURFACE2, fg=MUTED, activebackground=SURFACE2,
                      activeforeground=ERROR, font=("Helvetica", 11),
                      relief="flat", cursor="hand2", bd=0).pack(side="right", padx=8)
        count = len(self.attachments)
        self.attach_lbl.config(
            text=f"{count} Anhang/Anhänge" if count else "Keine Anhänge",
            fg=ACCENT if count else MUTED)

    # ── Senden ────────────────────────────────────────────────────────────────
    def _start(self):
        if not self.recipients:
            messagebox.showwarning("Kein Empfänger", "Bitte CSV laden.")
            return
        if not self.subject_var.get().strip():
            messagebox.showwarning("Kein Betreff", "Bitte Betreff eingeben.")
            return
        if not self.body.get("1.0", "end").strip():
            messagebox.showwarning("Kein Text", "Bitte Text eingeben.")
            return
        threading.Thread(target=self._send_all, daemon=True).start()

    def _send_all(self):
        total    = len(self.recipients)
        subject  = self.subject_var.get().strip()
        body_tpl = self.body.get("1.0", "end").strip()
        attach   = self.attachments
        display  = self.display_only.get()
        ok_cnt, fail = 0, 0

        outlook = None
        if IS_WIN:
            try:
                import win32com.client
                outlook = win32com.client.Dispatch("Outlook.Application")
            except Exception as e:
                self._log(f"✗ Outlook Fehler: {e}", ERROR)
                return

        for i, (name, email) in enumerate(self.recipients):
            self.prog.set(int(i / total * 100))
            self.stat.config(text=f"Sende {i+1}/{total}: {email}")
            body = body_tpl.replace("{Name}", name).replace("{Email}", email)
            try:
                if IS_WIN:
                    send_mail_win(outlook, email, subject, body, attach, display)
                elif IS_MAC:
                    send_mail_mac(email, subject, body, attach, display)
                ok_cnt += 1
                self._log(f"✓ {name} <{email}>", ACCENT)
            except Exception as e:
                fail += 1
                self._log(f"✗ {name}: {e}", ERROR)

        self.prog.set(100)
        action = "geöffnet" if display else "gesendet"
        self.stat.config(
            text=f"Fertig! {ok_cnt} {action}, {fail} Fehler",
            fg=ACCENT if fail == 0 else ERROR)
        self._log(f"\n── {ok_cnt} {action} · {fail} Fehler ──", ACCENT)
        messagebox.showinfo("Fertig", f"{ok_cnt} Mails {action}!\n{fail} Fehler.")

    def _log(self, msg, color=None):
        self.log_box.configure(state="normal")
        self.log_box.insert("end", msg + "\n")
        if color:
            start = self.log_box.index("end-2l linestart")
            end   = self.log_box.index("end-1c")
            tag   = f"c{color.replace('#','')}"
            self.log_box.tag_config(tag, foreground=color)
            self.log_box.tag_add(tag, start, end)
        self.log_box.see("end")
        self.log_box.configure(state="disabled")


if __name__ == "__main__":
    app = MassenMailApp()
    app.mainloop()
