"""
Massen-Mail Tool mit Anhang
Helles Design 
Läuft auf Mac und Windows – benötigt Outlook
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, font
import csv
import os
import threading
import subprocess
import platform
import tempfile

BG       = "#f5f5f7"
SURFACE  = "#ffffff"
SURFACE2 = "#f0f0f2"
BORDER   = "#d1d1d6"
ACCENT   = "#007aff"
ACCENT_H = "#005ecb"
MUTED    = "#8e8e93"
TEXT     = "#1c1c1e"
ERROR    = "#ff3b30"
SUCCESS  = "#34c759"
WARN     = "#ff9500"

IS_MAC = platform.system() == "Darwin"
IS_WIN = platform.system() == "Windows"


def applescript_str(s):
    return s.replace("\\", "\\\\").replace('"', '\\"')

def applescript_body(s):
    lines = s.replace("\\", "\\\\").replace('"', '\\"').split("\n")
    parts = [f'"{l}"' for l in lines]
    return " & return & ".join(parts) if len(parts) > 1 else f'"{parts[0]}"'

def send_mail_mac(to, subject, body, attachments, display_only):
    action = "open" if display_only else "send"
    to_s      = applescript_str(to)
    subject_s = applescript_str(subject)
    body_s    = applescript_body(body)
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
    sf = tempfile.NamedTemporaryFile(mode='w', suffix='.applescript', delete=False, encoding='utf-8')
    sf.write(script); sf.close()
    try:
        r = subprocess.run(["osascript", sf.name], capture_output=True, text=True)
        if r.returncode != 0:
            raise Exception(r.stderr.strip() or "AppleScript Fehler")
    finally:
        if os.path.exists(sf.name): os.unlink(sf.name)

def send_mail_win(outlook_app, to, subject, body, attachments, display_only):
    mail = outlook_app.CreateItem(0)
    mail.To = to; mail.Subject = subject; mail.Body = body
    for path in attachments:
        if path and os.path.exists(path): mail.Attachments.Add(path)
    mail.Display() if display_only else mail.Send()


class MassenMailApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Massen-Mail Tool")
        self.geometry("860x940")
        self.resizable(True, True)
        self.configure(bg=BG)
        self.recipients   = []
        self.attachments  = []
        self.subject_var  = tk.StringVar()
        self.display_only = tk.BooleanVar(value=True)
        self._build_ui()

    def _build_ui(self):
        # Header
        hdr = tk.Frame(self, bg=ACCENT)
        hdr.pack(fill="x")
        tk.Label(hdr, text="  ✉  Massen-Mail Tool",
                 font=("Helvetica", 17, "bold"),
                 bg=ACCENT, fg="#fff", pady=14).pack(side="left")
        tk.Label(hdr, text="CSV · Anhänge · Outlook  ",
                 font=("Helvetica", 11), bg=ACCENT, fg="#cce4ff").pack(side="right")

        cv = tk.Canvas(self, bg=BG, highlightthickness=0)
        sb = ttk.Scrollbar(self, orient="vertical", command=cv.yview)
        self.sf = tk.Frame(cv, bg=BG)
        self.sf.bind("<Configure>", lambda e: cv.configure(scrollregion=cv.bbox("all")))
        cv.create_window((0, 0), window=self.sf, anchor="nw")
        cv.configure(yscrollcommand=sb.set)
        cv.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        def _on_mousewheel(event):
            if IS_MAC:
                cv.yview_scroll(-1 * event.delta, "units")
            else:
                cv.yview_scroll(-1 * (event.delta // 120), "units")
        
        cv.bind_all("<MouseWheel>", _on_mousewheel)
        cv.bind_all("<Button-4>",   lambda e: cv.yview_scroll(-1, "units"))
        cv.bind_all("<Button-5>",   lambda e: cv.yview_scroll(1,  "units"))

        f = self.sf
        self._card(f, "01  Empfänger",      self._build_recipients)
        self._card(f, "02  Anhänge",         self._build_attachments)
        self._card(f, "03  E-Mail verfassen", self._build_email)
        self._card(f, "04  Senden",           self._build_send)

    def _card(self, parent, title, builder):
        outer = tk.Frame(parent, bg=BG)
        outer.pack(fill="x", padx=24, pady=(16, 0))
        card = tk.Frame(outer, bg=SURFACE,
                        highlightthickness=1, highlightbackground=BORDER)
        card.pack(fill="x")
        th = tk.Frame(card, bg=SURFACE2)
        th.pack(fill="x")
        tk.Label(th, text=title, font=("Helvetica", 13, "bold"),
                 bg=SURFACE2, fg=TEXT, padx=20, pady=10).pack(anchor="w")
        tk.Frame(card, bg=BORDER, height=1).pack(fill="x")
        body = tk.Frame(card, bg=SURFACE)
        body.pack(fill="x", padx=20, pady=16)
        builder(body)

    def _build_recipients(self, f):
        bf = tk.Frame(f, bg=SURFACE)
        bf.pack(fill="x", pady=(0, 10))
        self._btn(bf, "📂  CSV laden", self._load_csv, accent=True).pack(side="left")
        self._btn(bf, "🗑  Leeren", self._clear_rec).pack(side="left", padx=(8, 0))
        tk.Label(f, text="Spalte A = Name · Spalte B = E-Mail · Zeile 1 = Überschrift",
                 font=("Helvetica", 11), bg=SURFACE, fg=MUTED).pack(anchor="w", pady=(0, 8))

        st = ttk.Style(); st.theme_use("clam")
        st.configure("L.Treeview", background=SURFACE, foreground=TEXT,
                     fieldbackground=SURFACE, borderwidth=0, rowheight=26, font=("Helvetica",11))
        st.configure("L.Treeview.Heading", background=SURFACE2, foreground=MUTED,
                     borderwidth=0, font=("Helvetica",10,"bold"))
        st.map("L.Treeview", background=[("selected","#e3f0ff")])

        tf = tk.Frame(f, highlightthickness=1, highlightbackground=BORDER, bg=BORDER)
        tf.pack(fill="x")
        self.tree = ttk.Treeview(tf, columns=("nr","name","email"),
                                  show="headings", height=6, style="L.Treeview")
        self.tree.heading("nr", text="#"); 
        self.tree.heading("name", text="Name"); 
        self.tree.heading("email", text="E-Mail")
        self.tree.column("nr", width=40, stretch=False)
        self.tree.column("name", width=220); self.tree.column("email", width=300)
        self.tree.pack(fill="x")
        self.tree.bind("<Button-2>", self._on_tree_rightclick)  # Mac
        self.tree.bind("<Button-3>", self._on_tree_rightclick)  # Windows
        self.rec_lbl = tk.Label(f, text="0 Empfänger geladen",
                                 font=("Helvetica",11), bg=SURFACE, fg=MUTED)
        self.rec_lbl.pack(anchor="w", pady=(8,0))

    def _build_attachments(self, f):
        bf = tk.Frame(f, bg=SURFACE); bf.pack(fill="x", pady=(0,8))
        self._btn(bf, "📎  Anhang hinzufügen", self._pick_attach, accent=True).pack(side="left")
        self._btn(bf, "🗑  Alle entfernen", self._clear_attachments).pack(side="left", padx=(8,0))
        self.attach_frame = tk.Frame(f, bg=SURFACE); self.attach_frame.pack(fill="x")
        self.attach_lbl = tk.Label(f, text="Keine Anhänge",
                                    font=("Helvetica",11), bg=SURFACE, fg=MUTED)
        self.attach_lbl.pack(anchor="w", pady=(4,0))

    def _build_email(self, f):
        tk.Label(f, text="Betreff", font=("Helvetica",11,"bold"), bg=SURFACE, fg=TEXT).pack(anchor="w")
        sf = tk.Frame(f, highlightthickness=1, highlightbackground=BORDER, bg=BORDER)
        sf.pack(fill="x", pady=(4,14))
        tk.Entry(sf, textvariable=self.subject_var, bg=SURFACE, fg=TEXT,
                 insertbackground=TEXT, font=("Helvetica",13), relief="flat",
                 highlightthickness=0).pack(fill="x", ipady=8, ipadx=10)

        ph = tk.Frame(f, bg="#fff8e1", highlightthickness=1, highlightbackground="#ffe082")
        ph.pack(fill="x", pady=(0,10))
        tk.Label(ph, text="💡  {Name} → Empfängername     {Email} → E-Mail-Adresse",
                 font=("Helvetica",11), bg="#fff8e1", fg="#795548", padx=12, pady=6).pack(anchor="w")

        tk.Label(f, text="Text", font=("Helvetica",11,"bold"), bg=SURFACE, fg=TEXT).pack(anchor="w")
        bf = tk.Frame(f, highlightthickness=1, highlightbackground=BORDER, bg=BORDER)
        bf.pack(fill="x", pady=(0,4))
        self.body = tk.Text(bf, bg=SURFACE, fg=TEXT, insertbackground=TEXT,
                             font=("Helvetica",12), relief="flat", height=10,
                             wrap="word", highlightthickness=0, padx=10, pady=10, undo=True)
        self.body.pack(fill="x")
        self.body.insert("1.0", "Hallo {Name},\n\nhier ist dein Text.\n\nMit freundlichen Grüssen")


    def _build_send(self, f):
        mf = tk.Frame(f, bg=SURFACE); mf.pack(fill="x", pady=(0,14))
        tk.Radiobutton(mf, text="🔍  Vorschau – jede Mail prüfen vor dem Senden",
                       variable=self.display_only, value=True,
                       bg=SURFACE, fg=TEXT, selectcolor=SURFACE,
                       activebackground=SURFACE, font=("Helvetica",12)).pack(anchor="w")
        tk.Radiobutton(mf, text="⚡  Direkt senden – alle Mails automatisch absenden",
                       variable=self.display_only, value=False,
                       bg=SURFACE, fg=TEXT, selectcolor=SURFACE,
                       activebackground=SURFACE, font=("Helvetica",12)).pack(anchor="w")

        st = ttk.Style()
        st.configure("B.Horizontal.TProgressbar",
                     troughcolor=SURFACE2, background=ACCENT, borderwidth=0)
        self.prog = tk.DoubleVar()
        ttk.Progressbar(f, variable=self.prog, maximum=100,
                        style="B.Horizontal.TProgressbar").pack(fill="x", pady=(0,6))
        self.stat = tk.Label(f, text="Bereit", font=("Helvetica",11), bg=SURFACE, fg=MUTED)
        self.stat.pack(anchor="w", pady=(0,14))
        self._btn(f, "⚡  Mails senden", self._start, accent=True, big=True).pack(anchor="w")

        tk.Label(f, text="Log", font=("Helvetica",11,"bold"),
                 bg=SURFACE, fg=TEXT).pack(anchor="w", pady=(20,4))
        lf = tk.Frame(f, bg="#1c1c1e", highlightthickness=1, highlightbackground=BORDER)
        lf.pack(fill="x", pady=(0,8))
        self.log_box = tk.Text(lf, bg="#1c1c1e", fg="#8e8e93",
                                font=("Courier",11), height=7, relief="flat",
                                state="disabled", highlightthickness=0, padx=10, pady=8)
        self.log_box.pack(fill="x")
    # ── Helpers ───────────────────────────────────────────────────────────────
    def _btn(self, p, text, cmd, accent=False, big=False):
        return tk.Button(p, text=text, command=cmd,
                        bg=ACCENT if accent else "#e0e0e5",
                        fg="#050505" if accent else "#000000",
                        activebackground=ACCENT_H if accent else BORDER,
                        activeforeground="#ffffff" if accent else "#000000",
                        font=("Helvetica", 14 if big else 12, "bold"),
                        relief="flat", cursor="hand2",
                        padx=20 if big else 14, pady=10 if big else 6, bd=0)

    # ── CSV ───────────────────────────────────────────────────────────────────
    def _load_csv(self):
        path = filedialog.askopenfilename(
            title="CSV wählen", filetypes=[("CSV","*.csv"),("Alle","*.*")])
        if not path: return
        try:
            self.recipients = []
            with open(path, newline="", encoding="utf-8-sig") as f:
                for i, row in enumerate(csv.reader(f)):
                    if i == 0: continue
                    if len(row) >= 2 and "@" in row[1]:
                        self.recipients.append((row[0].strip(), row[1].strip()))
            self._refresh_rec()
            self._log(f"✓ {len(self.recipients)} Empfänger geladen", SUCCESS)
        except Exception as e:
            messagebox.showerror("Fehler", str(e))

    def _clear_rec(self):
        self.recipients = []; self._refresh_rec()

    def _refresh_rec(self):
        for i in self.tree.get_children(): self.tree.delete(i)
        for i,(n,e) in enumerate(self.recipients):
            self.tree.insert("","end", values=(i+1,n,e))
        self.rec_lbl.config(
            text=f"{len(self.recipients)} Empfänger geladen",
            fg=ACCENT if self.recipients else MUTED)

    def _on_tree_rightclick(self, event):
        row = self.tree.identify_row(event.y)
        if not row:
            return
        self.tree.selection_set(row)
        menu = tk.Menu(self, tearoff=0)
        menu.add_command(label="❌  Empfänger entfernen",
                        command=lambda: self._remove_recipient(row))
        menu.tk_popup(event.x_root, event.y_root)

    def _remove_recipient(self, row):
        idx = self.tree.index(row)
        self.recipients.pop(idx)
        self._refresh_rec()
        self._log(f"✓ Empfänger entfernt", WARN)
    # ── Anhänge ───────────────────────────────────────────────────────────────
    def _pick_attach(self):
        paths = filedialog.askopenfilenames(title="Anhänge auswählen")
        for p in paths:
            if p and p not in self.attachments: self.attachments.append(p)
        self._refresh_att()

    def _clear_attachments(self):
        self.attachments = []; self._refresh_att()

    def _remove_attachment(self, path):
        if path in self.attachments: self.attachments.remove(path)
        self._refresh_att()

    def _refresh_att(self):
        for w in self.attach_frame.winfo_children(): w.destroy()
        for path in self.attachments:
            row = tk.Frame(self.attach_frame, bg=SURFACE2,
                           highlightthickness=1, highlightbackground=BORDER)
            row.pack(fill="x", pady=2)
            tk.Label(row, text=f"📎  {os.path.basename(path)}",
                     font=("Helvetica",11), bg=SURFACE2, fg=ACCENT,
                     padx=10, pady=5).pack(side="left")
            tk.Button(row, text="✕", command=lambda p=path: self._remove_attachment(p),
                      bg=SURFACE2, fg=MUTED, activebackground=SURFACE2,
                      activeforeground=ERROR, font=("Helvetica",11),
                      relief="flat", cursor="hand2", bd=0).pack(side="right", padx=8)
        count = len(self.attachments)
        self.attach_lbl.config(
            text=f"{count} Anhang/Anhänge" if count else "Keine Anhänge",
            fg=ACCENT if count else MUTED)

    # ── Senden ────────────────────────────────────────────────────────────────
    def _start(self):
        if not self.recipients:
            messagebox.showwarning("Kein Empfänger","Bitte CSV laden."); return
        if not self.subject_var.get().strip():
            messagebox.showwarning("Kein Betreff","Bitte Betreff eingeben."); return
        if not self.body.get("1.0","end").strip():
            messagebox.showwarning("Kein Text","Bitte Text eingeben."); return
        threading.Thread(target=self._send_all, daemon=True).start()

    def _send_all(self):
        total    = len(self.recipients)
        subject  = self.subject_var.get().strip()
        body_tpl = self.body.get("1.0","end").strip()
        attach   = self.attachments
        display  = self.display_only.get()
        ok_cnt, fail = 0, 0

        outlook = None
        if IS_WIN:
            try:
                import win32com.client
                outlook = win32com.client.Dispatch("Outlook.Application")
            except Exception as e:
                self._log(f"✗ Outlook Fehler: {e}", ERROR); return

        for i,(name,email) in enumerate(self.recipients):
            self.prog.set(int(i/total*100))
            self.stat.config(text=f"Sende {i+1}/{total}: {email}")
            body = body_tpl.replace("{Name}",name).replace("{Email}",email)
            try:
                if IS_WIN:   send_mail_win(outlook, email, subject, body, attach, display)
                elif IS_MAC: send_mail_mac(email, subject, body, attach, display)
                ok_cnt += 1; self._log(f"✓ {name} <{email}>", SUCCESS)
            except Exception as e:
                fail += 1; self._log(f"✗ {name}: {e}", ERROR)

        self.prog.set(100)
        action = "geöffnet" if display else "gesendet"
        self.stat.config(text=f"Fertig! {ok_cnt} {action}, {fail} Fehler",
                         fg=SUCCESS if not fail else ERROR)
        self._log(f"\n── {ok_cnt} {action} · {fail} Fehler ──", SUCCESS if not fail else WARN)
        messagebox.showinfo("Fertig", f"{ok_cnt} Mails {action}!\n{fail} Fehler.")

    def _log(self, msg, color=None):
        self.log_box.configure(state="normal")
        self.log_box.insert("end", msg+"\n")
        if color:
            s=self.log_box.index("end-2l linestart"); e=self.log_box.index("end-1c")
            t=f"c{color.replace('#','')}"; self.log_box.tag_config(t,foreground=color)
            self.log_box.tag_add(t,s,e)
        self.log_box.see("end"); self.log_box.configure(state="disabled")


if __name__ == "__main__":
    app = MassenMailApp()
    app.mainloop()
