# 📧 Massen-Mail Tool

Outlook Massen-Mail Tool mit Anhang – läuft auf Mac (Apple Silicon & Intel) und Windows.

---

## 🍎 Mac – Einmalig einrichten

```bash
bash install_mac.sh
```

Das Script installiert alles automatisch (Homebrew, Python, tkinter) und baut die App.

**Danach:** `dist/MassenMail.app` per Doppelklick starten.

> ⚠️ Outlook muss geöffnet sein!

---

## 🪟 Windows – EXE herunterladen

1. Oben auf **Actions** klicken
2. Neuesten Build **„Build Windows EXE"** öffnen
3. Unter **Artifacts** → **MassenMail-Windows** herunterladen
4. ZIP entpacken → `MassenMail.exe` starten

---

## 📋 CSV Format

```
Name,Email
Max Mustermann,max@beispiel.ch
Anna Schmidt,anna@beispiel.ch
```

## 🔧 Platzhalter im Text

- `{Name}` → wird durch den Namen ersetzt
- `{Email}` → wird durch die E-Mail ersetzt
