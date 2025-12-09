import os
import re
import pdfplumber
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from datetime import datetime

TEMPLATE_FURNIZORI = {
    "Orange": {
        "invoice": r'factura\s+nr\.\s*(?:ro)?([a-z0-9\-]{8,})',
        "date": r'data\s+facturii[:\s]*\(?(\d{1,2})[\/\.\-](\d{1,2})[\/\.\-](\d{4})',
        "total": r'total\s+fara\s+tva.*?(\d+(?:[.,]\d{1,2}))|total\s+de\s+plata.*?(\d+(?:[.,]\d{1,2}))'
    },
    "Vodafone": {
        "invoice": r'numar\s+factura[:\s]*([a-z0-9]{10,})',
        "date": r'data\s+emiterii[:\s]*(\d{1,2})[\/\.\-](\d{1,2})[\/\.\-](\d{4})',
        "total": r'total\s+de\s+plata.*?(\d+(?:[.,]\d{2}))'
    },
    "Digi": {
        "invoice": r'factura\s+nr\.\s*(\d{8,})',
        "date": r'(\d{1,2})\s+(ianuarie|februarie|martie|aprilie|mai|iunie|iulie|august|septembrie|octombrie|noiembrie|decembrie)\s+(\d{4})',
        "total": r'total\s+factura.*?(\d+(?:[.,]\d{2}))'
    },
    "Enel": {
        "invoice": r'factura\s+nr\.\s*(e\d{10,})',
        "date": r'perioada:\s*(\d{1,2})\s*-\s*(\d{1,2})\s*[a-z]*\s*(\d{4})',
        "total": r'total\s+de\s+plata.*?(\d+(?:[.,]\d{2}))'
    },
    "RADET": {
        "invoice": r'nr\.\s*factura[:\s]*(\d{6,})',
        "date": r'\s*(\d{1,2})[\/\.\-](\d{1,2})[\/\.\-](\d{4})',
        "total": r'total\s+factur[ăa].*?(\d+(?:[.,]\d{2}))'
    }
}

LUNI = {m:str(i).zfill(2) for i,m in enumerate(["ianuarie","februarie","martie","aprilie","mai","iunie","iulie","august","septembrie","octombrie","noiembrie","decembrie"],1)}

def detect_provider(text):
    t = text.lower()
    if "orange" in t: return "Orange"
    if "vodafone" in t: return "Vodafone"
    if "digi" in t or "rcs&rs" in t: return "Digi"
    if "enel" in t: return "Enel"
    if "raDET" in t or "termo" in t: return "RADET"
    return "Alții"

def extract_with_template(text, provider):
    if provider not in TEMPLATE_FURNIZORI:
        return {"Factura": "N/A", "Data": "N/A", "Total (RON)": "N/A"}
    tpl = TEMPLATE_FURNIZORI[provider]
    result = {}
    inv_match = re.search(tpl["invoice"], text, re.IGNORECASE)
    result["Factura"] = inv_match.group(1).strip() if inv_match else "N/A"
    date_match = re.search(tpl["date"], text, re.IGNORECASE)
    if date_match:
        groups = date_match.groups()
        if provider == "Digi" and len(groups) == 3:
            zi, luna_text, an = groups
            luna = LUNI.get(luna_text.lower(), "01")
            try:
                dt = datetime(int(an), int(luna), int(zi))
                result["Data"] = dt.strftime("%d.%m.%Y")
            except:
                result["Data"] = "N/A"
        elif len(groups) >= 3:
            zi, luna, an = groups[:3]
            try:
                dt = datetime(int(an), int(luna), int(zi))
                result["Data"] = dt.strftime("%d.%m.%Y")
            except:
                result["Data"] = "N/A"
        else:
            result["Data"] = "N/A"
    else:
        result["Data"] = "N/A"
    total_match = re.search(tpl["total"], text, re.IGNORECASE)
    if total_match:
        total_val = next((g for g in total_match.groups() if g), None)
        if total_val:
            result["Total (RON)"] = total_val.replace(",", ".")
        else:
            result["Total (RON)"] = "N/A"
    else:
        result["Total (RON)"] = "N/A"
    return result

def process_folder(folder_path, progress_var, status_label):
    if not os.path.exists(folder_path):
        messagebox.showerror("Eroare", "Folderul nu există!")
        return
    pdf_files = [f for f in os.listdir(folder_path) if f.lower().endswith('.pdf')]
    if not pdf_files:
        messagebox.showwarning("Atenție", "Niciun fișier PDF găsit.")
        return
    results = []
    total = len(pdf_files)
    for i, filename in enumerate(pdf_files, 1):
        filepath = os.path.join(folder_path, filename)
        status_label.config(text=f"Procesez: {filename}")
        progress_var.set(int(i / total * 100))
        root.update_idletasks()
        try:
            with pdfplumber.open(filepath) as pdf:
                full_text = ""
                for page in pdf.pages[:2]:
                    full_text += (page.extract_text() or "")
                if not full_text.strip():
                    continue
                provider = detect_provider(full_text)
                data = extract_with_template(full_text, provider)
                data["Furnizor"] = provider
                data["Fisier"] = filename
                results.append(data)
        except Exception as e:
            pass
    if results:
        df = pd.DataFrame(results)
        output_name = os.path.join(folder_path, "facturi_extrase")
        df.to_excel(output_name + ".xlsx", index=False)
        df.to_csv(output_name + ".csv", index=False, encoding='utf-8-sig')
        messagebox.showinfo("Gata!", f"✅ Salvat:\n{output_name}.xlsx\n{output_name}.csv")
    else:
        messagebox.showwarning("Atenție", "Nu s-au extras date.")
    progress_var.set(0)
    status_label.config(text="Gata.")

def browse_folder():
    folder = filedialog.askdirectory()
    if folder:
        folder_var.set(folder)

def start_extraction():
    folder = folder_var.get()
    if not folder or not os.path.isdir(folder):
        messagebox.showerror("Eroare", "Selectează un folder valid!")
        return
    process_folder(folder, progress_var, status_label)

root = tk.Tk()
root.title("Extractor Facturi PDF – România")
root.geometry("500x250")
root.resizable(False, False)
folder_var = tk.StringVar()
progress_var = tk.IntVar()
tk.Label(root, text="Extractor 100% offline pentru facturi românești", font=("Arial", 12, "bold")).pack(pady=10)
tk.Label(root, text="Selectează folderul cu facturile PDF:").pack()
frame = tk.Frame(root)
frame.pack(pady=5)
tk.Entry(frame, textvariable=folder_var, width=50, state="readonly").pack(side="left", padx=(0,5))
tk.Button(frame, text="Caută...", command=browse_folder).pack(side="left")
tk.Button(root, text="Extrage datele", command=start_extraction, bg="#4CAF50", fg="white", height=2).pack(pady=15)
status_label = tk.Label(root, text="Pregătit.", fg="gray")
status_label.pack()
ttk.Progressbar(root, variable=progress_var, maximum=100).pack(fill="x", padx=30)
tk.Label(root, text="🔒 Datele rămân pe calculatorul tău. Niciun fișier nu este trimis online.", fg="gray", font=("Arial", 8)).pack(pady=10)
root.mainloop()
