import tkinter as tk
from tkinter import ttk, messagebox
import pandas as pd           # pandas = biblioteka za čitanje Excela i rad s podacima
import os                     # os = za provjeru postoji li datoteka


EXCEL_DATOTEKA = "auti.xlsx"

boje_goriva = {
    "Benzin":  "#27ae60",
    "Diesel":  "#7f8c8d",
    "Elektro": "#5627ae",
    "Hibrid":  "#2980b9",
    
}


def ucitaj_aute():
    if not os.path.exists(EXCEL_DATOTEKA):
        messagebox.showerror(
            "Greška",
            f"Datoteka '{EXCEL_DATOTEKA}' nije pronađena!\n"
            f"Stavi auti.xlsx u isti folder kao ovaj program."
        )
        return []

    df = pd.read_excel(EXCEL_DATOTEKA)

    auti = []
    for _, red in df.iterrows():   
        auti.append({
            "naziv":  str(red["Naziv"]),
            "godina": int(red["Godina"]),
            "gorivo": str(red["Gorivo"]),
            "cijena": int(red["Cijena (EUR)"]),
            "snaga":  int(red["Snaga (KS)"]),
            "km":     int(red["Kilometri"]),
            "ocjena": float(red["Ocjena"]),
        })

    return auti

class Autokuca:
    def __init__(self, prozor):
        self.prozor = prozor
        self.prozor.title("Auto Kuća 2026")
        self.prozor.geometry("850x600")
        self.prozor.configure(bg="#f0f2f5")
        self.prozor.resizable(True, True)

        self.odabrani_auto = None
        self.filter_gorivo = "Sve"

        # Učitaj aute iz Excela pri pokretanju
        self.svi_auti = ucitaj_aute()

        self.napravi_zaglavlje()
        self.napravi_lijevi_panel()
        self.napravi_desni_panel()
        self.popuni_listu()


    def napravi_zaglavlje(self):
        zaglavlje = tk.Frame(self.prozor, bg="#1a1a2e", height=60)
        zaglavlje.pack(fill="x")
        zaglavlje.pack_propagate(False)

        tk.Label(
            zaglavlje,
            text="  AutoKuca 2026",
            font=("Helvetica", 18, "bold"),
            fg="white", bg="#1a1a2e"
        ).pack(side="left", pady=12)

 

        tk.Label(
            zaglavlje,
            text="Klikni auto za detalje  ",
            font=("Helvetica", 10),
            fg="#aaaacc", bg="#1a1a2e"
        ).pack(side="right", pady=12)


    def napravi_lijevi_panel(self):
        lijevi = tk.Frame(self.prozor, bg="#f0f2f5", width=320)
        lijevi.pack(side="left", fill="y", padx=10, pady=10)
        lijevi.pack_propagate(False)

        tk.Label(lijevi, text="Filtriraj po gorivu:",
                 font=("Helvetica", 10, "bold"),
                 bg="#f0f2f5", fg="#333").pack(anchor="w", pady=(5, 3))

        red_gumba = tk.Frame(lijevi, bg="#f0f2f5")
        red_gumba.pack(fill="x", pady=(0, 8))

        for gorivo in ["Sve", "Benzin", "Diesel", "Elektro", "Hibrid"]:
            boja = boje_goriva.get(gorivo, "#555")
            tk.Button(
                red_gumba,
                text=gorivo,
                font=("Helvetica", 8, "bold"),
                bg=boja if gorivo != "Sve" else "#555",
                fg="white",
                relief="flat",
                padx=6, pady=3,
                cursor="hand2",
                command=lambda g=gorivo: self.filtriraj(g)
            ).pack(side="left", padx=2)

        # Pokazuje iz koje datoteke čitamo
        tk.Label(lijevi, text=f"Baza: {EXCEL_DATOTEKA}",
                 font=("Helvetica", 8), fg="#888",
                 bg="#f0f2f5").pack(anchor="w", pady=(0, 5))

        tk.Label(lijevi, text="Dostupni automobili:",
                 font=("Helvetica", 10, "bold"),
                 bg="#f0f2f5", fg="#333").pack(anchor="w", pady=(5, 3))

        okvir_liste = tk.Frame(lijevi, bg="#f0f2f5")
        okvir_liste.pack(fill="both", expand=True)

        scrollbar = tk.Scrollbar(okvir_liste)
        scrollbar.pack(side="right", fill="y")

        self.lista = tk.Listbox(
            okvir_liste,
            font=("Courier", 10),
            selectbackground="#1a1a2e",
            selectforeground="white",
            activestyle="none",
            yscrollcommand=scrollbar.set,
            relief="flat",
            bd=1,
            height=20
        )
        self.lista.pack(side="left", fill="both", expand=True)
        scrollbar.config(command=self.lista.yview)
        self.lista.bind("<<ListboxSelect>>", self.odabir_auta)


    def napravi_desni_panel(self):
        desni = tk.Frame(self.prozor, bg="white", relief="flat", bd=1)
        desni.pack(side="right", fill="both", expand=True, padx=(0, 10), pady=10)

        tk.Label(desni, text="Detalji vozila",
                 font=("Helvetica", 13, "bold"),
                 bg="white", fg="#1a1a2e").pack(pady=(20, 5))

        tk.Label(desni, text="Odaberi auto iz liste",
                 font=("Helvetica", 10), fg="#aaa", bg="white").pack()

        ttk.Separator(desni, orient="horizontal").pack(fill="x", padx=20, pady=15)

        self.lbl_naziv = tk.Label(desni, text="—",
                                  font=("Helvetica", 20, "bold"),
                                  bg="white", fg="#1a1a2e")
        self.lbl_naziv.pack()

        self.lbl_gorivo = tk.Label(desni, text="",
                                   font=("Helvetica", 11, "bold"),
                                   bg="white")
        self.lbl_gorivo.pack(pady=3)

        ttk.Separator(desni, orient="horizontal").pack(fill="x", padx=20, pady=15)

        mreza = tk.Frame(desni, bg="white")
        mreza.pack(padx=20, pady=5, fill="x")

        self.stat_labeli = {}
        podaci_kartica = [
            ("Cijena",    "cijena",  0, 0),
            ("Kilometri", "km",      0, 1),
            ("Snaga",     "snaga",   1, 0),
            ("Ocjena",    "ocjena",  1, 1),
            
        ]

        for naziv, kljuc, red, stupac in podaci_kartica:
            kartica = tk.Frame(mreza, bg="#f0f2f5", relief="flat", bd=1)
            kartica.grid(row=red, column=stupac, padx=8, pady=8, sticky="nsew")

            tk.Label(kartica, text=naziv,
                     font=("Helvetica", 9), fg="#888",
                     bg="#f0f2f5").pack(pady=(10, 2))

            lbl = tk.Label(kartica, text="—",
                           font=("Helvetica", 16, "bold"),
                           fg="#1a1a2e", bg="#f0f2f5")
            lbl.pack(pady=(0, 10))
            self.stat_labeli[kljuc] = lbl

        mreza.columnconfigure(0, weight=1)
        mreza.columnconfigure(1, weight=1)

        ttk.Separator(desni, orient="horizontal").pack(fill="x", padx=20, pady=15)

        self.canvas_traka = tk.Canvas(desni, height=20,
                                      bg="white", highlightthickness=0)
        self.canvas_traka.pack(fill="x", padx=30, pady=8)

        self.gumb_kupi = tk.Button(
            desni,
            text="Kontaktiraj prodavača",
            font=("Helvetica", 11, "bold"),
            bg="#1a1a2e", fg="white",
            relief="flat", padx=20, pady=10,
            cursor="hand2",
            state="disabled",
            command=self.kontakt
        )
        self.gumb_kupi.pack(pady=20)


    def popuni_listu(self):
        self.lista.delete(0, "end")

        if self.filter_gorivo == "Sve":
            filtrirani = self.svi_auti
        else:
            filtrirani = [a for a in self.svi_auti if a["gorivo"] == self.filter_gorivo]

        self.filtrirani_auti = filtrirani

        for auto in filtrirani:
            tekst = f"{auto['naziv']:<22} {auto['cijena']:>6,} €"

            self.lista.insert("end", tekst)


    def filtriraj(self, gorivo):
        self.filter_gorivo = gorivo
        self.popuni_listu()
        self.lbl_naziv.config(text="—")
        self.lbl_gorivo.config(text="")
        for lbl in self.stat_labeli.values():
            lbl.config(text="—")
        self.canvas_traka.delete("all")
        self.gumb_kupi.config(state="disabled")



    def odabir_auta(self, event):
        odabir = self.lista.curselection()
        if not odabir:
            return

        indeks = odabir[0]
        auto = self.filtrirani_auti[indeks]
        self.odabrani_auto = auto

        self.lbl_naziv.config(text=auto["naziv"])
        boja = boje_goriva.get(auto["gorivo"], "#333")
        self.lbl_gorivo.config(text=auto["gorivo"], fg=boja)

        self.stat_labeli["cijena"].config(text=f"{auto['cijena']:,} €")
        self.stat_labeli["km"].config(text=f"{auto['km']:,} km")
        self.stat_labeli["snaga"].config(text=f"{auto['snaga']} KS")
        self.stat_labeli["ocjena"].config(text=f"{auto['ocjena']} / 10")

        self.canvas_traka.delete("all")
        sirina = self.canvas_traka.winfo_width()
        if sirina < 10:
            sirina = 400

        self.canvas_traka.create_rectangle(0, 4, sirina, 16, fill="#e0e0e0", outline="")
        popunjenost = (auto["ocjena"] / 10) * sirina
        boja_trake = "#27ae60" if auto["ocjena"] >= 9 else "#e67e22"
        self.canvas_traka.create_rectangle(0, 4, popunjenost, 16, fill=boja_trake, outline="")
        self.canvas_traka.create_text(sirina / 2, 10,
                                      text=f"{auto['ocjena']}/10",
                                      font=("Helvetica", 8, "bold"), fill="white")

        self.gumb_kupi.config(state="normal")


    def kontakt(self):
        if self.odabrani_auto:
            auto = self.odabrani_auto
            messagebox.showinfo(
                "Kontakt",
                f"Hvala na interesu za:\n\n"
                f"  {auto['naziv']} ({auto['godina']})\n"
                f"  Cijena: {auto['cijena']:,} €\n\n"
                f"Naš prodavač će Vas kontaktirati!"
            )



if __name__ == "__main__":
    prozor = tk.Tk()
    app = Autokuca(prozor)
    prozor.mainloop()
