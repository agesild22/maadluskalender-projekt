import os
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox


def kaivita():
    def vali_fail():
        # faili valimise aken arhiivi Exceli jaoks
        tee = filedialog.askopenfilename(title="Vali arhiivi Exceli fail", filetypes=[("Excel", "*.xlsx")])
        if tee:
            faili_sisestus.delete(0, tk.END)
            faili_sisestus.insert(0, tee)

    def loe_sisend(vaja_arhiivi=True):
        # kontrollib sisestatud andmeid; tagastab (aasta, arhiivi fail, väljundfail) või None
        aasta = aasta_sisestus.get().strip()
        faili_nimi = faili_sisestus.get().strip()

        if not aasta.isdigit() or len(aasta) != 4:
            messagebox.showerror("Viga", "Sisesta aasta neljakohalise arvuna.")
            return None

        if vaja_arhiivi and not faili_nimi:
            messagebox.showerror("Viga", "Sisesta Exceli faili nimi.")
            return None

        valja = valja_sisestus.get().strip()
        if not valja:   # vaikimisi nimi: EML-kalender-<aasta>.xlsx arhiivifaili kausta
            valja = os.path.join(os.path.dirname(faili_nimi), f"EML-kalender-{aasta}.xlsx")
        return int(aasta), faili_nimi, valja

    def kinnita():
        # koostab kalendri ja salvestab selle Excelisse
        sisend = loe_sisend()
        if not sisend:
            return
        aasta, arhiiv, valja = sisend
        from kalender_excelisse import koosta_kalender   # imporditakse siin, et aken avaneks kiiresti
        try:
            tulemus = koosta_kalender(aasta, arhiiv, valja)
        except Exception as viga:
            messagebox.showerror("Viga", str(viga))
            return

        sonum = (f"Kalender salvestatud: {tulemus['fail']}\n\n"
                 f"UWW sündmusi: {tulemus['uww']} (allikas: {tulemus['uww_allikas']})\n"
                 f"Eesti sündmusi: {tulemus['eesti']} (pakutud kuupäevaga {tulemus['pakutud']}, "
                 f"kuupäevata {tulemus['kuupaevata']})")
        if tulemus["korduvad"]:
            sonum += "\n\nEemaldatud korduvad sündmused: " + ", ".join(tulemus["korduvad"])
        messagebox.showinfo("Valmis", sonum)

    def salvesta():
        # loeb muudetud kalendri Excelist tagasi ja uuendab arhiivi
        sisend = loe_sisend(vaja_arhiivi=False)
        if not sisend:
            return
        aasta, _, valja = sisend
        from kalender_excelisse import salvesta_muudatused
        try:
            arv = salvesta_muudatused(valja, aasta)
        except Exception as viga:   # nt fail on Excelis lahti
            messagebox.showerror("Viga", str(viga))
            return
        messagebox.showinfo("Valmis", f"Arhiivi salvestati {arv} sündmust aastast {aasta}.")

    aken = tk.Tk()
    aken.title("Maadluskalender")
    aken.geometry("460x330")
    aken.resizable(False, False)

    tk.Label(aken, text="Aasta:").pack(anchor="w", padx=20, pady=(20, 5))
    aasta_sisestus = tk.Entry(aken)
    aasta_sisestus.insert(0, str(datetime.now().year + 1))
    aasta_sisestus.pack(fill="x", padx=20)

    tk.Label(aken, text="Arhiivi Exceli faili nimi (eelmise aasta kalender):").pack(anchor="w", padx=20, pady=(12, 5))
    rida = tk.Frame(aken)
    rida.pack(fill="x", padx=20)
    faili_sisestus = tk.Entry(rida)
    faili_sisestus.pack(side="left", fill="x", expand=True)
    tk.Button(rida, text="Vali...", command=vali_fail).pack(side="left", padx=(5, 0))

    tk.Label(aken, text="Uue kalendri faili nimi (tühjaks jätmisel EML-kalender-<aasta>.xlsx):").pack(
        anchor="w", padx=20, pady=(12, 5))
    valja_sisestus = tk.Entry(aken)
    valja_sisestus.pack(fill="x", padx=20)

    tk.Button(aken, text="Koosta kalender", command=kinnita).pack(pady=(18, 5))
    tk.Button(aken, text="Salvesta muudatused arhiivi", command=salvesta).pack()

    aken.mainloop()


if __name__ == "__main__":
    kaivita()
