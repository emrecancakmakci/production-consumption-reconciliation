import pandas as pd
from tkinter import Tk, Label, Button, filedialog, messagebox


def dosya_sec():
    global giris_yolu
    giris_yolu = filedialog.askopenfilename(
        title="Excel dosyasını seçin",
        filetypes=[("Excel Dosyası", "*.xlsx *.xls")]
    )
    if giris_yolu:
        label_giris.config(text=f"Seçilen Dosya: {giris_yolu.split('/')[-1]}")

def cikti_yolu_sec():
    global cikti_yolu
    cikti_yolu = filedialog.asksaveasfilename(
        title="Çıktı dosyasını kaydet",
        defaultextension=".xlsx",
        filetypes=[("Excel Dosyası", "*.xlsx")]
    )
    if cikti_yolu:
        label_cikti.config(text=f"Kaydedilecek Dosya: {cikti_yolu.split('/')[-1]}")


def islemi_baslat():
    try:

        tesellum = pd.read_excel(giris_yolu, sheet_name="Z01")
        tuketim = pd.read_excel(giris_yolu, sheet_name="261")

        carpanlar = {
            "04268-00": 6,
            "04364-08": 96,
            "04207-08": 6,
            "04365-09": 96,
            "04686-02": 4,
            "04253-06": 6,
            "04417-05": 8,
            "04681-04": 12,
            "04685-08": 24,
            "04329-08": 4,
            "04329-09": 4,
            "04344-04": 12,
            "04347-04": 12,
            "04356-09": 4,
            "04358-07": 12,
            "04685-09": 24,
            "04355-02": 36
        }

        tesellum["Adet Miktar"]=tesellum["Miktar"]*tesellum["Malzeme"].map(carpanlar)


        tuketim = tuketim[["Malzeme", "Malzeme kısa metni", "Miktar", "Sipariş"]]
        tesellum = tesellum[["Malzeme", "Malzeme kısa metni", "Adet Miktar", "Sipariş"]]



        tuketim_gruplama = tuketim.groupby(
            ["Sipariş", "Malzeme", "Malzeme kısa metni"]
        )["Miktar"].sum()


        tesellum_gruplama = tesellum.groupby(
            ["Sipariş", "Malzeme", "Malzeme kısa metni"]
        )["Adet Miktar"].sum()


        with pd.ExcelWriter(cikti_yolu, engine="openpyxl") as writer:
            tesellum_gruplama.to_excel(writer, sheet_name="Tesellüm")
            tuketim_gruplama.to_excel(writer, sheet_name="Tüketim")

        messagebox.showinfo("Successful ", "The process is complete and the file has been saved.")
    except Exception as e:
        messagebox.showerror("Error " , f"Something went wrong:\n{e}")

root = Tk()
root.title("Delivery and consumption comparison Excell")
root.geometry("500x300")

Label(root, text="Delivery Data Excell:", font=("Arial", 11)).pack(pady=5)
Button(root, text="Select File", command=dosya_sec, width=20).pack()
label_giris = Label(root, text="File has not yet been selected. ", fg="gray")
label_giris.pack(pady=5)

Label(root, text="Select the location of output file:", font=("Arial", 11)).pack(pady=5)
Button(root, text="Select a directory to save ", command=cikti_yolu_sec, width=20).pack()
label_cikti = Label(root, text="Saved directory has not yet been selected. ", fg="gray")
label_cikti.pack(pady=5)

Button(root, text="Create", command=islemi_baslat, bg="white", fg="black", width=20, height=2).pack(pady=15)

root.mainloop()
