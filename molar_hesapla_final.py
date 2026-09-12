"""
Molar Kutle Hesaplayici
------------------------
Kimyasal formul girildiginde (orn: H2O, C6H12O6, Ca(OH)2, Fe2(SO4)3)
118 elementin kutlelerini iceren excel dosyasindan veri cekerek
molar kutleyi hesaplar.

Kullanim:
    python molar_kutle.py
    (formul soracak, "q" yazinca cikar)

Excel dosyasi ile ayni klasorde olmali: 118_element.xlsx
Sutunlar: Atomic Number, Symbol, Element, Atomic Mass (g/mol)
"""

import re
import os
import openpyxl


def elementleri_yukle(dosya_yolu="118_element.xlsx"):
    """Excel dosyasindan element sembolu -> atom kutlesi sozlugu olusturur."""
    wb = openpyxl.load_workbook(dosya_yolu)
    ws = wb.active

    elementler = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        atom_no, sembol, isim, kutle = row
        if sembol is None:
            continue
        elementler[sembol] = float(kutle)
    return elementler


def parantezleri_ac(formul):

    parantez_regex = re.compile(r"\(([^()]+)\)(\d*)")

    while "(" in formul:
        def degistir(m):
            ic_kisim = m.group(1)
            carpan = int(m.group(2)) if m.group(2) else 1
            return ic_kisim * carpan

        yeni_formul = parantez_regex.sub(degistir, formul)
        if yeni_formul == formul:
            raise ValueError("Formuldeki parantezler hatali: " + formul)
        formul = yeni_formul

    return formul


def formulu_ayristir(formul):
    
    formul = parantezleri_ac(formul)

    atom_regex = re.compile(r"([A-Z][a-z]?)(\d*)")
    atomlar = {}

    for sembol, adet in atom_regex.findall(formul):
        if sembol == "":
            continue
        adet = int(adet) if adet else 1
        atomlar[sembol] = atomlar.get(sembol, 0) + adet

    return atomlar


def molar_kutle_hesapla(formul, elementler):
    atomlar = formulu_ayristir(formul)

    toplam = 0.0
    detay = []

    for sembol, adet in atomlar.items():
        if sembol not in elementler:
            raise ValueError(f"'{sembol}' elementi excel dosyasinda bulunamadi.")
        birim_kutle = elementler[sembol]
        katki = birim_kutle * adet
        toplam += katki
        detay.append((sembol, adet, birim_kutle, katki))

    return toplam, detay


def main():
    dosya_yolu = os.path.join(os.path.dirname(os.path.abspath(__file__)), "118_element.xlsx")
    elementler = elementleri_yukle(dosya_yolu)
    print(f"{len(elementler)} element yuklendi. Cikmak icin 'q' yazin.\n")

    while True:
        formul = input("Formul girin (orn: H2O, Fe2(SO4)3): ").strip()
        if formul.lower() == "q":
            break
        if not formul:
            continue

        try:
            toplam, detay = molar_kutle_hesapla(formul, elementler)
        except ValueError as hata:
            print(f"Hata: {hata}\n")
            continue

        print(f"\n{formul} formulunun molar kutlesi:")
        for sembol, adet, birim_kutle, katki in detay:
            print(f"  {sembol} x {adet} = {birim_kutle} x {adet} = {katki:.3f} g/mol")
        print(f"  -> Toplam Molar Kutle = {toplam:.3f} g/mol\n")


if __name__ == "__main__":
    main()