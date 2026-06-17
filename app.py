# =========================
# 1. INSTALACJA
# =========================
# Dodano bibliotekę 'staticmap', która bezbłędnie generuje mapy ze współrzędnych
!pip install python-docx beautifulsoup4 lxml requests pillow staticmap

# =========================
# 2. IMPORTY
# =========================
import zipfile
import os
import xml.etree.ElementTree as ET
from bs4 import BeautifulSoup
from docx import Document
from docx.shared import Inches
import requests
from google.colab import files
from PIL import Image
from io import BytesIO

# Importy do nowej, niezawodnej mapy
from staticmap import StaticMap, CircleMarker

# =========================
# 3. WYBÓR PLIKU KMZ
# =========================
print("Wybierz swój plik KMZ z komputera:")
uploaded = files.upload()
KMZ_PATH = list(uploaded.keys())[0]

# =========================
# 4. ROZPAKOWANIE
# =========================
extract_dir = "kmz"
os.makedirs(extract_dir, exist_ok=True)

with zipfile.ZipFile(KMZ_PATH, 'r') as z:
    z.extractall(extract_dir)

# =========================
# 5. SZUKANIE KML
# =========================
kml_file = None
for r, d, f in os.walk(extract_dir):
    for file in f:
        if file.endswith(".kml"):
            kml_file = os.path.join(r, file)

print("Znaleziono KML:", kml_file)

# =========================
# 6. PARSOWANIE KML
# =========================
ns = {'kml': 'http://www.opengis.net/kml/2.2'}

tree = ET.parse(kml_file)
root = tree.getroot()

placemarks = root.findall('.//kml:Placemark', ns)

# =========================
# 7. WORD
# =========================
doc = Document()
doc.add_heading("RAPORT OBSZAROWY DRZEW", 1)

# =========================
# 8. ZDJĘCIA
# =========================
def get_images_for_placemark(soup):
    images = []
    for img in soup.find_all("img"):
        src = img.get("src")
        if src and "cloud_media" in src:
            filename = src.split("/")[-1]
            for r, d, f in os.walk(extract_dir):
                if filename in f:
                    images.append(os.path.join(r, filename))
                    break
    return list(dict.fromkeys(images))

# =========================
# 9. MAPA (POPRAWIONA)
# =========================
def get_map(lat, lon, i):
    try:
        # Tworzymy mapę o wymiarach 800x500 pikseli
        m = StaticMap(800, 500)
        
        # Dodajemy znacznik (czerwoną kropkę) w miejscu drzewa (lon, lat)
        marker = CircleMarker((lon, lat), 'red', 12)
        m.add_marker(marker)
        
        # Generujemy obraz (zoom=17 to idealne przybliżenie na ulicę)
        image = m.render(zoom=17)
        
        # Zapisujemy wygenerowaną mapę do pliku
        path = f"map_{i}.png"
        image.save(path)
        
        return path
    except Exception as e:
        print(f"Błąd generowania mapy dla drzewa {i}: {e}")
        return None

# =========================
# 10. PĘTLA DRZEW
# =========================
for i, pm in enumerate(placemarks, 1):

    name = pm.find('kml:name', ns)
    name = name.text if name is not None else f"Drzewo {i}"

    doc.add_heading(name, 2)

    # ---------------------
    # GPS + MAPA
    # ---------------------
    coords = pm.find('.//kml:coordinates', ns)

    if coords is not None:
        # Parsowanie współrzędnych
        lon, lat = coords.text.strip().split(",")[:2]
        lat, lon = float(lat), float(lon)

        doc.add_paragraph(f"GPS: {lat}, {lon}")

        # Wstawianie mapy do Worda
        map_img = get_map(lat, lon, i)
        if map_img:
            doc.add_picture(map_img, width=Inches(5))
        else:
            doc.add_paragraph("Błąd wczytywania mapy.")

    # ---------------------
    # OPIS + TABELA + ZDJĘCIA
    # ---------------------
    desc = pm.find('kml:description', ns)

    if desc is not None:
        soup = BeautifulSoup(desc.text, "html.parser")

        pre = soup.find("pre")
        if pre:
            doc.add_paragraph("Opis: " + pre.text)

        table = soup.find("table")
        if table:
            t = doc.add_table(rows=1, cols=2)
            t.style = "Table Grid"
            t.rows[0].cells[0].text = "Parametr"
            t.rows[0].cells[1].text = "Wartość"

            for row in table.find_all("tr"):
                cols = row.find_all("td")
                if len(cols) == 2:
                    r = t.add_row().cells
                    r[0].text = cols[0].text.strip()
                    r[1].text = cols[1].text.strip()

        # ZDJĘCIA
        doc.add_paragraph("Zdjęcia:")

        images = get_images_for_placemark(soup)

        if images:
            for img_path in images:
                try:
                    doc.add_picture(img_path, width=Inches(4))
                except:
                    doc.add_paragraph("Błąd pliku zdjęcia")
        else:
            doc.add_paragraph("Brak zdjęć dołączonych do tego punktu")

    # Dodaj nową stronę dla każdego kolejnego drzewa
    doc.add_page_break()

# =========================
# 11. ZAPIS
# =========================
output_file = "raport_drzew.docx"
doc.save(output_file)
print("Gotowe! Zapisano plik Word.")

# =========================
# 12. POBRANIE
# =========================
files.download(output_file)