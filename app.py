import base64
from io import BytesIO
import re
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
from PIL import Image as PILImage
import PyPDF2
import streamlit as st

st.set_page_config(
    page_title="Certus - PDF Import Tool", page_icon="🚂", layout="wide"
)


def is_geldig_uic_nummer(wagon_12cijfers: str) -> bool:
  if not wagon_12cijfers.isdigit() or len(wagon_12cijfers) != 12:
    return False
  digits = [int(d) for d in wagon_12cijfers]
  weights = [2, 1, 2, 1, 2, 1, 2, 1, 2, 1, 2]
  total_sum = sum(
      (d * w // 10) + (d * w % 10) for d, w in zip(digits[:11], weights)
  )
  berekend_controlecijfer = (10 - (total_sum % 10)) % 10
  return berekend_controlecijfer == digits[11]


def parse_eu_getal(val, is_duizendtal_punt: bool = False) -> float:
  if pd.isna(val):
    return 0.0
  s = str(val).strip().replace(" ", "")
  if not s:
    return 0.0
  if "." in s and "," in s:
    s = s.replace(".", "").replace(",", ".")
  elif "," in s:
    s = s.replace(",", ".")
  elif "." in s and is_duizendtal_punt:
    if re.match(r"^\d{1,3}(\.\d{3})+$", s):
      s = s.replace(".", "")
  try:
    return float(s)
  except ValueError:
    return 0.0


def safe_float(val) -> float:
  num = pd.to_numeric(val, errors="coerce")
  return 0.0 if pd.isna(num) else float(num)


def map_container_iso_type(cont_type_raw: str, cont_code_raw: str) -> str:
  t_up = str(cont_type_raw).upper()
  c_up = str(cont_code_raw).strip().upper()
  if re.match(r"^[234][025][A-Z0-9]{2}$", c_up):
    return c_up
  if "45" in t_up:
    return "45G1"
  if "40" in t_up:
    return "45G1" if ("HIGH" in t_up or "HC" in t_up) else "42G1"
  if "30" in t_up:
    return "32G1"
  if "20" in t_up:
    return "25G1" if ("HIGH" in t_up or "HC" in t_up) else "22G1"
  return c_up if c_up else "25G1"


def extraheer_dfds_logo_uit_pdf(pdf_file):
  if not pdf_file:
    return None
  try:
    pdf_file.seek(0)
    reader = PyPDF2.PdfReader(pdf_file)
    if not reader.pages:
      return None
    page = reader.pages[0]

    jpg_bytes = None
    if hasattr(page, "images"):
      best_size = 0
      for img in page.images:
        if img.name.lower().endswith((".jpg", ".jpeg")) and len(img.data) > best_size:
          jpg_bytes = img.data
          best_size = len(img.data)

    if not jpg_bytes and "/Resources" in page and "/XObject" in page["/Resources"]:
      xobj = page["/Resources"]["/XObject"].get_object()
      best_size = 0
      for obj_name in xobj:
        obj = xobj[obj_name].get_object()
        if obj.get("/Subtype") == "/Image" and "DCTDecode" in str(obj.get("/Filter", "")):
          raw_data = obj.get_data()
          if len(raw_data) > best_size:
            jpg_bytes = raw_data
            best_size = len(raw_data)

    if not jpg_bytes:
      return None

    im = PILImage.open(BytesIO(jpg_bytes))
    w, h = im.size
    crop_box = (int(w * 0.38), int(h * 0.03), int(w * 0.63), int(h * 0.082))
    logo_crop = im.crop(crop_box)

    out_buf = BytesIO()
    logo_crop.save(out_buf, format="PNG")
    out_buf.seek(0)
    return out_buf
  except Exception:
    return None


def speel_certus_animatie():
  if "animatie_gespeeld" not in st.session_state:
    try:
      with open("logo.png", "rb") as f:
        data = f.read()
        b64_logo = base64.b64encode(data).decode("utf-8")

      css_animatie = f"""
            <style>
            #splash-screen {{
                position: fixed;
                top: 0;
                left: 0;
                width: 100vw;
                height: 100vh;
                background-color: #0e1117;
                z-index: 99999;
                display: flex;
                justify-content: center;
                align-items: center;
                animation: fadeOut 1.5s forwards;
                animation-delay: 2s;
                pointer-events: none;
            }}
            #splash-logo {{
                width: 350px;
                animation: moveAndShrink 1.5s forwards;
                animation-delay: 1.5s;
            }}
            @keyframes fadeOut {{
                0% {{ opacity: 1; }}
                100% {{ opacity: 0; visibility: hidden; }}
            }}
            @keyframes moveAndShrink {{
                0% {{ transform: scale(1) translate(0, 0); opacity: 1; }}
                100% {{ transform: scale(0.3) translate(-100vw, -100vh); opacity: 0; }}
            }}
            </style>
            <div id="splash-screen">
                <img id="splash-logo" src="data:image/png;base64,{b64_logo}">
            </div>
            """
      st.markdown(css_animatie, unsafe_allow_html=True)
      st.session_state.animatie_gespeeld = True
    except Exception:
      st.warning("⚠️ Animatie tip: Ik kan 'logo.png' niet vinden.")


speel_certus_animatie()

with st.sidebar:
  try:
    st.image("logo.png", width=180)
  except Exception:
    st.write("🚂 **Certus Rail Solutions**")

  st.markdown("---")
  st.header("📌 Hoe werkt het?")
  st.write("1. **Kies** de juiste bron in het hoofdmenu.")
  st.write("2. **Upload** het gevraagde bestand.")
  st.write("3. **Controleer** (en bewerk evt.) de tabel.")
  st.write("4. **Download** de Excel voor RailCube.")
  st.markdown("---")
  st.caption("Operationele Tool v7.9 - Douglas (17+ wagens) & IVAREM")

headers = [
    "Type\nType\nType",
    "Volgorde van de wagens\nOrdre de wagons\nWagons Order",
    "Goedkeuring materiaal\nApprobation matériel\nApprouval material",
    (
        "Kenteken wagon (12cijfers)\nImmatriculation de wagon (12"
        " chiffres)\nvehicale registration number (12 figures)"
    ),
    "Netto Gewicht\nPoids nette\nNet Weight",
    "Tarra Gewicht\nPoids Tare\nTare Weight",
    "Bruto Gewicht\nPoids Brut\nGross weight",
    "Lengte\nLongueur\nLength",
    "Assen\nEssieux\nAxes",
    "Positie handrem\nPosition du frein\nPosition handbrake",
    "Gewicht handrem\nPoids frein à main\nWeight handbrake",
    (
        "Soort rem (manueel-autom)\nType de frein (manuel-automatique)\nType"
        " brake (manuel-autom)"
    ),
    (
        "Geremd gewicht ledig (ton)\nPoids frein à vide (tonnes)\nBraked weight"
        " empty (ton)"
    ),
    "Omstelgewicht\nPoids pivot\nWeight divider",
    (
        "Geremd gewicht beladen (ton)\nPoids frein à chargé (tonnes)\nBraked"
        " weight loaded (ton)"
    ),
    (
        "Revisiedatum op wagon\nDate de révision du wagon\nRevision"
        " date"
    ),
    "Snelheid\nVitesse\nSpeed",
    "C4\nC4\nC4",
    "D4\nD4\nD4",
    "UN Nummer",
]


def rtb_pdf_naar_railcube(pdf_file):
  wagons = []
  try:
    pdf_file.seek(0)
    reader = PyPDF2.PdfReader(pdf_file)
    text = "".join((p.extract_text() or "") + "\n" for p in reader.pages)

    for line in text.split("\n"):
      match = re.search(
          r"^\s*(\d+?)\s*(\d{2})\s*(\d{2})\s*(\d{4})\s*(\d{3}-\d)\s+([A-Za-z]+)\s+(.*)",
          line,
      )
      if not match:
        continue
      pos = int(match.group(1))
      w_nr = (
          match.group(2)
          + match.group(3)
          + match.group(4)
          + match.group(5).replace("-", "")
      )
      w_type = match.group(6)
      rest_van_regel = match.group(7)

      if not is_geldig_uic_nummer(w_nr):
        continue

      un_match = re.search(r"UN\s*(\d{4})", line)
      un_nr = un_match.group(1) if un_match else ""

      nums = re.findall(r"\d+", rest_van_regel)
      idx_lengte = next(
          (i for i, n in enumerate(nums) if float(n) >= 100), -1
      )
      if idx_lengte != -1 and len(nums) >= idx_lengte + 4:
        lengte_dm = float(nums[idx_lengte])
        tara_val = float(nums[idx_lengte + 1])
        val2 = float(nums[idx_lengte + 2])
        val3 = float(nums[idx_lengte + 3])

        if abs((tara_val + val2) - val3) <= 10:
          tarra_kg, lading_kg, bruto_kg = tara_val, val2, val3
          rem_p_kg = (
              float(nums[idx_lengte + 4])
              if len(nums) > idx_lengte + 4
              else 0.0
          )
        else:
          tarra_kg, bruto_kg = tara_val, val2
          lading_kg = bruto_kg - tarra_kg
          rem_p_kg = val3

        assen_str = str(nums[idx_lengte - 1]) if idx_lengte > 0 else "4"
        assen = int(assen_str[-1])

        wagons.append({
            "Type": w_type,
            "Volgorde": pos,
            "Kenteken": w_nr,
            "Netto": lading_kg / 1000.0,
            "Tarra": tarra_kg / 1000.0,
            "Bruto": bruto_kg / 1000.0,
            "Lengte": lengte_dm / 10.0,
            "Assen": assen,
            "RemP": rem_p_kg / 1000.0,
            "UN": un_nr,
        })
  except Exception as e:
    st.error(f"Fout bij verwerking RTB: {e}")
    return pd.DataFrame()

  if not wagons:
    return pd.DataFrame()

  rows = [
      {
          headers[0]: w["Type"],
          headers[1]: w["Volgorde"],
          headers[3]: w["Kenteken"],
          headers[4]: w["Netto"],
          headers[5]: w["Tarra"],
          headers[6]: w["Bruto"],
          headers[7]: w["Lengte"],
          headers[8]: w["Assen"],
          headers[14]: w["RemP"],
          headers[19]: w["UN"],
      }
      for w in wagons
  ]
  return pd.DataFrame(rows, columns=headers).fillna("")


def nieuwe_wagons_excel_naar_railcube(excel_file):
  try:
    excel_file.seek(0)
    xl = pd.ExcelFile(excel_file, engine="openpyxl")
    df_raw = xl.parse(sheet_name=xl.sheet_names[0], header=None)

    wagons = []
    for _, row in df_raw.iterrows():
      val_col_0 = str(row[0]).strip() if pd.notna(row[0]) else ""
      if val_col_0.isdigit() and pd.notna(row[1]):
        try:
          volgorde = int(val_col_0)
          wagon_clean = "".join(filter(str.isdigit, str(row[1]).strip()))
          if len(wagon_clean) != 12:
            continue

          lengte_dm = (
              float(str(row[2]).replace(",", ".").strip())
              if pd.notna(row[2])
              else 199.0
          )
          netto_q = (
              float(str(row[3]).replace(",", ".").strip())
              if pd.notna(row[3])
              else 0.0
          )
          massa_tot_q = (
              float(str(row[4]).replace(",", ".").strip())
              if pd.notna(row[4])
              else 210.0
          )
          frein_t = (
              float(str(row[5]).replace(",", ".").strip())
              if pd.notna(row[5])
              else 21.0
          )
          handrem_t = (
              float(str(row[7]).replace(",", ".").strip())
              if pd.notna(row[7])
              else 23.0
          )

          netto_ton = netto_q / 10.0
          bruto_ton = massa_tot_q / 10.0
          tarra_ton = bruto_ton - netto_ton
          if tarra_ton <= 0:
            tarra_ton = bruto_ton

          wagons.append({
              "Volgorde": volgorde,
              "Kenteken": wagon_clean,
              "Netto": netto_ton,
              "Tarra": tarra_ton,
              "Bruto": bruto_ton,
              "Lengte": lengte_dm / 10.0,
              "Assen": 4,
              "RemP": frein_t,
              "RemHand": handrem_t,
              "Type": "Wagon",
          })
        except Exception:
          continue

    if not wagons:
      return pd.DataFrame()

    rows = [
        {
            headers[0]: w["Type"],
            headers[1]: w["Volgorde"],
            headers[3]: w["Kenteken"],
            headers[4]: w["Netto"],
            headers[5]: w["Tarra"],
            headers[6]: w["Bruto"],
            headers[7]: w["Lengte"],
            headers[8]: w["Assen"],
            headers[12]: w["RemP"],
            headers[10]: w["RemHand"],
        }
        for w in wagons
    ]
    return pd.DataFrame(rows, columns=headers).fillna("")
  except Exception as e:
    st.error(f"Fout bij verwerking Nieuwe Wagons Excel: {e}")
    return pd.DataFrame()


def douglas_pdf_naar_railcube(pdf_file, un_code):
  wagons = []
  try:
    pdf_file.seek(0)
    reader = PyPDF2.PdfReader(pdf_file)
    full_text = "".join((p.extract_text() or "") + "\n" for p in reader.pages)

    if not un_code:
      if "JET" in full_text.upper() or "SAF" in full_text.upper():
        un_code = "1863"
      elif "DIESEL" in full_text.upper() or "GASOIL" in full_text.upper():
        un_code = "1202"

    cleaned_text = (
        full_text.replace("\xa0", " ")
        .replace("–", "-")
        .replace("—", "-")
        .replace("−", "-")
    )

    volgorde = 1
    for line in cleaned_text.split("\n"):
      line = line.strip()
      if (
          not line
          or "Totals" in line
          or "Wagon-number" in line
          or "Density" in line
          or "dated" in line
      ):
        continue

      # Herken Douglas-wagenregels ongeacht de spatie-indeling van het 12-cijferige wagonnummer
      m_row = re.match(
          r"^\s*\d+\s+\d+\s+\d+\s+(.+?)\s+([CD])\s+([\d,]+)\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)\s*$",
          line,
      )
      if m_row:
        wagon_clean = re.sub(r"\D", "", m_row.group(1))
        if len(wagon_clean) != 12 or not is_geldig_uic_nummer(wagon_clean):
          continue

        mass_vac_str = m_row.group(4).replace(" ", "")
        if "." in mass_vac_str and "," in mass_vac_str:
          loaded_tonnes = float(mass_vac_str.replace(".", "").replace(",", "."))
        else:
          loaded_tonnes = float(mass_vac_str.replace(",", "."))
        if loaded_tonnes > 1000:
          loaded_tonnes /= 1000.0

        wagons.append({
            "Type": "Ketelwagen",
            "Volgorde": volgorde,
            "Kenteken": wagon_clean,
            "Netto": round(loaded_tonnes, 3),
            "UN": un_code,
        })
        volgorde += 1
        continue

      # Fallback voor eventuele andere regelopmaak met 12-cijferig wagonnummer
      wagon_match = re.search(r"(\d[\d\s\.\-]{10,16}\d)", line)
      if not wagon_match:
        continue

      wagon_clean = re.sub(r"\D", "", wagon_match.group(1))
      if len(wagon_clean) != 12 or not is_geldig_uic_nummer(wagon_clean):
        continue

      rest_line = line[wagon_match.end() :]
      num_matches = re.findall(r"\b\d+(?:[.,]\d+)?\b", rest_line)

      loaded_tonnes = 0.0
      if num_matches:
        parsed_numbers = []
        for nm in num_matches:
          val_str = nm.replace(" ", "")
          if "." in val_str and "," in val_str:
            val = float(val_str.replace(".", "").replace(",", "."))
          elif "." in val_str:
            val = float(val_str)
            if val > 1000:
              val /= 1000.0
          elif "," in val_str:
            val = float(val_str.replace(",", "."))
            if val > 1000:
              val /= 1000.0
          else:
            val = float(val_str)
            if val > 1000:
              val /= 1000.0
          parsed_numbers.append(val)

        if len(parsed_numbers) >= 2:
          loaded_tonnes = parsed_numbers[1]
        elif len(parsed_numbers) == 1:
          loaded_tonnes = parsed_numbers[0]

      wagons.append({
          "Type": "Ketelwagen",
          "Volgorde": volgorde,
          "Kenteken": wagon_clean,
          "Netto": round(loaded_tonnes, 3),
          "UN": un_code,
      })
      volgorde += 1

  except Exception as e:
    st.error(f"Fout bij verwerking Douglas: {e}")
    return pd.DataFrame()

  if not wagons:
    return pd.DataFrame()

  rows = [
      {
          headers[0]: w["Type"],
          headers[1]: w["Volgorde"],
          headers[3]: w["Kenteken"],
          headers[4]: w["Netto"],
          headers[19]: w["UN"],
      }
      for w in wagons
  ]
  return pd.DataFrame(rows, columns=headers).fillna("")


def strabag_excel_naar_railcube(excel_file):
  try:
    excel_file.seek(0)
    xl = pd.ExcelFile(excel_file, engine="openpyxl")
    target_sheet = next(
        (s for s in xl.sheet_names if "WAGENLISTE" in s.upper()), None
    )
    if not target_sheet:
      st.error("❌ Kon het tabblad 'Wagenliste' niet vinden in de Excel!")
      return pd.DataFrame()

    df_raw = xl.parse(sheet_name=target_sheet, header=None)
    wagons = []
    for _, row in df_raw.iterrows():
      val_col_0 = str(row[0]).strip() if pd.notna(row[0]) else ""
      if val_col_0.isdigit() and pd.notna(row[1]):
        try:
          d1 = str(row[1]).split(".")[0].strip().zfill(2)
          d2 = str(row[2]).split(".")[0].strip().zfill(2)
          d3 = str(row[3]).split(".")[0].strip().zfill(4)
          d4 = str(row[4]).split(".")[0].strip().zfill(3)
          d5 = str(row[5]).split(".")[0].strip()
          wagon_nr = f"{d1}{d2}{d3}{d4}{d5}"
          if len(wagon_nr) != 12:
            continue

          wagon_type = str(row[6]).strip() if pd.notna(row[6]) else "Kgs"
          assen = (
              int(str(row[7]).split(".")[0])
              if pd.notna(row[7]) and str(row[7]).split(".")[0].isdigit()
              else 4
          )
          lengte = (
              float(str(row[9]).replace(",", ".").strip())
              if pd.notna(row[9])
              else 0.0
          )
          tarra = (
              float(str(row[10]).replace(",", ".").strip())
              if pd.notna(row[10])
              else 0.0
          )
          lading = (
              float(str(row[11]).replace(",", ".").strip())
              if pd.notna(row[11])
              else 0.0
          )
          bruto = (
              float(str(row[12]).replace(",", ".").strip())
              if pd.notna(row[12])
              else tarra
          )
          remgewicht = (
              float(str(row[14]).replace(",", ".").strip())
              if pd.notna(row[14])
              else 0.0
          )

          wagons.append({
              "Type": wagon_type,
              "Volgorde": int(val_col_0),
              "Kenteken": wagon_nr,
              "Netto": lading,
              "Tarra": tarra,
              "Bruto": bruto,
              "Lengte": lengte,
              "Assen": assen,
              "RemP": remgewicht,
          })
        except Exception:
          continue

    if not wagons:
      return pd.DataFrame()

    rows = [
        {
            headers[0]: w["Type"],
            headers[1]: w["Volgorde"],
            headers[3]: w["Kenteken"],
            headers[4]: w["Netto"],
            headers[5]: w["Tarra"],
            headers[6]: w["Bruto"],
            headers[7]: w["Lengte"],
            headers[8]: w["Assen"],
            headers[14]: w["RemP"],
        }
        for w in wagons
    ]
    return pd.DataFrame(rows, columns=headers).fillna("")
  except Exception as e:
    st.error(f"Fout bij verwerking Strabag Excel: {e}")
    return pd.DataFrame()


def burando_excel_naar_railcube(excel_file):
  try:
    excel_file.seek(0)
    xl = pd.ExcelFile(excel_file, engine="openpyxl")
    target_sheet = next(
        (
            s
            for s in xl.sheet_names
            if "LAADLIJST" in s.upper() or "PETROL" in s.upper()
        ),
        xl.sheet_names[0],
    )
    df_raw = xl.parse(sheet_name=target_sheet, header=None)
    wagons = []
    for _, row in df_raw.iterrows():
      val_col_0 = str(row[0]).strip() if pd.notna(row[0]) else ""
      if val_col_0.isdigit() and pd.notna(row[2]):
        try:
          volgorde = int(val_col_0)
          wagon_clean = re.sub(r"[\s-]", "", str(row[2]).strip())
          if len(wagon_clean) != 12:
            continue

          tarra_kg = (
              float(str(row[4]).replace(",", ".").strip())
              if pd.notna(row[4])
              else 0.0
          )
          tarra_ton = tarra_kg / 1000.0
          wagons.append({
              "Type": "Ketelwagen",
              "Volgorde": volgorde,
              "Kenteken": wagon_clean,
              "Netto": 0.0,
              "Tarra": tarra_ton,
              "Bruto": tarra_ton,
              "Assen": 4,
          })
        except Exception:
          continue

    if not wagons:
      return pd.DataFrame()

    rows = [
        {
            headers[0]: w["Type"],
            headers[1]: w["Volgorde"],
            headers[3]: w["Kenteken"],
            headers[4]: w["Netto"],
            headers[5]: w["Tarra"],
            headers[6]: w["Bruto"],
            headers[8]: w["Assen"],
        }
        for w in wagons
    ]
    return pd.DataFrame(rows, columns=headers).fillna("")
  except Exception as e:
    st.error(f"Fout bij verwerking Burando Excel: {e}")
    return pd.DataFrame()


def lineas_non_hermes_naar_railcube(uploaded_file):
  try:
    uploaded_file.seek(0)
    filename = uploaded_file.name.lower()

    if filename.endswith(".csv"):
      try:
        df_raw = pd.read_csv(
            uploaded_file, sep=";", header=None, dtype=str, encoding="utf-8-sig"
        )
        if df_raw.shape[1] < 5:
          uploaded_file.seek(0)
          df_raw = pd.read_csv(
              uploaded_file, sep=",", header=None, dtype=str, encoding="utf-8-sig"
          )
      except UnicodeDecodeError:
        uploaded_file.seek(0)
        df_raw = pd.read_csv(
            uploaded_file, sep=";", header=None, dtype=str, encoding="latin-1"
        )
    else:
      xl = pd.ExcelFile(uploaded_file, engine="openpyxl")
      df_raw = xl.parse(sheet_name=xl.sheet_names[0], header=None, dtype=str)

    wagons = []
    waarschuwingen = []

    for _, row in df_raw.iterrows():
      col_0 = str(row[0]).strip() if len(row) > 0 and pd.notna(row[0]) else ""
      if not col_0.isdigit():
        continue
      col_3 = str(row[3]).strip() if len(row) > 3 and pd.notna(row[3]) else ""
      if col_0 == "1" and col_3 == "4a":
        continue

      volgorde = int(col_0)
      wagon_raw = str(row[1]).strip() if len(row) > 1 and pd.notna(row[1]) else ""
      if not wagon_raw:
        continue

      if "E+" in wagon_raw.upper():
        try:
          sci_val = int(round(float(wagon_raw.replace(",", "."))))
          wagon_clean = str(sci_val).zfill(12)
          waarschuwingen.append(
              f"Rij {volgorde}: wagonnummer `{wagon_raw}` stond in Excel-notatie en is omgezet naar `{wagon_clean}`."
          )
        except ValueError:
          continue
      else:
        wagon_clean = re.sub(r"\D", "", wagon_raw)
        if len(wagon_clean) != 12:
          continue
        if not is_geldig_uic_nummer(wagon_clean):
          waarschuwingen.append(
              f"Rij {volgorde}: let op, wagonnummer `{wagon_clean}` heeft een afwijkend UIC-controlecijfer."
          )

      un_raw = str(row[7]).strip() if len(row) > 7 and pd.notna(row[7]) else ""
      un_match = re.search(r"(\d{4})", un_raw)
      un_nr = un_match.group(1) if un_match else ""

      bruto_kg = (
          parse_eu_getal(row[18], is_duizendtal_punt=True)
          if len(row) > 18
          else 0.0
      )
      netto_kg = (
          parse_eu_getal(row[19], is_duizendtal_punt=True)
          if len(row) > 19
          else 0.0
      )
      rem_val = (
          parse_eu_getal(row[20], is_duizendtal_punt=True)
          if len(row) > 20
          else 0.0
      )

      bruto_ton = round(bruto_kg / 1000.0, 3) if bruto_kg > 0 else 0.0
      netto_ton = round(netto_kg / 1000.0, 3) if netto_kg > 0 else 0.0
      tarra_ton = (
          round(bruto_ton - netto_ton, 3)
          if bruto_ton >= netto_ton and bruto_ton > 0
          else 0.0
      )
      rem_ton = (
          round(rem_val / 1000.0, 3) if rem_val >= 200 else round(rem_val, 3)
      )
      lengte_m = (
          parse_eu_getal(row[21], is_duizendtal_punt=False)
          if len(row) > 21
          else 0.0
      )
      assen_raw = (
          str(row[22]).split(".")[0].strip()
          if len(row) > 22 and pd.notna(row[22])
          else ""
      )
      assen = int(assen_raw) if assen_raw.isdigit() else 4

      c4_kg = (
          parse_eu_getal(row[23], is_duizendtal_punt=True)
          if len(row) > 23
          else 0.0
      )
      c4_ton = round(c4_kg / 1000.0, 3) if c4_kg > 0 else ""

      snelheid_raw = (
          str(row[25]).split(".")[0].strip()
          if len(row) > 25 and pd.notna(row[25])
          else ""
      )
      snelheid = int(snelheid_raw) if snelheid_raw.isdigit() else ""

      d4_raw = str(row[26]).strip() if len(row) > 26 and pd.notna(row[26]) else ""
      if d4_raw:
        d4_num = parse_eu_getal(d4_raw, is_duizendtal_punt=True)
        d4_val = round(d4_num / 1000.0, 3) if d4_num >= 1000 else d4_raw
      else:
        d4_val = ""

      wagons.append({
          "Type": "Ketelwagen" if un_nr else "Wagon",
          "Volgorde": volgorde,
          "Kenteken": wagon_clean,
          "Netto": netto_ton,
          "Tarra": tarra_ton,
          "Bruto": bruto_ton,
          "Lengte": lengte_m,
          "Assen": assen,
          "RemP": rem_ton,
          "Snelheid": snelheid,
          "C4": c4_ton,
          "D4": d4_val,
          "UN": un_nr,
      })

    if waarschuwingen:
      st.warning(
          "⚠️ **Aandachtspunt bij wagonnummers:**\n\n"
          + "\n".join(f"- {w}" for w in waarschuwingen)
      )

    if not wagons:
      return pd.DataFrame()

    rows = [
        {
            headers[0]: w["Type"],
            headers[1]: w["Volgorde"],
            headers[3]: w["Kenteken"],
            headers[4]: w["Netto"],
            headers[5]: w["Tarra"],
            headers[6]: w["Bruto"],
            headers[7]: w["Lengte"],
            headers[8]: w["Assen"],
            headers[14]: w["RemP"],
            headers[16]: w["Snelheid"],
            headers[17]: w["C4"],
            headers[18]: w["D4"],
            headers[19]: w["UN"],
        }
        for w in wagons
    ]
    return pd.DataFrame(rows, columns=headers).fillna("")
  except Exception as e:
    st.error(f"Fout bij verwerking Lineas Non-Hermes: {e}")
    return pd.DataFrame()


def _bepaal_dfds_groep(fname_up: str, df_in: pd.DataFrame) -> str:
  if re.search(r"\bVS\b", fname_up) or "VS" in fname_up:
    return "VS"
  if re.search(r"\bVV\b", fname_up) or "VV" in fname_up:
    return "VV"
  if not df_in.empty and "Container Type" in df_in.columns:
    types_up = " ".join(df_in["Container Type"].dropna().astype(str)).upper()
    if "EMPTY" in types_up:
      return "VV"
  return "VV"


def _bepaal_dfds_ladingstaat(fname_up: str, df_in: pd.DataFrame) -> str:
  if any(k in fname_up for k in ["LEEG", "EMPTY", "NIET LADEN", "UNLOADED"]):
    return "LEEG"
  if any(k in fname_up for k in ["VOL", "FULL", "LADEN", "LOADED"]):
    return "VOL"
  if not df_in.empty:
    nhm_vals = (
        " ".join(df_in["NHM Code"].dropna().astype(str))
        if "NHM Code" in df_in.columns
        else ""
    )
    tare_sum = (
        pd.to_numeric(df_in["Container Tare Weight"], errors="coerce")
        .fillna(0)
        .sum()
        if "Container Tare Weight" in df_in.columns
        else 0
    )
    if tare_sum == 0 and nhm_vals.startswith("9922"):
      return "LEEG"
  return "VOL"


def dfds_volvo_naar_eigen_lijst(uploaded_files, afhaling_keuze):
  try:
    if not uploaded_files:
      return pd.DataFrame(), 0, None, 0, 0, ""

    vs_items = []
    vv_items = []
    gezien_bestanden = set()
    dfds_logo_stream = None
    gevonden_datum = ""

    for f_obj in uploaded_files:
      fname = f_obj.name
      fname_up = fname.upper()
      if fname in gezien_bestanden:
        continue
      gezien_bestanden.add(fname)

      if not gevonden_datum:
        m_date = re.search(r"(\d{4}-\d{2}-\d{2}|\d{2}-\d{2}-\d{4})", fname)
        if m_date:
          raw_d = m_date.group(1)
          if re.match(r"^\d{4}-\d{2}-\d{2}$", raw_d):
            parts = raw_d.split("-")
            gevonden_datum = f"{parts[2]}-{parts[1]}-{parts[0]}"
          else:
            gevonden_datum = raw_d

      if fname_up.endswith(".PDF"):
        dfds_logo_stream = extraheer_dfds_logo_uit_pdf(f_obj)
        continue

      f_obj.seek(0)
      xl = pd.ExcelFile(f_obj, engine="openpyxl")
      df = xl.parse(sheet_name=xl.sheet_names[0], dtype=str)
      df.columns = [str(c).strip() for c in df.columns]

      wagon_col = next((c for c in df.columns if "WAGON" in c.upper()), None)
      if not wagon_col:
        continue

      df_c = df.copy()
      if wagon_col != "Wagon Number":
        df_c["Wagon Number"] = df_c[wagon_col]

      df_c["Wagon Number"] = (
          df_c["Wagon Number"]
          .fillna("")
          .astype(str)
          .apply(lambda x: re.sub(r"\D", "", x.split(".")[0]))
      )
      df_c = df_c[df_c["Wagon Number"].str.len() == 12].copy()
      if df_c.empty:
        continue

      groep = _bepaal_dfds_groep(fname_up, df_c)
      staat = _bepaal_dfds_ladingstaat(fname_up, df_c)
      df_c["Groep"] = groep
      df_c["Staat"] = staat

      prio = 0 if staat == "VOL" else 1
      if groep == "VS":
        vs_items.append((prio, fname, df_c))
      else:
        vv_items.append((prio, fname, df_c))

    vs_items.sort(key=lambda x: (x[0], x[1]))
    vv_items.sort(key=lambda x: (x[0], x[1]))

    def samenvoegen_groep(items_list):
      if not items_list:
        return pd.DataFrame()
      merged = pd.concat([x[2] for x in items_list], ignore_index=True)
      if "Container Number" in merged.columns:
        has_cont = merged["Container Number"].fillna("").str.strip() != ""
        df_with_cont = merged[has_cont].drop_duplicates(
            subset=["Wagon Number", "Container Number"]
        )
        df_no_cont = merged[~has_cont].drop_duplicates(
            subset=["Wagon Number", "Staat"]
        )
        merged = pd.concat([df_with_cont, df_no_cont], ignore_index=True)
      else:
        merged = merged.drop_duplicates()
      return merged

    df_vs = samenvoegen_groep(vs_items)
    df_vv = samenvoegen_groep(vv_items)
    if df_vs.empty and df_vv.empty:
      return pd.DataFrame(), 0, dfds_logo_stream, 0, 0, gevonden_datum

    vv_wagons_ordered = (
        list(dict.fromkeys(df_vv["Wagon Number"].tolist()))
        if not df_vv.empty
        else []
    )
    spoor1_vv_set = set(vv_wagons_ordered[:11])
    spoor2_vv_set = set(vv_wagons_ordered[11:])

    df_vv_spoor1 = (
        df_vv[df_vv["Wagon Number"].isin(spoor1_vv_set)]
        if not df_vv.empty
        else pd.DataFrame()
    )
    df_vv_spoor2 = (
        df_vv[df_vv["Wagon Number"].isin(spoor2_vv_set)]
        if not df_vv.empty
        else pd.DataFrame()
    )

    df_spoor1 = pd.concat([df_vs, df_vv_spoor1], ignore_index=True)
    df_spoor2 = df_vv_spoor2.copy()

    if not df_spoor1.empty:
      df_spoor1["Spoor"] = "Spoor 1"
    if not df_spoor2.empty:
      df_spoor2["Spoor"] = "Spoor 2"

    df_combined = (
        pd.concat([df_spoor2, df_spoor1], ignore_index=True)
        if "Omgekeerde Afhaling" in afhaling_keuze
        else pd.concat([df_spoor1, df_spoor2], ignore_index=True)
    )

    rows = []
    wagon_seq_map = {}
    pos_per_wagon = {}
    next_seq = 1

    for _, row in df_combined.iterrows():
      w_nr = str(row.get("Wagon Number", "")).strip()
      if len(w_nr) != 12:
        continue

      if w_nr not in wagon_seq_map:
        wagon_seq_map[w_nr] = next_seq
        pos_per_wagon[w_nr] = 0
        next_seq += 1

      seq = wagon_seq_map[w_nr]
      pos_per_wagon[w_nr] += 1
      pos = pos_per_wagon[w_nr]

      cont_nr = (
          str(row.get("Container Number", "")).strip()
          if pd.notna(row.get("Container Number"))
          else ""
      )
      cont_type_raw = (
          str(row.get("Container Type", "")).strip()
          if pd.notna(row.get("Container Type"))
          else ""
      )
      cont_code_raw = (
          str(row.get("Container Type Code", "")).strip()
          if pd.notna(row.get("Container Type Code"))
          else ""
      )
      iso_type = (
          map_container_iso_type(cont_type_raw, cont_code_raw)
          if (cont_type_raw or cont_code_raw)
          else ""
      )

      tare_kg = int(round(safe_float(row.get("Container Tare Weight", 0))))
      net_kg = int(round(safe_float(row.get("Net Weight", 0))))
      gross_kg = tare_kg + net_kg

      staat_val = str(row.get("Staat", "")).strip().upper()
      if staat_val == "LEEG" and not cont_nr:
        fe_status = "Empty"
        desc_out = cont_type_raw if cont_type_raw else "NIET LADEN (LEEG)"
      else:
        is_empty = ("EMPTY" in cont_type_raw.upper()) or (net_kg == 0)
        fe_status = "Empty" if is_empty else "Full"
        desc_out = cont_type_raw

      nhm_raw = (
          str(row.get("NHM Code", "")).split(".")[0].strip()
          if pd.notna(row.get("NHM Code"))
          else ""
      )
      un_raw = (
          re.sub(r"\D", "", str(row.get("UN code", "")).split(".")[0])
          if pd.notna(row.get("UN code"))
          else ""
      )

      rows.append({
          "Wagon Order": seq,
          "Wagon Number": w_nr,
          "Wagon Type": "Sgns",
          "Container Pos": pos,
          "Container Number": cont_nr,
          "Container Type": iso_type,
          "Container Description": desc_out,
          "Status": fe_status,
          "Container Tare (kg)": tare_kg,
          "Net Weight (kg)": net_kg,
          "Gross Weight (kg)": gross_kg,
          "NHM Code": nhm_raw,
          "UN Code": un_raw,
          "Group": str(row.get("Groep", "")),
          "Track": str(row.get("Spoor", "")),
          "Origin": "Mercatordok",
          "Destination": "VOLVO",
      })

    df_dfds_out = pd.DataFrame(rows)
    unieke_wagons = list(wagon_seq_map.keys())
    ongeldige_uic = [w for w in unieke_wagons if not is_geldig_uic_nummer(w)]
    if ongeldige_uic:
      st.warning(
          "⚠️ **Let op UIC-controlecijfer:** Volgende wagonnummers hebben een"
          " afwijkend controlecijfer: "
          + ", ".join(ongeldige_uic)
      )

    n_spoor1 = df_spoor1["Wagon Number"].nunique() if not df_spoor1.empty else 0
    n_spoor2 = df_spoor2["Wagon Number"].nunique() if not df_spoor2.empty else 0

    return (
        df_dfds_out,
        len(unieke_wagons),
        dfds_logo_stream,
        n_spoor1,
        n_spoor2,
        gevonden_datum,
    )
  except Exception as e:
    st.error(f"Fout bij verwerking DFDS (Volvo): {e}")
    return pd.DataFrame(), 0, None, 0, 0, ""


def train_charter_pdf_naar_railcube(pdf_file):
  wagons = []
  try:
    pdf_file.seek(0)
    reader = PyPDF2.PdfReader(pdf_file)
    full_text = "".join((p.extract_text() or "") + "\n" for p in reader.pages)

    volgorde = 1
    for line in full_text.splitlines():
      m = re.match(
          r"^\s*([569])\s+(\d)\s+(\d)\s+(\d)\s+(\d)\s+(\d)\s+(\d)\s+(\d)\s+(\d)\s+(\d)\s+(\d)\s+(\d)\s+(\d)\s+(.*)$",
          line,
      )
      if not m:
        continue

      w_nr = "".join(m.groups()[:12])
      assen = int(m.group(13))
      rest = m.group(14)

      if not is_geldig_uic_nummer(w_nr):
        st.warning(
            f"⚠️ Rij {volgorde}: wagonnummer `{w_nr}` wijkt af van de UIC"
            " Luhn-controle en is overgeslagen."
        )
        volgorde += 1
        continue

      nums = [float(x) for x in re.findall(r"\b\d+(?:[.,]\d+)?\b", rest)]
      if len(nums) >= 5:
        lengte_m = nums[0] + (nums[1] / 10.0)
        tarra_t, netto_t, bruto_t = nums[2], nums[3], nums[4]
        rem_p_t = (
            nums[8] if len(nums) > 8 else (nums[6] if len(nums) > 6 else 0.0)
        )

        wagons.append({
            "Type": "Wagon",
            "Volgorde": volgorde,
            "Kenteken": w_nr,
            "Netto": netto_t,
            "Tarra": tarra_t,
            "Bruto": bruto_t,
            "Lengte": round(lengte_m, 2),
            "Assen": assen,
            "RemP": rem_p_t,
        })
        volgorde += 1

  except Exception as e:
    st.error(f"Fout bij verwerking Train Charter (Eurosilo) PDF: {e}")
    return pd.DataFrame()

  if not wagons:
    return pd.DataFrame()

  rows = [
      {
          headers[0]: w["Type"],
          headers[1]: w["Volgorde"],
          headers[3]: w["Kenteken"],
          headers[4]: w["Netto"],
          headers[5]: w["Tarra"],
          headers[6]: w["Bruto"],
          headers[7]: w["Lengte"],
          headers[8]: w["Assen"],
          headers[14]: w["RemP"],
      }
      for w in wagons
  ]
  return pd.DataFrame(rows, columns=headers).fillna("")


def ivarem_pdf_naar_volvo_stijl(pdf_file):
  """Leest IVAREM weegbonnen uit en zet per wagon elke container op een eigen regel in Volvo-stijl."""
  wagon_seq_map = {}
  pos_per_wagon = {}
  next_seq = 1
  rows = []

  def _lees_kg(patroon, tekst):
    m = re.search(patroon, tekst, re.IGNORECASE)
    if not m:
      return 0
    s = m.group(1).replace("O", "0").replace("o", "0")
    return int(s) if s.isdigit() else 0

  try:
    pdf_file.seek(0)
    reader = PyPDF2.PdfReader(pdf_file)

    for page in reader.pages:
      tekst = (page.extract_text() or "").replace("\xa0", " ").strip()
      if not tekst:
        continue

      m_wagon = re.search(r"Voertuignr\s*:?\s*(\d{12})", tekst, re.IGNORECASE)
      if m_wagon:
        wagon_nr = m_wagon.group(1)
      else:
        alle_12 = re.findall(r"(?<!\d)(\d{12})(?!\d)", tekst)
        wagon_nr = alle_12[0] if alle_12 else ""

      if len(wagon_nr) != 12:
        continue

      if wagon_nr not in wagon_seq_map:
        wagon_seq_map[wagon_nr] = next_seq
        pos_per_wagon[wagon_nr] = 0
        next_seq += 1

      seq = wagon_seq_map[wagon_nr]
      pos_per_wagon[wagon_nr] += 1
      pos = pos_per_wagon[wagon_nr]

      m_bon = re.search(r"Bonnummer\s*:?\s*(\d+)", tekst, re.IGNORECASE)
      bon_nr = m_bon.group(1) if m_bon else ""

      m_cont = re.search(r"Container\s*:?\s*(\S+)", tekst, re.IGNORECASE)
      cont_nr = m_cont.group(1) if m_cont else ""

      m_prod = re.search(r"Product\s*:?\s*\d+\s+(.+)", tekst, re.IGNORECASE)
      product = m_prod.group(1).strip() if m_prod else "HUISVUIL"

      w1_kg = _lees_kg(r"\bWeging\s*[1l]\s*:?\s*([0-9O]+)\s*kg\b", tekst)
      w2_kg = _lees_kg(r"\bWeging\s*2\s*:?\s*([0-9O]+)\s*kg\b", tekst)
      m_net = re.search(r"\bNetto\s*:?\s*([0-9O]+)\s*kg\b", tekst, re.IGNORECASE)
      if m_net:
        s_net = m_net.group(1).replace("O", "0").replace("o", "0")
        net_kg = int(s_net) if s_net.isdigit() else max(0, w2_kg - w1_kg)
      else:
        net_kg = max(0, w2_kg - w1_kg)

      wagon_heeft_container = bool(cont_nr) or (w2_kg > 0) or (w1_kg > 0)

      rows.append({
          "Wagon Order": seq,
          "Wagon Number": wagon_nr,
          "Wagon Type": "Sgns",
          "Wagon Status": "Loaded" if wagon_heeft_container else "Empty",
          "Container Pos": pos,
          "Container Number": cont_nr,
          "Ticket Number": bon_nr,
          "Product": product,
          "Weighing 1 (kg)": w1_kg,
          "Weighing 2 (kg)": w2_kg,
          "Net Weight (kg)": net_kg,
          "Net Weight (t)": round(net_kg / 1000.0, 3),
          "Container Status": "Full" if net_kg > 0 else "Empty",
          "Origin": "IVAREM",
          "Destination": "Eindhoutseheide (Laakdal)",
      })

  except Exception as e:
    st.error(f"Fout bij verwerking IVAREM PDF: {e}")
    return pd.DataFrame(), 0

  if not rows:
    return pd.DataFrame(), 0

  return pd.DataFrame(rows), len(wagon_seq_map)


def maak_ivarem_volvo_excel(df_ivarem: pd.DataFrame) -> BytesIO:
  """Genereert een overzichtelijke IVAREM container-Excel in Volvo-stijl (zonder samengevoegde cellen)."""
  wb = openpyxl.Workbook()
  ws = wb.active
  ws.title = "IVAREM_Containers"

  navy = "003B5C"
  fill_hdr = PatternFill(start_color=navy, end_color=navy, fill_type="solid")
  fill_w1 = PatternFill(
      start_color="FCE4D6", end_color="FCE4D6", fill_type="solid"
  )
  fill_w2 = PatternFill(
      start_color="E2EFDA", end_color="E2EFDA", fill_type="solid"
  )
  fill_meta = PatternFill(
      start_color="F2F5F8", end_color="F2F5F8", fill_type="solid"
  )

  font_title = Font(name="Calibri", size=13, bold=True, color=navy)
  font_bold = Font(name="Calibri", size=11, bold=True, color="1F2937")
  font_reg = Font(name="Calibri", size=11, bold=False, color="111827")
  font_hdr = Font(name="Calibri", size=11, bold=True, color="FFFFFF")

  thin_g = Side(style="thin", color="FFBFC7D1")
  med_s = Side(style="medium", color="FF7B8794")
  b_grid = Border(left=thin_g, right=thin_g, top=thin_g, bottom=thin_g)
  b_end = Border(left=thin_g, right=thin_g, top=thin_g, bottom=med_s)

  n_wagons = (
      df_ivarem["Wagon Number"].nunique()
      if "Wagon Number" in df_ivarem.columns
      else 0
  )
  tot_net_kg = int(
      pd.to_numeric(df_ivarem.get("Net Weight (kg)", 0), errors="coerce")
      .fillna(0)
      .sum()
  )

  ws["A1"] = "IVAREM — CONTAINER & WEGINGSLIJST"
  ws["A1"].font = font_title
  ws["A2"] = "Wagons:"
  ws["A2"].font = font_bold
  ws["A2"].fill = fill_meta
  ws["B2"] = n_wagons
  ws["B2"].font = font_bold

  ws["A3"] = "Containers:"
  ws["A3"].font = font_bold
  ws["A3"].fill = fill_meta
  ws["B3"] = len(df_ivarem)
  ws["B3"].font = font_bold

  ws["A4"] = "Totaal Netto (t):"
  ws["A4"].font = font_bold
  ws["A4"].fill = fill_meta
  ws["B4"] = round(tot_net_kg / 1000.0, 3)
  ws["B4"].font = font_bold
  ws["B4"].number_format = "0.000"

  hdr_row = 6
  start_row = 7
  cols = list(df_ivarem.columns)
  int_cols = {
      "Wagon Order",
      "Container Pos",
      "Weighing 1 (kg)",
      "Weighing 2 (kg)",
      "Net Weight (kg)",
  }
  float_cols = {"Net Weight (t)"}

  ws.row_dimensions[hdr_row].height = 24
  for c_idx, c_name in enumerate(cols, start=1):
    cell = ws.cell(hdr_row, c_idx, c_name)
    cell.font = font_hdr
    cell.fill = fill_hdr
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = b_grid

  df_r = df_ivarem.reset_index(drop=True)
  for idx, r_data in df_r.iterrows():
    r_num = start_row + int(idx)
    ws.row_dimensions[r_num].height = 20
    w_ord = int(safe_float(r_data.get("Wagon Order", 1)))
    r_fill = fill_w1 if (w_ord % 2 == 1) else fill_w2

    curr_w = str(r_data.get("Wagon Number", "")).strip()
    next_w = (
        str(df_r.iloc[idx + 1].get("Wagon Number", "")).strip()
        if idx + 1 < len(df_r)
        else ""
    )
    r_border = b_end if curr_w != next_w else b_grid

    for c_idx, c_name in enumerate(cols, start=1):
      val = r_data.get(c_name, "")
      if c_name in int_cols:
        cell = ws.cell(r_num, c_idx, int(safe_float(val)))
        cell.number_format = "#,##0" if "(kg)" in c_name else "0"
        cell.alignment = Alignment(
            horizontal="right" if "(kg)" in c_name else "center",
            vertical="center",
        )
      elif c_name in float_cols:
        cell = ws.cell(r_num, c_idx, round(safe_float(val), 3))
        cell.number_format = "0.000"
        cell.alignment = Alignment(horizontal="right", vertical="center")
      else:
        cell = ws.cell(
            r_num, c_idx, "" if pd.isna(val) else str(val)
        )
        if c_name in {"Wagon Number", "Container Number", "Ticket Number"}:
          cell.number_format = "@"
        cell.alignment = Alignment(horizontal="center", vertical="center")
      cell.font = font_reg
      cell.fill = r_fill
      cell.border = r_border

  for c_idx, c_name in enumerate(cols, start=1):
    col_letter = openpyxl.utils.get_column_letter(c_idx)
    ws.column_dimensions[col_letter].width = max(16, len(c_name) + 4)

  out = BytesIO()
  wb.save(out)
  out.seek(0)
  return out


def maak_eigen_dfds_excel(
    df_dfds: pd.DataFrame,
    logo_stream=None,
    datum_str: str = "",
    afhaling_keuze: str = "",
) -> BytesIO:
  wb = openpyxl.Workbook()
  ws = wb.active
  ws.title = "DFDS_Volvo"

  navy_dfds = "003B5C"
  pastel_oranje_vs = PatternFill(
      start_color="FCE4D6", end_color="FCE4D6", fill_type="solid"
  )
  pastel_groen_vv = PatternFill(
      start_color="E2EFDA", end_color="E2EFDA", fill_type="solid"
  )
  fill_header = PatternFill(
      start_color=navy_dfds, end_color=navy_dfds, fill_type="solid"
  )
  fill_meta_lbl = PatternFill(
      start_color="F2F5F8", end_color="F2F5F8", fill_type="solid"
  )

  font_title = Font(name="Calibri", size=13, bold=True, color=navy_dfds)
  font_bold = Font(name="Calibri", size=11, bold=True, color="1F2937")
  font_reg = Font(name="Calibri", size=11, bold=False, color="111827")
  font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")

  thin_grey = Side(style="thin", color="FFBFC7D1")
  med_sep = Side(style="medium", color="FF7B8794")

  border_grid = Border(
      left=thin_grey, right=thin_grey, top=thin_grey, bottom=thin_grey
  )
  border_wagon_end = Border(
      left=thin_grey, right=thin_grey, top=thin_grey, bottom=med_sep
  )
  border_box = Border(
      left=thin_grey, right=thin_grey, top=thin_grey, bottom=thin_grey
  )

  n_wagons = (
      df_dfds["Wagon Number"].nunique()
      if "Wagon Number" in df_dfds.columns
      else 0
  )
  n_containers = len(df_dfds)
  totaal_bruto_kg = int(
      pd.to_numeric(df_dfds.get("Gross Weight (kg)", 0), errors="coerce")
      .fillna(0)
      .sum()
  )
  n_vs_wagons = (
      df_dfds[df_dfds["Group"] == "VS"]["Wagon Number"].nunique()
      if "Group" in df_dfds.columns
      else 0
  )
  n_vv_wagons = (
      df_dfds[df_dfds["Group"] == "VV"]["Wagon Number"].nunique()
      if "Group" in df_dfds.columns
      else 0
  )

  for r_idx in range(1, 5):
    ws.row_dimensions[r_idx].height = 20
  ws.row_dimensions[5].height = 8

  ws["A1"] = "DFDS — VOLVO INTERMODAL MANIFEST"
  ws["A1"].font = font_title

  ws["A2"] = "Origin:"
  ws["A2"].font = font_bold
  ws["A2"].fill = fill_meta_lbl
  ws["B2"] = "Mercatordok (Gent-Zeehaven)"
  ws["B2"].font = font_reg

  ws["A3"] = "Destination:"
  ws["A3"].font = font_bold
  ws["A3"].fill = fill_meta_lbl
  ws["B3"] = "VOLVO"
  ws["B3"].font = font_reg

  ws["A4"] = "Datum / Afhaling:"
  ws["A4"].font = font_bold
  ws["A4"].fill = fill_meta_lbl
  ws["B4"] = (
      f"{datum_str if datum_str else '-'} | {afhaling_keuze.split('(')[0].strip()}"
  )
  ws["B4"].font = font_reg

  if logo_stream is not None:
    try:
      logo_stream.seek(0)
      xl_logo = XLImage(logo_stream)
      xl_logo.width = 185
      xl_logo.height = 54
      ws.add_image(xl_logo, "G1")
    except Exception:
      pass

  ws["M1"] = "Totaal Wagons:"
  ws["M1"].font = font_bold
  ws["M1"].fill = fill_meta_lbl
  ws["P1"] = n_wagons
  ws["P1"].font = font_bold
  ws["Q1"] = f"VS: {n_vs_wagons} | VV: {n_vv_wagons}"
  ws["Q1"].font = font_reg

  ws["M2"] = "Totaal Containers:"
  ws["M2"].font = font_bold
  ws["M2"].fill = fill_meta_lbl
  ws["P2"] = n_containers
  ws["P2"].font = font_bold
  ws["Q2"] = "Inclusief VOL & LEEG"
  ws["Q2"].font = font_reg

  ws["M3"] = "Brutogewicht (kg):"
  ws["M3"].font = font_bold
  ws["M3"].fill = fill_meta_lbl
  ws["P3"] = totaal_bruto_kg
  ws["P3"].font = font_bold
  ws["P3"].number_format = "#,##0"
  ws["Q3"] = "kg"
  ws["Q3"].font = font_reg

  ws["M4"] = "VS = Oranje"
  ws["M4"].font = font_bold
  ws["M4"].fill = pastel_oranje_vs
  ws["M4"].border = border_box
  ws["P4"] = "VV = Groen"
  ws["P4"].font = font_bold
  ws["P4"].fill = pastel_groen_vv
  ws["P4"].border = border_box

  header_row = 6
  start_data_row = 7
  cols = list(df_dfds.columns)
  text_cols = {
      "Wagon Number",
      "Wagon Type",
      "Container Number",
      "Container Type",
      "Container Description",
      "Status",
      "NHM Code",
      "UN Code",
      "Group",
      "Track",
      "Origin",
      "Destination",
  }
  int_cols = {
      "Wagon Order",
      "Container Pos",
      "Container Tare (kg)",
      "Net Weight (kg)",
      "Gross Weight (kg)",
  }
  weight_cols = {
      "Container Tare (kg)",
      "Net Weight (kg)",
      "Gross Weight (kg)",
  }
  center_cols = {
      "Wagon Order",
      "Wagon Number",
      "Wagon Type",
      "Container Pos",
      "Container Number",
      "Container Type",
      "Status",
      "NHM Code",
      "UN Code",
      "Group",
      "Track",
      "Origin",
      "Destination",
  }

  ws.row_dimensions[header_row].height = 24
  for c_idx, col_name in enumerate(cols, start=1):
    cell = ws.cell(header_row, c_idx, col_name)
    cell.font = font_header
    cell.fill = fill_header
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = border_grid

  df_reset = df_dfds.reset_index(drop=True)
  for r_offset, row_data in df_reset.iterrows():
    r_num = start_data_row + int(r_offset)
    ws.row_dimensions[r_num].height = 20

    groep_val = str(row_data.get("Group", "")).strip().upper()
    row_fill = pastel_oranje_vs if groep_val == "VS" else pastel_groen_vv

    curr_wagon = str(row_data.get("Wagon Number", "")).strip()
    next_wagon = (
        str(df_reset.iloc[r_offset + 1].get("Wagon Number", "")).strip()
        if r_offset + 1 < len(df_reset)
        else ""
    )
    row_border = border_wagon_end if curr_wagon != next_wagon else border_grid

    for c_idx, col_name in enumerate(cols, start=1):
      val = row_data.get(col_name, "")
      if col_name in int_cols:
        cell = ws.cell(r_num, c_idx, int(safe_float(val)))
        cell.number_format = "#,##0" if col_name in weight_cols else "0"
        cell.alignment = Alignment(
            horizontal="right" if col_name in weight_cols else "center",
            vertical="center",
        )
      else:
        val_str = "" if pd.isna(val) else str(val)
        cell = ws.cell(r_num, c_idx, val_str)
        if col_name in text_cols:
          cell.number_format = "@"
        cell.alignment = Alignment(
            horizontal="center" if col_name in center_cols else "left",
            vertical="center",
        )
      cell.font = font_reg
      cell.fill = row_fill
      cell.border = row_border

  col_widths = {
      "Wagon Order": 14,
      "Wagon Number": 18,
      "Wagon Type": 14,
      "Container Pos": 15,
      "Container Number": 18,
      "Container Type": 16,
      "Container Description": 24,
      "Status": 12,
      "Container Tare (kg)": 20,
      "Net Weight (kg)": 18,
      "Gross Weight (kg)": 20,
      "NHM Code": 15,
      "UN Code": 12,
      "Group": 10,
      "Track": 13,
      "Origin": 16,
      "Destination": 15,
  }
  for c_idx, col_name in enumerate(cols, start=1):
    col_letter = openpyxl.utils.get_column_letter(c_idx)
    ws.column_dimensions[col_letter].width = col_widths.get(col_name, 16)

  out_stream = BytesIO()
  wb.save(out_stream)
  out_stream.seek(0)
  return out_stream


col_spacer1, col_main, col_spacer2 = st.columns([1, 2, 1])

with col_main:
  st.title("RailCube PDF Converter")
  st.info("👋 **Welkom!** Kies eerst de bron en upload daarna het bestand.")

  st.write("### 🏭 Stap 1: Kies het Type / De Bron")
  keuze_bron = st.selectbox(
      "Van welke partij of locatie is het bestand afkomstig?",
      [
          "Douglas Terminal",
          "RTB",
          "Nieuwe Wagons",
          "Burando",
          "Lineas Non-Hermes",
          "Strabag (Excel)",
          "DFDS (Volvo)",
          "Train Charter (Eurosilo)",
          "IVAREM",
      ],
  )

  un_keuze = ""
  dfds_afhaling = "Normale Afhaling (Spoor 2 tegen Spoor 1 zetten)"
  upped = None
  upped_dfds_files = []

  if keuze_bron == "Douglas Terminal":
    st.write("### 🏷️ Stap 1b: Kies het UN-nummer")
    gekozen_optie = st.radio(
        "Welk product zit er in deze trein?",
        ["UN 1863 (Jet Fuel / SAF)", "UN 1202 (Diesel / Gasoil)"],
        horizontal=True,
    )
    un_keuze = gekozen_optie.split(" ")[1]

  if keuze_bron == "IVAREM":
    st.caption(
        "💡 IVAREM in Volvo-containerstijl: elke container op een wagon krijgt"
        " een eigen regel; *Wagon Status* blijft *Loaded* bij aanwezige"
        " containers en *Container Status* toont *Full* of *Empty*."
    )

  if keuze_bron == "DFDS (Volvo)":
    st.write("### 🚂 Stap 1b: Kies het type afhaling")
    dfds_afhaling = st.radio(
        "Hoe worden de sporen bij DFDS gekoppeld?",
        [
            "Normale Afhaling (Spoor 2 tegen Spoor 1 zetten)",
            "Omgekeerde Afhaling (Spoor 1 tegen Spoor 2 zetten)",
        ],
        horizontal=True,
    )
    st.write("### 📂 Stap 2: Upload de DFDS Excels (VOL & LEEG) + de PDF")
    upped_dfds_files = st.file_uploader(
        "Sleep alle VS/VV Excels (VOL en/of LEEG) en de PDF tegelijk in dit vak",
        type=["xlsx", "xls", "pdf"],
        accept_multiple_files=True,
    )
  else:
    if keuze_bron in ["Strabag (Excel)", "Burando", "Nieuwe Wagons"]:
      file_type = ["xlsx", "xls"]
      bestands_label = "Excel"
    elif keuze_bron == "Lineas Non-Hermes":
      file_type = ["csv", "xlsx", "xls"]
      bestands_label = "CSV / Excel"
    else:
      file_type = ["pdf"]
      bestands_label = "PDF"

    st.write(f"### 📂 Stap 2: Upload de {keuze_bron} {bestands_label}")
    upped = st.file_uploader(
        f"Sleep de {keuze_bron} {bestands_label} in dit vak", type=file_type
    )

heeft_upload = bool(upped or upped_dfds_files)
if not heeft_upload:
  st.markdown("---")
  col_img_links, col_img_midden, col_img_rechts = st.columns([2, 3, 2])
  with col_img_midden:
    try:
      st.image(
          "logo.png",
          caption="Certus Rail Solutions",
          use_container_width=True,
      )
    except Exception:
      st.write("")

st.markdown("---")

if heeft_upload:
  df = pd.DataFrame()
  aantal_dfds_wagens = 0
  aantal_ivarem_wagons = 0
  dfds_logo_stream = None
  n_spoor1 = 0
  n_spoor2 = 0
  dfds_datum = ""

  if keuze_bron == "RTB":
    df = rtb_pdf_naar_railcube(upped)
  elif keuze_bron == "Nieuwe Wagons":
    df = nieuwe_wagons_excel_naar_railcube(upped)
  elif keuze_bron == "Burando":
    df = burando_excel_naar_railcube(upped)
  elif keuze_bron == "Douglas Terminal":
    df = douglas_pdf_naar_railcube(upped, un_keuze)
  elif keuze_bron == "Lineas Non-Hermes":
    df = lineas_non_hermes_naar_railcube(upped)
  elif keuze_bron == "Strabag (Excel)":
    df = strabag_excel_naar_railcube(upped)
  elif keuze_bron == "Train Charter (Eurosilo)":
    df = train_charter_pdf_naar_railcube(upped)
  elif keuze_bron == "IVAREM":
    df, aantal_ivarem_wagons = ivarem_pdf_naar_volvo_stijl(upped)
  elif keuze_bron == "DFDS (Volvo)":
    (
        df,
        aantal_dfds_wagens,
        dfds_logo_stream,
        n_spoor1,
        n_spoor2,
        dfds_datum,
    ) = dfds_volvo_naar_eigen_lijst(upped_dfds_files, dfds_afhaling)

  if not df.empty:
    if keuze_bron == "DFDS (Volvo)":
      logo_tag = " + DFDS-logo ingevoegd" if dfds_logo_stream else ""
      st.success(
          f"✅ Succes! **{aantal_dfds_wagens} wagens** (Spoor 1: {n_spoor1} |"
          f" Spoor 2: {n_spoor2}) met **{len(df)} regels**{logo_tag}"
          " klaargezet (VS = pastel oranje, VV = pastel groen)."
      )
      st.write("### 📊 Voorbeeld van de Export (Klik in een cel om te bewerken)")
      df_export = st.data_editor(
          df, use_container_width=True, num_rows="dynamic"
      )
      output = maak_eigen_dfds_excel(
          df_export, dfds_logo_stream, dfds_datum, dfds_afhaling
      )
      bestandsnaam = "DFDS_Volvo_RailCube_Import.xlsx"

    elif keuze_bron == "IVAREM":
      st.success(
          f"✅ Succes! **{aantal_ivarem_wagons} wagens** met **{len(df)}"
          " containers** klaargezet in Volvo-containerstijl."
      )
      st.write("### 📊 Voorbeeld van de Export (Klik in een cel om te bewerken)")
      df_export = st.data_editor(
          df, use_container_width=True, num_rows="dynamic"
      )
      output = maak_ivarem_volvo_excel(df_export)
      bestandsnaam = "IVAREM_Containers_Export.xlsx"

    else:
      st.success(
          f"✅ Succes! Er zijn **{len(df)} wagens** klaargezet voor import vanuit de"
          f" {keuze_bron} lijst."
      )
      st.write("### 📊 Voorbeeld van de Export (Klik in een cel om te bewerken)")
      df_export = st.data_editor(
          df, use_container_width=True, num_rows="dynamic"
      )
      output = BytesIO()
      with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        df_export.to_excel(writer, index=False, sheet_name="Wagonlijst")
        workbook = writer.book
        worksheet = writer.sheets["Wagonlijst"]
        header_format = workbook.add_format({
            "text_wrap": True,
            "align": "center",
            "valign": "vcenter",
            "bold": True,
            "bg_color": "#D7E4BC",
            "border": 1,
        })
        text_format = workbook.add_format({"num_format": "@"})
        for col_num, value in enumerate(df_export.columns.values):
          worksheet.write(0, col_num, value, header_format)
          if col_num == 3:
            worksheet.set_column(col_num, col_num, 22, text_format)
          else:
            worksheet.set_column(col_num, col_num, 20)
      bestandsnaam = f"{keuze_bron.replace(' ', '_').replace('(', '').replace(')', '')}_RailCube_Import.xlsx"

    col_btn1, col_btn2, col_btn3 = st.columns([1, 2, 1])
    with col_btn2:
      st.write("### 💾 Stap 3: Download")
      st.download_button(
          label="📥 Download Excel voor RailCube",
          data=output.getvalue(),
          file_name=bestandsnaam,
          use_container_width=True,
      )
  else:
    st.error(
        f"❌ Geen geldige wagengegevens gevonden. Controleer of je een geldig ingevuld **{keuze_bron}** bestand hebt geüpload."
    )
