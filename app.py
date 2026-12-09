import io
import zipfile
import xml.etree.ElementTree as ET
from typing import Dict, List, Optional, Tuple

import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

st.set_page_config(
    page_title="Satış e-Fatura Kalem & Firma Dashboard",
    page_icon="📊",
    layout="wide",
)

UNIT_LABELS = {
    "NIU": "Adet (NIU)",
    "C62": "Adet (C62)",
    "KGM": "Kilogram (KGM)",
    "GRM": "Gram (GRM)",
    "LTR": "Litre (LTR)",
    "MTR": "Metre (MTR)",
    "MTK": "Metrekare (MTK)",
    "MTQ": "Metreküp (MTQ)",
    "SET": "Set (SET)",
    "PR": "Çift (PR)",
    "KPR": "Kilogram-Çift (KPR)",
    "HUR": "Saat (HUR)",
    "DAY": "Gün (DAY)",
    "MON": "Ay (MON)",
    "BX": "Kutu (BX)",
    "PK": "Paket (PK)",
    "CT": "Karton (CT)",
}


def local_name(tag: str) -> str:
    return tag.split("}", 1)[-1] if "}" in tag else tag


def find_first_text(elem: Optional[ET.Element], path_names: List[str]) -> str:
    if elem is None:
        return ""
    curr_list = [elem]
    for target in path_names:
        next_list = []
        for node in curr_list:
            for child in node:
                if local_name(child.tag) == target:
                    next_list.append(child)
        if not next_list:
            return ""
        curr_list = next_list
    for node in curr_list:
        if node.text and node.text.strip():
            return node.text.strip()
    return ""


def parse_float(val: str) -> float:
    if not val:
        return 0.0
    cleaned = val.strip().replace(" ", "")
    if "," in cleaned and "." in cleaned:
        if cleaned.rfind(",") > cleaned.rfind("."):
            cleaned = cleaned.replace(".", "").replace(",", ".")
        else:
            cleaned = cleaned.replace(",", "")
    elif "," in cleaned:
        cleaned = cleaned.replace(",", ".")
    try:
        return float(cleaned)
    except ValueError:
        return 0.0


def extract_party_info(party_elem: Optional[ET.Element]) -> Tuple[str, str]:
    if party_elem is None:
        return "", ""
    party = party_elem
    for child in party_elem:
        if local_name(child.tag) == "Party":
            party = child
            break

    vkn_tckn = ""
    party_type = ""
    for child in party:
        if local_name(child.tag) == "PartyIdentification":
            scheme_id = ""
            id_val = ""
            for sub in child:
                lname = local_name(sub.tag)
                if lname == "ID":
                    scheme_id = (sub.attrib.get("schemeID") or "").upper()
                    id_val = (sub.text or "").strip()
            if scheme_id in {"VKN", "TCKN"} and id_val and not vkn_tckn:
                vkn_tckn = id_val
            elif scheme_id == "PARTYTYPE" and id_val:
                party_type = id_val
            elif id_val and not vkn_tckn:
                vkn_tckn = id_val

    unvan = find_first_text(party, ["PartyName", "Name"])
    if not unvan:
        unvan = find_first_text(party, ["PartyLegalEntity", "RegistrationName"])
    if not unvan:
        first = find_first_text(party, ["Person", "FirstName"])
        family = find_first_text(party, ["Person", "FamilyName"])
        unvan = f"{first} {family}".strip()

    if party_type == "EXPORT" and not vkn_tckn:
        vkn_tckn = "EXPORT"
    return vkn_tckn, unvan


def parse_invoice_xml(xml_bytes: bytes, source_name: str) -> Tuple[List[Dict], Dict]:
    root = ET.fromstring(xml_bytes)
    if local_name(root.tag) != "Invoice":
        return [], {}

    fatura_no = find_first_text(root, ["ID"])
    uuid = find_first_text(root, ["UUID"])
    fatura_tarihi = find_first_text(root, ["IssueDate"])
    profile_id = find_first_text(root, ["ProfileID"])
    invoice_type = find_first_text(root, ["InvoiceTypeCode"])
    para_birimi = find_first_text(root, ["DocumentCurrencyCode"]) or "TRY"

    kur_str = find_first_text(root, ["PricingExchangeRate", "CalculationRate"])
    kur_degeri = parse_float(kur_str)
    if kur_degeri <= 0:
        kur_degeri = 1.0 if para_birimi in {"TRY", "TRL"} else 0.0

    alici_vkn, alici_unvan = "", ""
    for child in root:
        if local_name(child.tag) == "BuyerCustomerParty":
            alici_vkn, alici_unvan = extract_party_info(child)
            break
    if not alici_unvan and not alici_vkn:
        for child in root:
            if local_name(child.tag) == "AccountingCustomerParty":
                alici_vkn, alici_unvan = extract_party_info(child)
                break

    matrah_toplam = 0.0
    kdv_haric_toplam = 0.0
    kdv_dahil_toplam = 0.0
    odenecek_toplam = 0.0
    for child in root:
        if local_name(child.tag) == "LegalMonetaryTotal":
            matrah_toplam = parse_float(find_first_text(child, ["LineExtensionAmount"]))
            kdv_haric_toplam = parse_float(find_first_text(child, ["TaxExclusiveAmount"]))
            kdv_dahil_toplam = parse_float(find_first_text(child, ["TaxInclusiveAmount"]))
            odenecek_toplam = parse_float(find_first_text(child, ["PayableAmount"]))
            break

    fatura_kdv_toplam = 0.0
    for child in root:
        if local_name(child.tag) == "TaxTotal":
            for sub in child:
                if local_name(sub.tag) == "TaxAmount":
                    fatura_kdv_toplam = parse_float(sub.text or "")
                    break
            break

    kalem_satirlari: List[Dict] = []
    line_nodes = [c for c in root if local_name(c.tag) == "InvoiceLine"]

    for idx, line in enumerate(line_nodes, start=1):
        kalem_sira = find_first_text(line, ["ID"]) or str(idx)
        kalem_notu = find_first_text(line, ["Note"])

        qty_elem = None
        for c in line:
            if local_name(c.tag) == "InvoicedQuantity":
                qty_elem = c
                break
        miktar = parse_float(qty_elem.text if qty_elem is not None and qty_elem.text else "")
        birim_kodu = ((qty_elem.attrib.get("unitCode") if qty_elem is not None else "") or "C62").upper().strip()
        birim_aciklama = UNIT_LABELS.get(birim_kodu, birim_kodu)

        matrah_elem = None
        for c in line:
            if local_name(c.tag) == "LineExtensionAmount":
                matrah_elem = c
                break
        kalem_matrah = parse_float(matrah_elem.text if matrah_elem is not None and matrah_elem.text else "")
        kalem_doviz = (matrah_elem.attrib.get("currencyID") if matrah_elem is not None else "") or para_birimi

        birim_fiyat = parse_float(find_first_text(line, ["Price", "PriceAmount"]))
        if birim_fiyat == 0.0 and miktar > 0 and kalem_matrah > 0:
            birim_fiyat = kalem_matrah / miktar

        mal_adi = find_first_text(line, ["Item", "Name"]) or kalem_notu
        stok_kodu = find_first_text(line, ["Item", "SellersItemIdentification", "ID"])
        if not stok_kodu:
            stok_kodu = find_first_text(line, ["Item", "BuyersItemIdentification", "ID"])
        gtip_kodu = find_first_text(line, ["Delivery", "Shipment", "GoodsItem", "RequiredCustomsID"])
        if not gtip_kodu:
            gtip_kodu = find_first_text(line, ["Item", "CommodityClassification", "ItemClassificationCode"])

        kdv_orani = 0.0
        kdv_tutari = 0.0
        for c in line:
            if local_name(c.tag) == "TaxTotal":
                kdv_tutari = parse_float(find_first_text(c, ["TaxAmount"]))
                for sub in c:
                    if local_name(sub.tag) == "TaxSubtotal":
                        pct = find_first_text(sub, ["Percent"])
                        if pct:
                            kdv_orani = parse_float(pct)
                        if kdv_tutari == 0.0:
                            kdv_tutari = parse_float(find_first_text(sub, ["TaxAmount"]))
                break

        kalem_genel_toplam = kalem_matrah + kdv_tutari
        tl_matrah = (kalem_matrah * kur_degeri) if kur_degeri > 0 else None

        kalem_satirlari.append({
            "Dosya_Adi": source_name,
            "Fatura_Tarihi": fatura_tarihi,
            "Fatura_No": fatura_no,
            "Senaryo": profile_id,
            "Fatura_Tipi": invoice_type,
            "Alici_VKN_TCKN": alici_vkn,
            "Alici_Unvani": alici_unvan,
            "Kalem_Sira": kalem_sira,
            "Stok_Kodu": stok_kodu,
            "GTIP_Kodu": gtip_kodu,
            "Mal_Hizmet_Adi": mal_adi,
            "Miktar": miktar,
            "Birim_Kodu": birim_kodu,
            "Birim": birim_aciklama,
            "Birim_Fiyat": birim_fiyat,
            "Matrah": kalem_matrah,
            "KDV_Orani": kdv_orani,
            "KDV_Tutari": kdv_tutari,
            "Kalem_Toplam": kalem_genel_toplam,
            "Para_Birimi": kalem_doviz,
            "Kur": kur_degeri if kur_degeri > 0 else None,
            "TL_Matrah": tl_matrah,
            "UUID": uuid,
        })

    fatura_ozet = {
        "Dosya_Adi": source_name,
        "Fatura_Tarihi": fatura_tarihi,
        "Fatura_No": fatura_no,
        "Senaryo": profile_id,
        "Fatura_Tipi": invoice_type,
        "Alici_VKN_TCKN": alici_vkn,
        "Alici_Unvani": alici_unvan,
        "Kalem_Sayisi": len(line_nodes),
        "Kalem_Matrah_Toplami": sum(x["Matrah"] for x in kalem_satirlari),
        "Fatura_Matrah": matrah_toplam if matrah_toplam else kdv_haric_toplam,
        "Fatura_KDV": fatura_kdv_toplam,
        "Fatura_Genel_Toplam": odenecek_toplam if odenecek_toplam else kdv_dahil_toplam,
        "Para_Birimi": para_birimi,
        "UUID": uuid,
    }
    return kalem_satirlari, fatura_ozet


def collect_xml_sources(uploaded_files) -> List[Tuple[str, bytes]]:
    items: List[Tuple[str, bytes]] = []
    for uf in uploaded_files:
        fname = uf.name
        data = uf.getvalue()
        if fname.lower().endswith(".zip"):
            try:
                with zipfile.ZipFile(io.BytesIO(data)) as zf:
                    for info in zf.infolist():
                        if not info.is_dir() and info.filename.lower().endswith(".xml"):
                            items.append((f"{fname} :: {info.filename}", zf.read(info.filename)))
            except zipfile.BadZipFile:
                st.warning(f"Bozuk ZIP dosyası atlandı: {fname}")
        elif fname.lower().endswith(".xml"):
            items.append((fname, data))
    return items


def style_data_sheet(ws, money_cols=None, qty_cols=None, int_cols=None):
    money_cols = set(money_cols or [])
    qty_cols = set(qty_cols or [])
    int_cols = set(int_cols or [])

    header_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    data_font = Font(name="Calibri", size=10, color="1E293B")
    thin_side = Side(style="thin", color="CBD5E1")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 26

    for col_idx in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    for row_idx in range(2, ws.max_row + 1):
        ws.row_dimensions[row_idx].height = 20
        for col_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = data_font
            cell.border = border
            if row_idx % 2 == 1:
                cell.fill = zebra_fill

            header_name = ws.cell(row=1, column=col_idx).value
            if header_name in money_cols:
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif header_name in qty_cols:
                cell.number_format = "#,##0.##"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif header_name in int_cols:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = len(str(ws.cell(row=1, column=col_idx).value or ""))
        for row_idx in range(2, min(ws.max_row + 1, 500)):
            val_str = str(ws.cell(row=row_idx, column=col_idx).value or "")
            if len(val_str) > max_len:
                max_len = len(val_str)
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 45)


def build_dashboard_sheet(wb, df_fatura: pd.DataFrame, df_firma: pd.DataFrame, df_firma_urun: pd.DataFrame):
    ws = wb.create_sheet(title="Firma_Urun_Dashboard", index=0)
    ws.views.sheetView[0].showGridLines = True

    title_fill = PatternFill(start_color="060B19", end_color="060B19", fill_type="solid")
    sub_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    kpi_bg = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    firma_hdr_fill = PatternFill(start_color="065F46", end_color="065F46", fill_type="solid")
    tbl_hdr_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    subtotal_fill = PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid")

    thin = Side(style="thin", color="CBD5E1")
    med_emerald = Side(style="medium", color="065F46")
    grid_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    kpi_border = Border(left=med_emerald, right=thin, top=thin, bottom=thin)

    # Üst Başlık Bandı
    ws.merge_cells("A1:I1")
    ws["A1"] = "SATIŞ E-FATURA — FİRMA & ÜRÜN ADET ANALİZ DASHBOARDI"
    ws["A1"].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    ws["A1"].fill = title_fill
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:I2")
    ws["A2"] = "Alıcı firmalara göre toplam satış tutarları, kalem kırılımları ve ürün bazlı satılan net adetler"
    ws["A2"].font = Font(name="Calibri", size=10, italic=True, color="CBD5E1")
    ws["A2"].fill = sub_fill
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20

    # Üst KPI Kart Satırları (Satır 4-5)
    total_invoices = len(df_fatura)
    total_firms = df_firma["Alici_Unvani"].nunique() if not df_firma.empty else 0
    total_qty = df_firma_urun["Toplam_Urun_Adedi"].sum() if not df_firma_urun.empty else 0.0
    total_amount = df_firma_urun["Toplam_Tutar"].sum() if not df_firma_urun.empty else 0.0

    kpis = [
        ("A4:B4", "A5:B5", "TOPLAM FATURA", total_invoices, "#,##0"),
        ("C4:D4", "C5:D5", "ALICI FİRMA SAYISI", total_firms, "#,##0"),
        ("E4:F4", "E5:F5", "TOPLAM SATILAN ADET/MİKTAR", total_qty, "#,##0.##"),
        ("G4:I4", "G5:I5", "TOPLAM SATIŞ TUTARI (KDV DAHİL)", total_amount, "#,##0.00"),
    ]
    ws.row_dimensions[4].height = 18
    ws.row_dimensions[5].height = 26

    for lbl_rng, val_rng, lbl_text, val_num, num_fmt in kpis:
        start_lbl = lbl_rng.split(":")[0]
        start_val = val_rng.split(":")[0]
        ws.merge_cells(lbl_rng)
        ws.merge_cells(val_rng)
        ws[start_lbl] = lbl_text
        ws[start_lbl].font = Font(name="Calibri", size=9, bold=True, color="475569")
        ws[start_lbl].alignment = Alignment(horizontal="center", vertical="center")
        ws[val_val_cell := start_val] = val_num
        ws[val_val_cell].font = Font(name="Calibri", size=13, bold=True, color="0F172A")
        ws[val_val_cell].number_format = num_fmt
        ws[val_val_cell].alignment = Alignment(horizontal="center", vertical="center")

        # Tüm birleşik hücrelere dolgu/kenarlık uygula
        for rng in (lbl_rng, val_rng):
            s_coord, e_coord = rng.split(":")
            s_col = openpyxl.utils.column_index_from_string("".join(filter(str.isalpha, s_coord)))
            s_row = int("".join(filter(str.isdigit, s_coord)))
            e_col = openpyxl.utils.column_index_from_string("".join(filter(str.isalpha, e_coord)))
            e_row = int("".join(filter(str.isdigit, e_coord)))
            for r in range(s_row, e_row + 1):
                for c in range(s_col, e_col + 1):
                    cell = ws.cell(row=r, column=c)
                    cell.fill = kpi_bg
                    cell.border = kpi_border

    # Firma Bazlı Genel Özet Tablosu (Satır 7'den itibaren)
    ws.merge_cells("A7:I7")
    ws["A7"] = "1. FİRMA BAZLI TOPLAM SATIŞ & KALEM ÖZETİ"
    ws["A7"].font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    ws["A7"].fill = firma_hdr_fill
    ws["A7"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[7].height = 24

    firma_headers = [
        "Alıcı VKN/TCKN",
        "Alıcı Firma Unvanı",
        "Para Birimi",
        "Fatura Sayısı",
        "Toplam Kalem Satırı",
        "Farklı Ürün Çeşidi",
        "Toplam Ürün Adedi",
        "Toplam Matrah",
        "Toplam Tutar",
    ]
    ws.row_dimensions[8].height = 22
    for c_idx, h_text in enumerate(firma_headers, start=1):
        cell = ws.cell(row=8, column=c_idx, value=h_text)
        cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        cell.fill = tbl_hdr_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = grid_border

    curr_row = 9
    for _, f_row in df_firma.iterrows():
        ws.row_dimensions[curr_row].height = 19
        vals = [
            f_row.get("Alici_VKN_TCKN", ""),
            f_row.get("Alici_Unvani", ""),
            f_row.get("Para_Birimi", ""),
            f_row.get("Fatura_Sayisi", 0),
            f_row.get("Toplam_Kalem_Satiri", 0),
            f_row.get("Farkli_Urun_Cesidi", 0),
            f_row.get("Toplam_Urun_Adedi", 0.0),
            f_row.get("Toplam_Matrah", 0.0),
            f_row.get("Toplam_Tutar", 0.0),
        ]
        for c_idx, v in enumerate(vals, start=1):
            cell = ws.cell(row=curr_row, column=c_idx, value=v)
            cell.font = Font(name="Calibri", size=10, color="1E293B")
            cell.border = grid_border
            if c_idx in {4, 5, 6}:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx == 7:
                cell.number_format = "#,##0.##"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx in {8, 9}:
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")
        curr_row += 1

    # Firma + Ürün Ayrıntılı Kırılım Tablosu (Hangi firmaya hangi üründen kaç adet gitmiş)
    curr_row += 1
    ws.merge_cells(start_row=curr_row, start_column=1, end_row=curr_row, end_column=9)
    sec2_cell = ws.cell(row=curr_row, column=1, value="2. FİRMA BAZINDA SATILAN ÜRÜNLER VE AYRI AYRI ADETLERİ")
    sec2_cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    sec2_cell.fill = firma_hdr_fill
    sec2_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[curr_row].height = 24
    curr_row += 1

    detail_headers = [
        "Alıcı Firma Unvanı",
        "VKN/TCKN",
        "Ürün / Mal Adı",
        "Stok Kodu",
        "GTİP Kodu",
        "Birim",
        "Fatura Adedi",
        "Satılan Ürün Adedi",
        "Ürün Toplam Tutar",
    ]
    ws.row_dimensions[curr_row].height = 22
    for c_idx, h_text in enumerate(detail_headers, start=1):
        cell = ws.cell(row=curr_row, column=c_idx, value=h_text)
        cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        cell.fill = tbl_hdr_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = grid_border
    curr_row += 1

    for (firm_name, vkn_val), grp in df_firma_urun.groupby(["Alici_Unvani", "Alici_VKN_TCKN"], dropna=False, sort=False):
        for _, u_row in grp.iterrows():
            ws.row_dimensions[curr_row].height = 19
            row_vals = [
                firm_name,
                vkn_val,
                u_row.get("Mal_Hizmet_Grup", ""),
                u_row.get("Stok_Kodu", ""),
                u_row.get("GTIP_Kodu", ""),
                u_row.get("Birim", ""),
                u_row.get("Fatura_Adedi", 0),
                u_row.get("Toplam_Urun_Adedi", 0.0),
                u_row.get("Toplam_Tutar", 0.0),
            ]
            for c_idx, v in enumerate(row_vals, start=1):
                cell = ws.cell(row=curr_row, column=c_idx, value=v)
                cell.font = Font(name="Calibri", size=10, color="1E293B")
                cell.border = grid_border
                if c_idx == 7:
                    cell.number_format = "#,##0"
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif c_idx == 8:
                    cell.number_format = "#,##0.##"
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif c_idx == 9:
                    cell.number_format = "#,##0.00"
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center")
            curr_row += 1

        # Firma ara toplam satırı
        ws.row_dimensions[curr_row].height = 20
        firm_qty_sum = grp["Toplam_Urun_Adedi"].sum()
        firm_amt_sum = grp["Toplam_Tutar"].sum()
        firm_inv_sum = grp["Fatura_Adedi"].sum()
        sub_vals = [
            f"{firm_name} — TOPLAM",
            vkn_val,
            f"{len(grp)} farklı ürün kalemi",
            "",
            "",
            "",
            firm_inv_sum,
            firm_qty_sum,
            firm_amt_sum,
        ]
        for c_idx, v in enumerate(sub_vals, start=1):
            cell = ws.cell(row=curr_row, column=c_idx, value=v)
            cell.font = Font(name="Calibri", size=10, bold=True, color="065F46")
            cell.fill = subtotal_fill
            cell.border = grid_border
            if c_idx == 7:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx == 8:
                cell.number_format = "#,##0.##"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx == 9:
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")
        curr_row += 1

    col_widths = {1: 34, 2: 16, 3: 36, 4: 15, 5: 16, 6: 16, 7: 14, 8: 20, 9: 20}
    for col_idx, w in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


import openpyxl  # noqa: E402


def build_excel_bytes(
    df_firma_urun: pd.DataFrame,
    df_firma: pd.DataFrame,
    df_stok: pd.DataFrame,
    df_kalem: pd.DataFrame,
    df_fatura: pd.DataFrame,
) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_firma.to_excel(writer, sheet_name="Firma_Kalem_Ozeti", index=False)
        df_firma_urun.to_excel(writer, sheet_name="Firma_Urun_Detay", index=False)
        df_stok.to_excel(writer, sheet_name="Stok_Kalem_Ozeti", index=False)
        df_kalem.to_excel(writer, sheet_name="Satis_Kalemleri", index=False)
        df_fatura.to_excel(writer, sheet_name="Fatura_Ozeti", index=False)

        wb = writer.book
        build_dashboard_sheet(wb, df_fatura, df_firma, df_firma_urun)

        style_data_sheet(
            wb["Firma_Kalem_Ozeti"],
            money_cols={"Toplam_Matrah", "Toplam_KDV", "Toplam_Tutar"},
            qty_cols={"Toplam_Urun_Adedi"},
            int_cols={"Fatura_Sayisi", "Toplam_Kalem_Satiri", "Farkli_Urun_Cesidi"},
        )
        style_data_sheet(
            wb["Firma_Urun_Detay"],
            money_cols={"Ort_Birim_Fiyat", "Toplam_Matrah", "Toplam_KDV", "Toplam_Tutar"},
            qty_cols={"Toplam_Urun_Adedi"},
            int_cols={"Fatura_Adedi", "Kalem_Satir_Sayisi"},
        )
        style_data_sheet(
            wb["Stok_Kalem_Ozeti"],
            money_cols={"Toplam_Matrah", "Toplam_KDV", "Toplam_Tutar", "Ort_Birim_Fiyat"},
            qty_cols={"Toplam_Adet_Miktar"},
            int_cols={"Fatura_Adedi", "Satir_Sayisi"},
        )
        style_data_sheet(
            wb["Satis_Kalemleri"],
            money_cols={"Birim_Fiyat", "Matrah", "KDV_Tutari", "Kalem_Toplam", "TL_Matrah"},
            qty_cols={"Miktar"},
            int_cols={"Kalem_Sira"},
        )
        style_data_sheet(
            wb["Fatura_Ozeti"],
            money_cols={"Kalem_Matrah_Toplami", "Fatura_Matrah", "Fatura_KDV", "Fatura_Genel_Toplam"},
            int_cols={"Kalem_Sayisi"},
        )

    buf.seek(0)
    return buf.getvalue()


st.title("📊 Satış e-Fatura Kalem & Firma Dashboard")
st.caption("500+ satış faturası XML veya ZIP dosyasını yükleyerek alıcı firma bazlı toplam satış, ürün kırılımı ve ayrı ayrı satılan adetleri analiz edin.")

with st.sidebar:
    st.header("Ayarlar")
    normalize_names = st.checkbox("Ürün adlarını büyük harf ve boşluk temizliğiyle birleştir", value=True)
    group_by_currency = st.checkbox("Para birimine göre ayrı özetle (TRY / EUR / USD)", value=True)

uploaded_files = st.file_uploader(
    "Satış e-Fatura dosyalarını seçin (.xml veya .zip)",
    type=["xml", "zip"],
    accept_multiple_files=True,
)

if uploaded_files:
    xml_sources = collect_xml_sources(uploaded_files)
    st.info(f"İşlenecek XML fatura sayısı: **{len(xml_sources)}**")

    all_lines: List[Dict] = []
    all_invoices: List[Dict] = []
    errors: List[str] = []

    progress = st.progress(0)
    for idx, (src_name, raw_xml) in enumerate(xml_sources, start=1):
        try:
            lines, inv_summary = parse_invoice_xml(raw_xml, src_name)
            if inv_summary:
                all_invoices.append(inv_summary)
                all_lines.extend(lines)
        except Exception as exc:
            errors.append(f"{src_name}: {exc}")
        progress.progress(idx / max(len(xml_sources), 1))

    if errors:
        with st.expander(f"Hatalı / Atlanan Dosyalar ({len(errors)})"):
            for err in errors:
                st.write(err)

    if all_lines:
        df_kalem = pd.DataFrame(all_lines)
        df_fatura = pd.DataFrame(all_invoices)

        if normalize_names:
            df_kalem["Mal_Hizmet_Grup"] = (
                df_kalem["Mal_Hizmet_Adi"]
                .fillna("")
                .str.strip()
                .str.upper()
            )
        else:
            df_kalem["Mal_Hizmet_Grup"] = df_kalem["Mal_Hizmet_Adi"].fillna("")

        firma_urun_cols = [
            "Alici_VKN_TCKN",
            "Alici_Unvani",
            "Mal_Hizmet_Grup",
            "Stok_Kodu",
            "GTIP_Kodu",
            "Birim_Kodu",
            "Birim",
        ]
        if group_by_currency:
            firma_urun_cols.append("Para_Birimi")

        df_firma_urun = (
            df_kalem.groupby(firma_urun_cols, dropna=False, as_index=False)
            .agg(
                Fatura_Adedi=("Fatura_No", "nunique"),
                Kalem_Satir_Sayisi=("Kalem_Sira", "count"),
                Toplam_Urun_Adedi=("Miktar", "sum"),
                Ort_Birim_Fiyat=("Birim_Fiyat", "mean"),
                Toplam_Matrah=("Matrah", "sum"),
                Toplam_KDV=("KDV_Tutari", "sum"),
                Toplam_Tutar=("Kalem_Toplam", "sum"),
            )
            .sort_values(
                by=["Alici_Unvani", "Toplam_Urun_Adedi", "Toplam_Tutar"],
                ascending=[True, False, False],
            )
        )

        firma_group_cols = ["Alici_VKN_TCKN", "Alici_Unvani"]
        if group_by_currency:
            firma_group_cols.append("Para_Birimi")

        df_firma = (
            df_kalem.groupby(firma_group_cols, dropna=False, as_index=False)
            .agg(
                Fatura_Sayisi=("Fatura_No", "nunique"),
                Toplam_Kalem_Satiri=("Kalem_Sira", "count"),
                Farkli_Urun_Cesidi=("Mal_Hizmet_Grup", "nunique"),
                Toplam_Urun_Adedi=("Miktar", "sum"),
                Toplam_Matrah=("Matrah", "sum"),
                Toplam_KDV=("KDV_Tutari", "sum"),
                Toplam_Tutar=("Kalem_Toplam", "sum"),
            )
            .sort_values(by=["Toplam_Tutar", "Toplam_Kalem_Satiri"], ascending=[False, False])
        )

        stok_group_cols = ["Mal_Hizmet_Grup", "Stok_Kodu", "GTIP_Kodu", "Birim_Kodu", "Birim"]
        if group_by_currency:
            stok_group_cols.append("Para_Birimi")

        df_stok = (
            df_kalem.groupby(stok_group_cols, dropna=False, as_index=False)
            .agg(
                Toplam_Adet_Miktar=("Miktar", "sum"),
                Fatura_Adedi=("Fatura_No", "nunique"),
                Satir_Sayisi=("Kalem_Sira", "count"),
                Toplam_Matrah=("Matrah", "sum"),
                Toplam_KDV=("KDV_Tutari", "sum"),
                Toplam_Tutar=("Kalem_Toplam", "sum"),
                Ort_Birim_Fiyat=("Birim_Fiyat", "mean"),
            )
            .sort_values(by=["Toplam_Matrah", "Toplam_Adet_Miktar"], ascending=[False, False])
        )

        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Toplam Fatura", f"{len(df_fatura):,}")
        c2.metric("Toplam Kalem Satırı", f"{len(df_kalem):,}")
        c3.metric("Farklı Mal/Kalem", f"{df_stok['Mal_Hizmet_Grup'].nunique():,}")
        c4.metric("Farklı Alıcı", f"{df_fatura['Alici_Unvani'].nunique():,}")

        f1, f2 = st.columns(2)
        alici_secim = f1.multiselect(
            "Alıcı Firma Filtrele (Örn. tek firma seçip ürün ve adetlerini gör)",
            options=sorted(df_kalem["Alici_Unvani"].dropna().unique().tolist()),
        )
        urun_arama = f2.text_input("Mal / Hizmet / Stok Kodu / GTİP Ara")

        def apply_filters(df: pd.DataFrame, prod_col: str) -> pd.DataFrame:
            out = df.copy()
            if alici_secim and "Alici_Unvani" in out.columns:
                out = out[out["Alici_Unvani"].isin(alici_secim)]
            if urun_arama.strip() and prod_col in out.columns:
                q = urun_arama.strip().lower()
                mask = out[prod_col].astype(str).str.lower().str.contains(q, na=False)
                if "Stok_Kodu" in out.columns:
                    mask = mask | out["Stok_Kodu"].astype(str).str.lower().str.contains(q, na=False)
                if "GTIP_Kodu" in out.columns:
                    mask = mask | out["GTIP_Kodu"].astype(str).str.lower().str.contains(q, na=False)
                out = out[mask]
            return out

        filtered_firma_urun = apply_filters(df_firma_urun, "Mal_Hizmet_Grup")
        filtered_firma = apply_filters(df_firma, "Alici_Unvani")
        filtered_stok = apply_filters(df_stok, "Mal_Hizmet_Grup")
        filtered_kalem = apply_filters(df_kalem, "Mal_Hizmet_Adi")

        tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
            "🎯 Firma Bazlı Ürün & Adet Kartı",
            "🏢 Firma & Ürün Detay",
            "📊 Firma Genel Özeti",
            "📦 Stok / Kalem Özeti",
            "📋 Satış Kalemleri (Satır Bazlı)",
            "🧾 Fatura Özeti",
        ])

        with tab1:
            st.subheader("Firma Seçimine Göre Toplam Satış ve Ürün Adet Kırılımı")
            firma_listesi = sorted(df_firma_urun["Alici_Unvani"].dropna().unique().tolist())
            default_firma = alici_secim[0] if alici_secim else (firma_listesi[0] if firma_listesi else None)
            secili_tek_firma = st.selectbox("İncelemek İstediğiniz Alıcı Firmayı Seçin", options=firma_listesi, index=firma_listesi.index(default_firma) if default_firma in firma_listesi else 0)

            if secili_tek_firma:
                sub_f = df_firma[df_firma["Alici_Unvani"] == secili_tek_firma]
                sub_u = df_firma_urun[df_firma_urun["Alici_Unvani"] == secili_tek_firma]

                m1, m2, m3, m4 = st.columns(4)
                m1.metric("Bu Firmaya Kesilen Fatura", f"{int(sub_f['Fatura_Sayisi'].sum()):,}")
                m2.metric("Farklı Ürün Çeşidi", f"{len(sub_u):,}")
                m3.metric("Satılan Toplam Adet/Miktar", f"{sub_u['Toplam_Urun_Adedi'].sum():,.2f}")
                m4.metric("Bu Firmaya Toplam Tutar", f"{sub_u['Toplam_Tutar'].sum():,.2f}")

                st.dataframe(
                    sub_u[["Mal_Hizmet_Grup", "Stok_Kodu", "GTIP_Kodu", "Birim", "Fatura_Adedi", "Kalem_Satir_Sayisi", "Toplam_Urun_Adedi", "Ort_Birim_Fiyat", "Toplam_Tutar"]],
                    use_container_width=True,
                    hide_index=True,
                )

        with tab2:
            st.dataframe(filtered_firma_urun, use_container_width=True, hide_index=True)

        with tab3:
            st.dataframe(filtered_firma, use_container_width=True, hide_index=True)

        with tab4:
            st.dataframe(filtered_stok, use_container_width=True, hide_index=True)

        with tab5:
            display_cols = [c for c in filtered_kalem.columns if c not in {"Mal_Hizmet_Grup", "UUID"}]
            st.dataframe(filtered_kalem[display_cols], use_container_width=True, hide_index=True)

        with tab6:
            st.dataframe(df_fatura, use_container_width=True, hide_index=True)

        excel_bytes = build_excel_bytes(
            df_firma_urun,
            df_firma,
            df_stok,
            df_kalem.drop(columns=["Mal_Hizmet_Grup"], errors="ignore"),
            df_fatura,
        )
        st.download_button(
            label="📥 Dashboard'lu Excel (.xlsx) Dosyasını İndir",
            data=excel_bytes,
            file_name="satis_faturalari_firma_urun_dashboard.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        st.warning("Yüklenen dosyalarda geçerli `Invoice` / `InvoiceLine` satırı bulunamadı.")
