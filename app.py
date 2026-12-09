import io
import zipfile
import xml.etree.ElementTree as ET
from typing import Dict, List, Optional, Tuple

import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Satış e-Fatura Kalem & Stok Analizörü",
    page_icon="📄",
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

    # Alıcı bilgisi: öncelik BuyerCustomerParty (ihracat/istisna), yoksa AccountingCustomerParty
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

    # Fatura başlık toplamları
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


def build_excel_bytes(
    df_firma_urun: pd.DataFrame,
    df_firma: pd.DataFrame,
    df_stok: pd.DataFrame,
    df_kalem: pd.DataFrame,
    df_fatura: pd.DataFrame,
) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_firma_urun.to_excel(writer, sheet_name="Firma_Urun_Detay", index=False)
        df_firma.to_excel(writer, sheet_name="Firma_Kalem_Ozeti", index=False)
        df_stok.to_excel(writer, sheet_name="Stok_Kalem_Ozeti", index=False)
        df_kalem.to_excel(writer, sheet_name="Satis_Kalemleri", index=False)
        df_fatura.to_excel(writer, sheet_name="Fatura_Ozeti", index=False)
    buf.seek(0)
    return buf.getvalue()


st.title("📄 Satış e-Fatura Kalem & Stok Ayrıştırıcı")
st.caption("500+ satış faturası XML veya ZIP dosyasını yükleyerek firma bazlı ürün/adet dağılımı, stok/GTİP ve fatura kalem detaylarını analiz edin.")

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

        # 1. Hangi firmaya hangi üründen kaç kalem ve kaç adet gitmiş (Firma + Ürün Detay)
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

        # 2. Firma Genel Özeti (Her firmaya toplam kaç fatura, kaç kalem satırı, kaç çeşit ürün ve toplam kaç adet gitmiş)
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

        # 3. Genel Stok / Kalem Özeti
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
            "Alıcı Firma Filtrele",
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

        tab1, tab2, tab3, tab4, tab5 = st.tabs([
            "🏢 Firma & Ürün Detay (Kalem/Adet)",
            "📊 Firma Genel Özeti",
            "📦 Stok / Kalem Özeti",
            "📋 Satış Kalemleri (Satır Bazlı)",
            "🧾 Fatura Özeti",
        ])

        with tab1:
            st.dataframe(filtered_firma_urun, use_container_width=True, hide_index=True)

        with tab2:
            st.dataframe(filtered_firma, use_container_width=True, hide_index=True)

        with tab3:
            st.dataframe(filtered_stok, use_container_width=True, hide_index=True)

        with tab4:
            display_cols = [c for c in filtered_kalem.columns if c not in {"Mal_Hizmet_Grup", "UUID"}]
            st.dataframe(filtered_kalem[display_cols], use_container_width=True, hide_index=True)

        with tab5:
            st.dataframe(df_fatura, use_container_width=True, hide_index=True)

        excel_bytes = build_excel_bytes(
            df_firma_urun,
            df_firma,
            df_stok,
            df_kalem.drop(columns=["Mal_Hizmet_Grup"], errors="ignore"),
            df_fatura,
        )
        st.download_button(
            label="📥 Tüm Analizi Excel (.xlsx) Olarak İndir",
            data=excel_bytes,
            file_name="satis_faturalari_firma_kalem_stok_analizi.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        st.warning("Yüklenen dosyalarda geçerli `Invoice` / `InvoiceLine` satırı bulunamadı.")
