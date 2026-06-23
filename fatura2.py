import streamlit as st
import pandas as pd
import xml.etree.ElementTree as ET
import io

# =========================
# Yardımcı Fonksiyonlar
# =========================

def find_text(element, path, namespaces):
    """XPath ile eleman bulup text döndürür; yoksa '' döner."""
    if element is None:
        return ""
    found = element.find(path, namespaces)
    return (found.text or "") if found is not None else ""

def find_tax_id(party_element, ns):
    """PartyIdentification altında schemeID=VKN/TCKN olan ilk ID'yi bulur."""
    if party_element is None:
        return ""
    for party_id in party_element.findall("cac:PartyIdentification", ns):
        id_elem = party_id.find("cbc:ID", ns)
        if id_elem is not None and id_elem.get("schemeID") in ("VKN", "TCKN"):
            return id_elem.text or ""
    return ""

def translate_unit_code(code):
    """UBL birim kodunu okunur TR metne çevirir."""
    unit_map = {
        'C62': 'Adet', 'NIU': 'Adet', 'KGM': 'Kg', 'GRM': 'Gr',
        'LTR': 'Litre', 'MTR': 'Metre', 'MTK': 'm²', 'MTQ': 'm³',
        'DAY': 'Gün', 'MON': 'Ay', 'SET': 'Set', 'BX': 'Kutu'
    }
    return unit_map.get(code, code or "")

def to_excel(df, sheet_name='Sheet1'):
    """DataFrame'i Excel binary (bytes) olarak döndürür ve kolon genişliklerini ayarlar."""
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)
        ws = writer.sheets[sheet_name]
        for idx, col in enumerate(df.columns, start=1):
            series = df[col].astype(str)
            max_len = min(max(series.map(len).max(), len(str(col))) + 2, 50)
            ws.column_dimensions[chr(64 + idx)].width = max(max_len, 12)
    return output.getvalue()

def _to_float_safe(val):
    """Sayısal metni float'a güvenli çevirme (virgül nokta vb.)."""
    if val is None:
        return 0.0
    s = str(val).strip().replace(" ", "")
    # Bazı UBL'lerde nokta/virgül farklı olabilir
    # Önce binlikleri kaldırmaya gerek olmuyor genelde; yine de virgülü noktaya çevirelim:
    s = s.replace(",", ".")
    try:
        return float(s)
    except:
        return 0.0

# ---- KDV & Tevkifat Toplayıcılar ----

def sum_kdv_totals(root, ns):
    """
    Faturadaki TÜM KDV alt kalemlerini toplar.
    Sadece KDV (TaxScheme ID=0015 veya Name=KDV) olan satırlar alınır.
    """
    total = 0.0
    for ts in root.findall('.//cac:TaxTotal/cac:TaxSubtotal', ns):
        scheme_id = find_text(ts, 'cac:TaxCategory/cac:TaxScheme/cbc:ID', ns)
        scheme_name = (find_text(ts, 'cac:TaxCategory/cac:TaxScheme/cbc:Name', ns) or "").upper()
        if scheme_id != '0015' and scheme_name != 'KDV':
            continue
        amt = _to_float_safe(find_text(ts, 'cbc:TaxAmount', ns))
        total += amt
    return total

def sum_withholding_totals(root, ns):
    """
    Faturadaki TÜM tevkifat toplamlarını toplar (birden fazla WithholdingTaxTotal olabilir).
    """
    total = 0.0
    for wtt in root.findall('.//cac:WithholdingTaxTotal', ns):
        amt = _to_float_safe(find_text(wtt, 'cbc:TaxAmount', ns))
        total += amt
    return total

# =========================
# Ayrıştırma (Parse) Fonksiyonları
# =========================

def parse_invoice_xml_for_kdv(xml_content, ns):
    """Tek bir UBL-TR ALIŞ faturası -> İndirilecek KDV Listesi satırı döndürür."""
    root = ET.fromstring(xml_content)

    invoice_date = find_text(root, 'cbc:IssueDate', ns)
    invoice_id_full = find_text(root, 'cbc:ID', ns)

    invoice_series = ""         # İstenirse seri/numara ayrıştırılabilir
    invoice_number = invoice_id_full

    supplier_party = root.find('cac:AccountingSupplierParty/cac:Party', ns)
    supplier_name = find_text(supplier_party, 'cac:PartyName/cbc:Name', ns)
    supplier_tax_id = find_tax_id(supplier_party, ns)

    item_names = []
    quantities = []
    line_extension_amounts = []

    for line in root.findall('cac:InvoiceLine', ns):
        item_names.append(find_text(line, 'cac:Item/cbc:Name', ns) or "")
        q_elem = line.find('cbc:InvoicedQuantity', ns)
        if q_elem is not None:
            qty = (q_elem.text or "0").strip()
            unit_code = q_elem.get('unitCode', '')
            quantities.append(f"{qty} {translate_unit_code(unit_code).strip()}")
        else:
            quantities.append("0 Adet")

        le_amount = _to_float_safe(find_text(line, 'cbc:LineExtensionAmount', ns))
        line_extension_amounts.append(le_amount)

    total_line_extension = sum(line_extension_amounts)
    formatted_date = pd.to_datetime(invoice_date).strftime('%d.%m.%Y') if invoice_date else ""

    # KDV ve Tevkifat: TÜM alt kalemleri topla
    kdv_value = sum_kdv_totals(root, ns)
    withholding_kdv_value = sum_withholding_totals(root, ns)

    indirilecek_kdv_kismi = kdv_value - withholding_kdv_value
    toplam_indirilecek_kdv = indirilecek_kdv_kismi  # tevkifat düşülmüş hali

    return {
        "Alış Faturasının Tarihi": formatted_date,
        "Alış Faturasının Serisi": invoice_series,
        "Alış Faturasının Sıra No'su": invoice_number,
        "Satıcının Adı-Soyadı / Ünvanı": supplier_name,
        "Satıcının Vergi Kimlik Numarası / TC Kimlik Numarası": supplier_tax_id,
        "Alınan Mal ve/veya Hizmetin Cinsi": ", ".join([x for x in item_names if x]),
        "Alınan Mal ve/veya Hizmetin Miktarı": ", ".join([x for x in quantities if x]),
        "Alınan Mal ve/veya Hizmetin KDV Hariç Tutarı": total_line_extension,
        "KDV'si": kdv_value,  # ← %1 + %10 + %20 vb. hepsi dahil
        "Tevkifatlı Faturanın Tevkifata Tabi Olmayan Ve Bu Dönemde İndirilen Kdv Tutarı":
            indirilecek_kdv_kismi if withholding_kdv_value > 0 else 0.0,
        "2 Nolu Beyannamede Ödenen Kdv Tutarı": withholding_kdv_value,
        "Toplam İndirilen KDV Tutarı": toplam_indirilecek_kdv,
        "GGB Tescil No'su (Alış İthalat İse)": "",
        "Belgenin İndirim Hakkının Kullanıldığı KDV Dönemi":
            pd.to_datetime(invoice_date).strftime('%Y%m') if invoice_date else ""
    }

def parse_invoice_for_stock(xml_content, ns):
    """ALIM faturası satır bazında -> Stok Listesi satırları döndürür."""
    root = ET.fromstring(xml_content)
    invoice_id = find_text(root, 'cbc:ID', ns)
    invoice_date_str = find_text(root, 'cbc:IssueDate', ns)
    formatted_date = pd.to_datetime(invoice_date_str).strftime('%d.%m.%Y') if invoice_date_str else ""

    supplier_party = root.find('cac:AccountingSupplierParty/cac:Party', ns)
    supplier_name = find_text(supplier_party, 'cac:PartyName/cbc:Name', ns)

    stock_rows = []
    for line in root.findall('cac:InvoiceLine', ns):
        q_elem = line.find('cbc:InvoicedQuantity', ns)
        if q_elem is not None:
            qty = (q_elem.text or "0").strip()
            unit_code = q_elem.get('unitCode', '')
            quantity_str = f"{qty} {translate_unit_code(unit_code).strip()}"
        else:
            quantity_str = "0 Adet"

        unit_price = _to_float_safe(find_text(line, 'cac:Price/cbc:PriceAmount', ns))
        stock_rows.append({
            "Fatura No": invoice_id,
            "Fatura Tarihi": formatted_date,
            "Satıcı": supplier_name,
            "Ürün/Hizmet": find_text(line, 'cac:Item/cbc:Name', ns) or "",
            "Miktar": quantity_str,
            "Birim Fiyat": unit_price
        })
    return stock_rows

def parse_sales_invoice_xml(xml_content, ns):
    """Tek bir UBL-TR SATIŞ faturası -> özet satır döndürür."""
    root = ET.fromstring(xml_content)

    invoice_date_str = find_text(root, 'cbc:IssueDate', ns)
    invoice_id = find_text(root, 'cbc:ID', ns)

    invoice_series = invoice_id[:3] if len(invoice_id) > 3 else ""
    invoice_number = invoice_id[3:] if len(invoice_id) > 3 else invoice_id

    customer_party = root.find('cac:AccountingCustomerParty/cac:Party', ns)
    customer_name = find_text(customer_party, 'cac:PartyName/cbc:Name', ns)
    customer_tax_id = find_tax_id(customer_party, ns)

    item_names = [find_text(line, 'cac:Item/cbc:Name', ns) or "" for line in root.findall('cac:InvoiceLine', ns)]

    legal_monetary_total = root.find('cac:LegalMonetaryTotal', ns)
    line_extension_amount = _to_float_safe(find_text(legal_monetary_total, 'cbc:LineExtensionAmount', ns))
    tax_inclusive_amount = _to_float_safe(find_text(legal_monetary_total, 'cbc:TaxInclusiveAmount', ns))
    payable_amount = _to_float_safe(find_text(legal_monetary_total, 'cbc:PayableAmount', ns))

    # Tüm KDV ve tüm tevkifatları topla
    calculated_kdv_total = sum_kdv_totals(root, ns)
    withholding_kdv_total = sum_withholding_totals(root, ns)

    formatted_date = pd.to_datetime(invoice_date_str).strftime('%d.%m.%Y') if invoice_date_str else ""

    return {
        "Fatura Tarihi": formatted_date,
        "Fatura Serisi": invoice_series,
        "Fatura Sıra No": invoice_number,
        "Müşterinin Adı-Soyadı / Ünvanı": customer_name,
        "Müşterinin VKN / TCKN'si": customer_tax_id,
        "Mal ve Hizmetin Cinsi": ", ".join([x for x in item_names if x]),
        "Mal ve Hizmet Toplam Tutarı (KDV Hariç)": line_extension_amount,
        "Hesaplanan KDV Tutarı": calculated_kdv_total,        # ← tüm oranlar dahil
        "Uygulanan KDV Tevkifat Tutarı": withholding_kdv_total,
        "Vergiler Dahil Toplam Tutar": tax_inclusive_amount,
        "Ödenecek Tutar": payable_amount,
    }

# =========================
# Streamlit Arayüzü
# =========================

st.set_page_config(page_title="XML Fatura Dönüştürücü", layout="wide")
st.title("📄 UBL-TR XML Fatura → Excel Dönüştürücü")
st.write(
    "Bu araç, GİB standartlarındaki UBL-TR formatındaki e-Fatura/e-Arşiv XML dosyalarınızı "
    "seçtiğiniz modüle uygun bir Excel dosyasına dönüştürür."
)
st.markdown("---")

modul = st.radio(
    "Modül seçin:",
    ("İndirilecek KDV Listesi Modülü", "Stok Listesi Modülü", "Satış Faturaları Listesi Modülü"),
    horizontal=True, key="modul_secimi"
)

uploaded_files = st.file_uploader(
    "XML formatındaki fatura dosyalarınızı seçin",
    type="xml", accept_multiple_files=True,
    help="Birden fazla fatura dosyası seçebilirsiniz."
)

if uploaded_files:
    ns = {
        'cbc': 'urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2',
        'cac': 'urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2'
    }

    all_data = []
    failed_files = []
    progress_bar = st.progress(0, text="Dosyalar işleniyor...")

    for i, uploaded_file in enumerate(uploaded_files):
        try:
            xml_content = uploaded_file.getvalue()

            if modul == "İndirilecek KDV Listesi Modülü":
                parsed = parse_invoice_xml_for_kdv(xml_content, ns)
                if parsed: all_data.append(parsed)

            elif modul == "Stok Listesi Modülü":
                rows = parse_invoice_for_stock(xml_content, ns)
                if rows: all_data.extend(rows)

            elif modul == "Satış Faturaları Listesi Modülü":
                parsed = parse_sales_invoice_xml(xml_content, ns)
                if parsed: all_data.append(parsed)

        except Exception as e:
            failed_files.append({"dosya_adi": uploaded_file.name, "hata": str(e)})

        progress_bar.progress((i + 1) / len(uploaded_files), text=f"Dosyalar işleniyor... ({i+1}/{len(uploaded_files)})")

    progress_bar.empty()

    if not all_data:
        st.warning("Seçilen modüle uygun veri bulunamadı veya tüm dosyalar hatalı.")
    else:
        if modul == "İndirilecek KDV Listesi Modülü":
            st.success(f"{len(all_data)} adet alış faturası işlendi!")
            df = pd.DataFrame(all_data)
            df.insert(0, 'Sıra No', range(1, len(df) + 1))
            desired_cols = [
                "Sıra No", "Alış Faturasının Tarihi", "Alış Faturasının Serisi",
                "Alış Faturasının Sıra No'su", "Satıcının Adı-Soyadı / Ünvanı",
                "Satıcının Vergi Kimlik Numarası / TC Kimlik Numarası",
                "Alınan Mal ve/veya Hizmetin Cinsi", "Alınan Mal ve/veya Hizmetin Miktarı",
                "Alınan Mal ve/veya Hizmetin KDV Hariç Tutarı", "KDV'si",
                "Tevkifatlı Faturanın Tevkifata Tabi Olmayan Ve Bu Dönemde İndirilen Kdv Tutarı",
                "2 Nolu Beyannamede Ödenen Kdv Tutarı", "Toplam İndirilen KDV Tutarı",
                "GGB Tescil No'su (Alış İthalat İse)",
                "Belgenin İndirim Hakkının Kullanıldığı KDV Dönemi"
            ]

            col1, col2, col3 = st.columns(3)
            col1.metric("Toplam Fatura", f"{len(df)}")
            col2.metric("Toplam KDV Hariç Tutar", f"{df['Alınan Mal ve/veya Hizmetin KDV Hariç Tutarı'].sum():,.2f} TL")
            col3.metric("Toplam İndirilecek KDV", f"{df['Toplam İndirilen KDV Tutarı'].sum():,.2f} TL")

            st.dataframe(df[desired_cols])
            excel_data = to_excel(df[desired_cols], sheet_name='Indirilecek_KDV_Listesi')
            st.download_button("📥 İndirilecek KDV Excel'ini İndir", excel_data, "indirilecek_kdv_listesi.xlsx")

        elif modul == "Stok Listesi Modülü":
            st.success(f"Toplam {len(all_data)} adet ürün/hizmet satırı oluşturuldu!")
            df = pd.DataFrame(all_data)
            desired_cols = ["Fatura No", "Fatura Tarihi", "Satıcı", "Ürün/Hizmet", "Miktar", "Birim Fiyat"]
            st.dataframe(df[desired_cols])
            excel_data = to_excel(df[desired_cols], sheet_name='Stok_Listesi')
            st.download_button("📥 Stok Listesi Excel'ini İndir", excel_data, "stok_listesi.xlsx")

        elif modul == "Satış Faturaları Listesi Modülü":
            st.success(f"{len(all_data)} adet satış faturası işlendi!")
            df = pd.DataFrame(all_data)
            df.insert(0, 'Sıra No', range(1, len(df) + 1))
            desired_cols = [
                "Sıra No", "Fatura Tarihi", "Fatura Serisi", "Fatura Sıra No",
                "Müşterinin Adı-Soyadı / Ünvanı", "Müşterinin VKN / TCKN'si",
                "Mal ve Hizmetin Cinsi", "Mal ve Hizmet Toplam Tutarı (KDV Hariç)",
                "Hesaplanan KDV Tutarı", "Uygulanan KDV Tevkifat Tutarı",
                "Vergiler Dahil Toplam Tutar", "Ödenecek Tutar"
            ]

            col1, col2, col3 = st.columns(3)
            col1.metric("Toplam Fatura", f"{len(df)}")
            col2.metric("Toplam Satış (KDV Hariç)", f"{df['Mal ve Hizmet Toplam Tutarı (KDV Hariç)'].sum():,.2f} TL")
            col3.metric("Toplam Ödenecek Tutar", f"{df['Ödenecek Tutar'].sum():,.2f} TL")

            st.dataframe(df[desired_cols])
            excel_data = to_excel(df[desired_cols], sheet_name='Satis_Faturalari_Listesi')
            st.download_button("📥 Satış Listesi Excel'ini İndir", excel_data, "satis_faturalari_listesi.xlsx")

    if 'failed_files' in locals() and failed_files:
        with st.expander("⚠️ İşlenemeyen dosyalar"):
            for err in failed_files:
                st.error(f"**Dosya:** {err['dosya_adi']} | **Hata:** {err['hata']}")
