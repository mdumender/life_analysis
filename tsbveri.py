import pandas as pd
import numpy as np
import streamlit as st
import plotly.express as px
import plotly.graph_objects as go

# Sayfa Genişlik Ayarları
st.set_page_config(page_title="TSB Hayat Dashboard", layout="wide")

# --- 1. RESMİ ŞİRKET LİSTESİ ---
VALID_COMPANIES = [
    "BNP Paribas Cardif Hayat Sigorta AŞ",
    "Demir Sağlık ve Hayat Sigorta AŞ",
    "Zurich Yaşam Sigorta AŞ",
    "Türkiye Katılım Hayat AŞ",
    "Viennalife Emeklilik ve Hayat AŞ",
    "Allianz Hayat ve Emeklilik AŞ",
    "Allianz Yaşam ve Emeklilik AŞ",
    "Anadolu Hayat Emeklilik AŞ",
    "Bereket Emeklilik ve Hayat AŞ",
    "AgeSA Emeklilik ve Hayat AŞ",
    "Axa Hayat ve Emeklilik AŞ",
    "BNP Paribas Cardif Emeklilik AŞ",
    "QNB Sağlık Hayat Sigorta ve Emeklilik AŞ",
    "Fiba Emeklilik ve Hayat AŞ",
    "Garanti Emeklilik ve Hayat AŞ",
    "NN Hayat ve Emeklilik AŞ",
    "Katılım Emeklilik ve Hayat AŞ",
    "Metlife Emeklilik ve Hayat AŞ",
    "Türkiye Hayat ve Emeklilik AŞ",
    "Milli Reasürans TAŞ",
    "VHV Reasürans AŞ",
    "Türk Reasürans AŞ",
    "Türk Katılım Reasürans AŞ"
]

def sort_periods(periods):
    """Excel sekmelerini kronolojik sıraya dizer."""
    def make_sortable(p):
        p_str = str(p).upper().strip()
        if '_' in p_str:
            parts = p_str.split('_')
            if len(parts) == 2 and 'Q' in parts[0]:
                return f"{parts[1]}_{parts[0]}"
        return p_str
    return sorted(periods, key=make_sortable)

# --- 2. GELİŞMİŞ SAYI TEMİZLEME MOTORU ---
def safe_clean_numeric(series):
    """Parantez içindeki negatif sayıları ve Türkçe formatı çözer."""
    def clean_val(val):
        val_str = str(val).strip().replace('\xa0', '')
        if val_str in ['nan', '', '-', 'None', 'nan.0', '0', '0.0']:
            return 0.0
            
        is_negative = False
        if val_str.startswith('(') and val_str.endswith(')'):
            is_negative = True
            val_str = val_str[1:-1]
            
        val_str = val_str.replace(' ', '')
        
        if ',' in val_str:
            val_str = val_str.replace('.', '').replace(',', '.')
        else:
            if val_str.count('.') > 1:
                val_str = val_str.replace('.', '')
                
        try:
            res = float(val_str)
            return -res if is_negative else res
        except:
            return 0.0

    return series.apply(clean_val).astype(float)

# --- 3. TÜRKÇE FİNANSAL FORMATLAYICI (YENİ) ---
def format_tr_currency(val):
    """Sayıları Türkçe finansal standarta göre formatlar: Binlik ayırıcı nokta yapılır."""
    if pd.isna(val) or val == 0:
        return "₺0"
    if val < 0:
        return f"-₺{abs(val):,.0f}".replace(",", ".")
    return f"₺{val:,.0f}".replace(",", ".")

# --- 4. EXCEL OKUMA MOTORU (2 SATIRLI YAPIYA ÖZEL) ---
@st.cache_data
def load_2_layer_tsb_data(file):
    xls = pd.ExcelFile(file)
    all_periods = []
    
    for sheet in xls.sheet_names:
        df_headers = pd.read_excel(file, sheet_name=sheet, nrows=0)
        headers = [str(c).strip().split('.')[0] for c in df_headers.columns]
        
        df_sheet = pd.read_excel(file, sheet_name=sheet, skiprows=[1], header=0)
        df_sheet.columns = headers
        
        if len(df_sheet.columns) >= 3:
            df_sheet = df_sheet.rename(columns={
                df_sheet.columns[0]: "SirketAdi",
                df_sheet.columns[1]: "SirketKodu",
                df_sheet.columns[2]: "SirketTipi"
            })
            
        df_sheet["Period"] = str(sheet).strip()
        all_periods.append(df_sheet)
        
    combined_df = pd.concat(all_periods, ignore_index=True)
    combined_df["SirketAdi"] = combined_df["SirketAdi"].astype(str).str.strip()
    
    filtered_df = combined_df[
        combined_df["SirketAdi"].apply(lambda x: any(valid.lower() in str(x).lower() for valid in VALID_COMPANIES))
    ].copy()
    
    return filtered_df

# --- 5. PANEL ANA GİRİŞİ ---
st.title("📊 TSB Hayat ve Emeklilik Gelişmiş Dashboard")

uploaded_file = st.file_uploader("2 Katmanlı Başlık Olarak Düzenlenmiş Excel Dosyasını Yükleyin", type=["xlsm", "xlsx"])

if uploaded_file:
    df = load_2_layer_tsb_data(uploaded_file)
    
    # 1. Teknik Kâr/Zarar (Kilitli Sütun 4)
    if '4' in df.columns:
        df["TechnicalResult"] = safe_clean_numeric(df['4'])
    else:
        st.error("Sütun başlıklarında '4' kodlu Teknik Kar/Zarar alanı bulunamadı!")
        df["TechnicalResult"] = 0.0

    # 2. Toplam Teknik Gelirler (62 Grubu)
    cols_62 = [c for c in df.columns if c.startswith('62')]
    df["Revenue62"] = 0.0
    for c in cols_62:
        df["Revenue62"] += safe_clean_numeric(df[c])
        
    # 3. Toplam Teknik Giderler (63 Grubu)
    cols_63 = [c for c in df.columns if c.startswith('63')]
    df["Expense63"] = 0.0
    for c in cols_63:
        df["Expense63"] += safe_clean_numeric(df[c])
        
    # 4. Yatırım Gelirleri (623)
    cols_623 = [c for c in df.columns if c.startswith('623')]
    df["Rev623"] = 0.0
    for c in cols_623:
        df["Rev623"] += safe_clean_numeric(df[c])

    # Rasyoların Hesaplanması
    df["TechnicalMargin"] = np.where(df["Revenue62"] == 0, 0.0, df["TechnicalResult"] / df["Revenue62"])
    df["InvestmentDependency"] = np.where(df["Revenue62"] == 0, 0.0, df["Rev623"] / df["Revenue62"])

    # Kronolojik Sıralama
    periods_order = sort_periods(df["Period"].unique())
    latest_period = periods_order[-1]
    
    df['Period'] = pd.Categorical(df['Period'], categories=periods_order, ordered=True)
    df = df.sort_values('Period')
    latest_df = df[df["Period"] == latest_period].copy()

    # SEKMELERİN TANIMLANMASI
    tabs = st.tabs([
        f"Genel Özet ({latest_period} Odağı)", 
        "Top 5 + AgeSA Yol Haritası & Standartlaştırma", 
        "Teknik Marj Trendi", 
        "Yatırım Bağımlılığı Trendi", 
        "Sıralama Değişimi", 
        "Katkı Analizi (Top 3 + AgeSA)", 
        "Ham Veri Seti"
    ])

    # TAB 1: GENEL ÖZET
    with tabs[0]:
        st.subheader(f"Şirket Performans Özeti — Dönem: {latest_period}")
        st.markdown("**Sütun Bazlı Hesaplama Formülü:**")
        st.latex(r"\text{Teknik Marj} = \frac{\text{Net Teknik Kâr (Sütun 4)}}{\text{Toplam Teknik Gelirler (62 Grubu Toplamı)}} \times 100")
        st.markdown("---")
        
        overview_display = latest_df[["SirketAdi", "TechnicalResult", "TechnicalMargin"]].copy()
        overview_display["TechnicalMargin"] = overview_display["TechnicalMargin"] * 100
        
        # Sıralanmış ham veri seti oluşturuluyor
        sorted_overview = overview_display.sort_values("TechnicalResult", ascending=False)
        
        # DÜZELTME: Sprintf hatalarını önlemek için veri seti Pandas Styler ile giydirildi.
        styled_overview = sorted_overview.style.format({
            "TechnicalResult": format_tr_currency,
            "TechnicalMargin": "{:.2f}%"
        })
        
        st.dataframe(
            styled_overview,
            column_config={
                "SirketAdi": st.column_config.TextColumn("Şirket Adı"),
                "TechnicalResult": st.column_config.Column("Teknik Kâr / Zarar"),
                "TechnicalMargin": st.column_config.Column("Teknik Marj"),
            },
            use_container_width=True,
            hide_index=True
        )

    # TAB 2: TOP 5 + AGESA ÖZEL İNCELEME & STANDARTLAŞTIRMA
    with tabs[1]:
        st.subheader("İlk 5 Şirket ve AgeSA'nın Zaman İçindeki Yol Haritası")
        st.markdown("**Kullanılan İleri Analitik Standartlaştırma Formülü (Z-Skor):**")
        st.latex(r"Z = \frac{X - \mu}{\sigma} \quad \longrightarrow \quad \frac{\text{Şirketin İlgili Dönemdeki Kârı} - \text{Şirketin Tarihsel Ortalaması}}{\text{Şirketin Tarihsel Standart Sapması}}")
        st.caption("Yorum: Z-Skorunun '0' olması şirketin kendi ortalamasında gittiğini, '0'ın üzerinde olması kendi standartlarının üzerinde başarılı bir ivme yakaladığını gösterir. Şirket büyüklük farklarını tamamen nötrler.")
        st.markdown("---")
        
        top5_names = list(latest_df.nlargest(5, "TechnicalResult")["SirketAdi"])
        agesa_row = latest_df[latest_df["SirketAdi"].str.contains("AgeSA", case=False, na=False)]
        
        target_companies = list(top5_names)
        if not agesa_row.empty and agesa_row.iloc[0]["SirketAdi"] not in target_companies:
            target_companies.append(agesa_row.iloc[0]["SirketAdi"])
            
        df_roadmap = df[df["SirketAdi"].isin(target_companies)].copy()
        
        df_roadmap["StandardizedResult"] = df_roadmap.groupby("SirketAdi")["TechnicalResult"].transform(
            lambda x: (x - x.mean()) / x.std() if x.std() != 0 else 0.0
        )
        
        col_g1, col_g2 = st.columns(2)
        
        with col_g1:
            st.markdown("### 1. Ham Yol Haritası (Mali Hacim - TL)")
            fig_raw_path = px.line(df_roadmap, x="Period", y="TechnicalResult", color="SirketAdi", markers=True,
                                   title="Şirketlerin Net Kâr/Zarar Değerleri (Mali Boyut Korunarak)")
            fig_raw_path.update_layout(yaxis_title="Teknik Kâr (TL)", xaxis_title="Dönem")
            st.plotly_chart(fig_raw_path, use_container_width=True)
            
        with col_g2:
            st.markdown("### 2. Standartlaştırılmış Yol Haritası (İvme - Z-Skor)")
            fig_std_path = px.line(df_roadmap, x="Period", y="StandardizedResult", color="SirketAdi", markers=True,
                                   title="Şirketlerin Büyüklükten Bağımsız Gerçek Gelişim Performansı")
            fig_std_path.update_layout(yaxis_title="Performans Skoru (Z-Skor)", xaxis_title="Dönem")
            st.plotly_chart(fig_std_path, use_container_width=True)
            
        st.markdown("---")
        latest_roadmap = df_roadmap[df_roadmap["Period"] == latest_period].sort_values("TechnicalResult", ascending=True)
        fig_bar = px.bar(
            latest_roadmap, x="TechnicalResult", y="SirketAdi", orientation="h",
            title=f"Odak Şirketlerin {latest_period} Dönemi Dağılım Karşılaştırması",
            color="TechnicalResult", color_continuous_scale="RdBu"
        )
        fig_bar.update_layout(xaxis_title="Teknik Kâr (TL)", yaxis_title="", coloraxis_showscale=False)
        fig_bar.update_traces(texttemplate='₺%{x:,.0f}', textposition='outside')
        st.plotly_chart(fig_bar, use_container_width=True)

    # TAB 3: TEKNİK MARJ TRENDİ
    with tabs[2]:
        st.subheader("Şirketlerin Dönemsel Teknik Marj Değişimleri")
        st.markdown("**Zaman Serisi Rasyo Formülü:**")
        st.latex(r"\text{Teknik Marj Trendi (\%)} = \frac{\text{Net Teknik Kâr (4)}}{\sum \text{(62 Grubu Sütunları)}} \times 100")
        st.markdown("---")
        
        fig_margin = px.line(df, x="Period", y="TechnicalMargin", color="SirketAdi", markers=True)
        fig_margin.update_layout(yaxis_tickformat='.1%', yaxis_title="Teknik Marj", xaxis_title="Dönem")
        st.plotly_chart(fig_margin, use_container_width=True)

    # TAB 4: YATIRIM BAĞIMLILIĞI TRENDİ
    with tabs[3]:
        st.subheader("Şirketlerin Yatırım Bağımlılığı Trendi")
        st.markdown("**Yatırım Faaliyetleri Rasyo Formülü:**")
        st.latex(r"\text{Yatırım Bağımlılığı Oranı} = \frac{\sum \text{(Yatırım Gelirleri - 623 Kırılımı)}}{\sum \text{(Toplam Teknik Gelirler - 62 Grubu)}} \times 100")
        st.markdown("---")
        
        fig_dep = px.line(df, x="Period", y="InvestmentDependency", color="SirketAdi", markers=True)
        fig_dep.update_layout(yaxis_tickformat='.1%', yaxis_title="Yatırım Bağımlılığı", xaxis_title="Dönem")
        st.plotly_chart(fig_dep, use_container_width=True)

    # TAB 5: SIRALAMA DEĞİŞIMI
    with tabs[4]:
        st.subheader("Sıralama Değişim Grafiği (Bumper Chart)")
        st.markdown("**Sıralama Algoritması Mantığı:**")
        st.latex(r"\text{Sıralama Pozisyonu} = \text{Dönem Bazlı 'Net Teknik Kâr' Büyüklüğü (1 = En Başarılı)}")
        st.markdown("---")
        
        df_rank = df.copy()
        df_rank["Rank"] = df_rank.groupby("Period")["TechnicalResult"].rank(ascending=False, method="min")
        
        focus_cos = ["AgeSA", "Türkiye Hayat", "Anadolu Hayat", "Allianz", "Viennalife"]
        df_rank_filtered = df_rank[df_rank["SirketAdi"].str.contains('|'.join(focus_cos), case=False, na=False)]
        
        fig_evo = px.line(df_rank_filtered, x="Period", y="Rank", color="SirketAdi", markers=True)
        fig_evo.update_yaxes(autorange="reversed", dtick=1, title="Sıralama Pozisyonu")
        fig_evo.update_layout(xaxis_title="Dönem")
        st.plotly_chart(fig_evo, use_container_width=True)

    # TAB 6: KATKI ANALİZİ (WATERFALL)
    with tabs[5]:
        st.subheader(f"En İyi İlk 3 Şirket ve AgeSA — Kırılım Katkı Analizi ({latest_period})")
        st.markdown("**Waterfall Akış Dengesi Formülü:**")
        st.latex(r"\text{Toplam Teknik Gelir (62 Toplamı)} - \text{Toplam Teknik Gider (63 Toplamı)} = \text{Net Teknik Kâr (Sütun 4)}")
        st.markdown("---")
        
        cols_wf = st.columns(len(target_companies))
        
        for idx, co_name in enumerate(target_companies):
            co_data = latest_df[latest_df["SirketAdi"] == co_name]
            if not co_data.empty:
                row = co_data.iloc[0]
                short_name = co_name.split("Emeklilik")[0].split("Sigorta")[0].strip()
                
                fig_wf = go.Figure(go.Waterfall(
                    orientation="v", measure=["relative", "relative", "total"],
                    x=["Gelir (62)", "Gider (63)", "Net Teknik Kâr"],
                    text=[f"₺{row['Revenue62']:,.0f}", f"-₺{row['Expense63']:,.0f}", f"₺{row['TechnicalResult']:,.0f}"],
                    y=[row['Revenue62'], -row['Expense63'], row['TechnicalResult']],
                    textposition="outside",
                    connector={"line": {"color": "gray"}},
                ))
                fig_wf.update_layout(
                    title=f"<b>{short_name}</b>",
                    showlegend=False,
                    margin=dict(l=10, r=10, t=40, b=10),
                    height=360
                )
                cols_wf[idx].plotly_chart(fig_wf, use_container_width=True)

    # TAB 7: HAM VERİ SETİ
    with tabs[6]:
        st.subheader("Tüm Dönemlerin Birleştirilmiş Temiz Veri Seti")
        st.markdown("**Açıklama:** Python'ın arka planda okuduğu matris tablosudur.")
        st.dataframe(df, use_container_width=True)
else:
    st.info("Lütfen analizin başlaması için Excel dosyasını yukarıdan sisteme yükleyin.")