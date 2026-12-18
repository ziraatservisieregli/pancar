# -*- coding: utf-8 -*-
"""
Ereğli Şeker Fabrikası - Karapınar Ziraat Bölge Şefliği
Pancar Tesellüm Birleştirme ve Kota Mutabakat Programı
"""

import io
import os
import re
import sys
import threading
import subprocess
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import numpy as np
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule
from openpyxl.chart import BarChart, Reference


STD_COLS = [
    'KAYNAK DOSYA', 'FİŞ NO', 'PLAKA NO', 'KANTAR', 'KÖY',
    'GRUP', 'SIRA', 'GRUP ID', 'ÇİFTÇİ ADI SOYADI',
    'GİRİŞ TARİHİ', 'ÇIKIŞ TARİHİ', 'DARALI (kg)', 'DARA (kg)',
    'DARASIZ (kg)', 'FİRE (%)', 'FİRESİZ (kg)', 'FİRESİZ (ton)',
    'POLAR (%)', 'BOŞALTMA ŞEKLİ', 'BARKOD'
]


def _normalize_col_name(val):
    if val is None:
        return ''
    return re.sub(r'\s+', ' ', str(val).strip()).upper()


def _read_bytes(file_path):
    with open(file_path, 'rb') as f:
        return io.BytesIO(f.read())


def _find_header_and_kantar(file_path):
    """Dosyanın ilk 15 satırını tarayarak başlık satırını ve kantar adını otomatik tespit eder."""
    wb = openpyxl.load_workbook(_read_bytes(file_path), read_only=True, data_only=True)
    ws = wb.active
    top_texts = []
    header_row_idx = 0
    for r_idx, row in enumerate(ws.iter_rows(max_row=15, values_only=True)):
        norm_vals = [_normalize_col_name(v) for v in row]
        row_joined = ' '.join([v for v in norm_vals if v])
        if r_idx < 5 and row_joined:
            top_texts.append(row_joined)
        has_fis = any('FİŞ NO' in v or 'FIS NO' in v for v in norm_vals)
        has_firesiz = any('FİRESİZ' in v or 'FIRESIZ' in v for v in norm_vals)
        if has_fis and has_firesiz:
            header_row_idx = r_idx
            break
    wb.close()

    banner = ' '.join(top_texts)
    if 'ANKARA' in banner:
        kantar_guess = 'ANKARA'
    elif 'HOTAMIŞ' in banner or 'HOTAMIS' in banner:
        kantar_guess = 'HOTAMIŞ'
    elif 'KARAPINAR' in banner:
        kantar_guess = 'KARAPINAR'
    else:
        kantar_guess = 'MOBİL'
    return header_row_idx, kantar_guess


def parse_delivery_file(file_path):
    """Tek bir kantar / tesellüm Excel dosyasını okur ve standart sütun yapısına dönüştürür."""
    header_row, kantar_default = _find_header_and_kantar(file_path)
    df = pd.read_excel(_read_bytes(file_path), header=header_row, engine='openpyxl')
    df.columns = [re.sub(r'\s+', ' ', str(c).strip()) for c in df.columns]

    # Toplam veya boş satırları filtrele
    fis_col = next((c for c in df.columns if c.upper() in ('FİŞ NO', 'FIS NO')), None)
    firesiz_col = next((c for c in df.columns if c.upper() in ('FİRESİZ', 'FIRESIZ')), None)
    if fis_col is None or firesiz_col is None:
        raise ValueError(f"'{os.path.basename(file_path)}' dosyasında FİŞ NO veya FİRESİZ sütunu bulunamadı.")

    df = df[df[fis_col].notna() & df[firesiz_col].notna()].copy()
    df = df[~df[fis_col].astype(str).str.upper().str.contains('TOPLAM', na=False)].copy()

    source_name = os.path.splitext(os.path.basename(file_path))[0]
    out = pd.DataFrame()
    out['KAYNAK DOSYA'] = [source_name] * len(df)
    out['FİŞ NO'] = pd.to_numeric(df[fis_col], errors='coerce').fillna(df[fis_col])

    plaka_col = next((c for c in df.columns if 'PLAKA' in c.upper()), None)
    out['PLAKA NO'] = df[plaka_col].fillna('').astype(str).str.strip() if plaka_col else ''

    kantar_col = next((c for c in df.columns if c.upper() == 'KANTAR'), None)
    out['KANTAR'] = df[kantar_col].fillna(kantar_default).astype(str).str.strip() if kantar_col else kantar_default

    koy_col = next((c for c in df.columns if c.upper() in ('KÖY', 'KOY')), None)
    out['KÖY'] = df[koy_col].fillna('').astype(str).str.strip() if koy_col else ''

    grup_no_col = next((c for c in df.columns if c.upper() in ('GRUP NO', 'GRUP ID')), None)
    if grup_no_col:
        gid_s = df[grup_no_col].astype(str).str.strip()
        parts = gid_s.str.split('-', n=1, expand=True)
        out['GRUP'] = pd.to_numeric(parts[0], errors='coerce').astype('Int64')
        out['SIRA'] = pd.to_numeric(parts[1], errors='coerce').astype('Int64')
        out['GRUP ID'] = gid_s
    else:
        grup_col = next((c for c in df.columns if c.upper() == 'GRUP'), None)
        sira_col = next((c for c in df.columns if c.upper() == 'SIRA'), None)
        if grup_col is None or sira_col is None:
            raise ValueError(f"'{os.path.basename(file_path)}' dosyasında GRUP / SIRA bilgisi bulunamadı.")
        out['GRUP'] = pd.to_numeric(df[grup_col], errors='coerce').astype('Int64')
        out['SIRA'] = pd.to_numeric(df[sira_col], errors='coerce').astype('Int64')
        out['GRUP ID'] = out['GRUP'].astype(str) + '-' + out['SIRA'].astype(str)

    name_col = next(
        (c for c in df.columns if any(k in c.upper() for k in ('ADI VE SOYADI', 'ADI SOYADI', 'ÇİFTÇİ', 'CIFTCI'))),
        None
    )
    out['ÇİFTÇİ ADI SOYADI'] = df[name_col].fillna('').astype(str).str.strip() if name_col else ''

    giris_col = next((c for c in df.columns if 'GİRİŞ' in c.upper() or 'GIRIS' in c.upper() or c.upper() == 'TARİH' or c.upper() == 'TARIH'), None)
    cikis_col = next((c for c in df.columns if 'ÇIKIŞ' in c.upper() or 'CIKIS' in c.upper()), None)
    out['GİRİŞ TARİHİ'] = pd.to_datetime(df[giris_col], dayfirst=True, errors='coerce') if giris_col else pd.NaT
    out['ÇIKIŞ TARİHİ'] = pd.to_datetime(df[cikis_col], dayfirst=True, errors='coerce') if cikis_col else pd.NaT

    darali_col = next((c for c in df.columns if 'DARALI' in c.upper()), None)
    dara_col = next((c for c in df.columns if c.upper() == 'DARA'), None)
    darasiz_col = next((c for c in df.columns if 'DARASIZ' in c.upper()), None)
    fire_col = next((c for c in df.columns if 'FİRE' in c.upper() or 'FIRE' in c.upper()), None)
    polar_col = next((c for c in df.columns if 'POLAR' in c.upper()), None)
    bos_col = next((c for c in df.columns if 'BOŞ' in c.upper() or 'BOS' in c.upper()), None)
    barkod_col = next((c for c in df.columns if 'BARKOD' in c.upper()), None)

    out['DARALI (kg)'] = pd.to_numeric(df[darali_col], errors='coerce').fillna(0) if darali_col else 0
    out['DARA (kg)'] = pd.to_numeric(df[dara_col], errors='coerce').fillna(0) if dara_col else 0
    out['DARASIZ (kg)'] = pd.to_numeric(df[darasiz_col], errors='coerce').fillna(0) if darasiz_col else 0
    out['FİRE (%)'] = pd.to_numeric(df[fire_col].astype(str).str.replace(',', '.'), errors='coerce').fillna(0) if fire_col else 0
    out['FİRESİZ (kg)'] = pd.to_numeric(df[firesiz_col], errors='coerce').fillna(0)
    out['FİRESİZ (ton)'] = out['FİRESİZ (kg)'] / 1000.0
    out['POLAR (%)'] = pd.to_numeric(df[polar_col].astype(str).str.replace(',', '.'), errors='coerce') if polar_col else np.nan
    out['BOŞALTMA ŞEKLİ'] = df[bos_col].fillna('').astype(str).str.strip() if bos_col else ''
    out['BARKOD'] = df[barkod_col].fillna('').astype(str).str.replace(r'\.0$', '', regex=True).str.strip() if barkod_col else ''

    return out[STD_COLS], source_name


def merge_and_fill_quota(quota_file_path, delivery_file_paths, output_file_path, progress_callback=None):
    """Tüm kantar dosyalarını birleştirir, kota dosyasını doldurur ve çok sekmeli Excel çıktısı üretir."""
    def log(pct, msg):
        if progress_callback:
            progress_callback(pct, msg)

    log(5, "Kantar ve tesellüm dosyaları okunuyor...")
    dfs = []
    source_names = []
    total_files = len(delivery_file_paths)
    for idx, fpath in enumerate(delivery_file_paths, start=1):
        pct = 5 + int((idx / max(total_files, 1)) * 30)
        log(pct, f"Okunuyor ({idx}/{total_files}): {os.path.basename(fpath)}")
        df_part, s_name = parse_delivery_file(fpath)
        dfs.append(df_part)
        source_names.append(s_name)

    all_deliv = pd.concat(dfs, ignore_index=True)

    log(40, "GRUP ID bazında firesiz tonajlar hesaplanıyor...")
    agg_gid = all_deliv.groupby('GRUP ID', as_index=False).agg(
        SEFER_SAYISI=('FİŞ NO', 'count'),
        DARASIZ_KG=('DARASIZ (kg)', 'sum'),
        FIRESIZ_KG=('FİRESİZ (kg)', 'sum'),
        YATAN_TON=('FİRESİZ (ton)', 'sum'),
        CIFTCI_DELIV=('ÇİFTÇİ ADI SOYADI', 'first'),
        KOY_DELIV=('KÖY', 'first')
    )
    yatan_map = dict(zip(agg_gid['GRUP ID'], agg_gid['YATAN_TON']))
    sefer_map = dict(zip(agg_gid['GRUP ID'], agg_gid['SEFER_SAYISI']))

    log(48, "Kota şablon dosyası (Gruplar) açılıyor...")
    wb = openpyxl.load_workbook(_read_bytes(quota_file_path), data_only=False)

    # Kırık dış bağlantıları temizle
    for dn_name in list(wb.defined_names.keys()):
        if dn_name not in ('_xlnm._FilterDatabase', '_xlnm.Print_Area'):
            del wb.defined_names[dn_name]
    if hasattr(wb, '_external_links'):
        wb._external_links = []

    sheet_target = 'Gruplar' if 'Gruplar' in wb.sheetnames else wb.sheetnames[0]
    ws_gruplar = wb[sheet_target]

    thin_side = Side(style='thin', color='000000')
    med_side = Side(style='medium', color='000000')
    hdr_font = Font(name='Calibri', size=11, bold=True, color='000000')
    data_font = Font(name='Calibri', size=11, bold=False, color='000000')
    tot_font = Font(name='Calibri', size=11, bold=True, color='000000')
    center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)

    over_fill = PatternFill(fill_type='solid', fgColor='FCE4D6')
    over_font = Font(name='Calibri', size=11, bold=False, color='9C0006')
    done_fill = PatternFill(fill_type='solid', fgColor='E2EFDA')
    done_font = Font(name='Calibri', size=11, bold=False, color='375623')

    log(55, "Gruplar sayfasındaki boş Yatan Pancar ve Kalan Pancar sütunları dolduruluyor...")
    curr_start = None
    curr_end = None
    farmer_records = []
    matched_gids = set()

    for r in range(1, ws_gruplar.max_row + 1):
        a_val = ws_gruplar.cell(r, 1).value
        if a_val == 2:
            c_j = ws_gruplar.cell(r, 10)
            c_k = ws_gruplar.cell(r, 11)
            c_j.value = 'YATAN\nPANCAR'
            c_k.value = 'KALAN \nPANCAR'
            c_j.font = hdr_font
            c_k.font = hdr_font
            c_j.alignment = center_align
            c_k.alignment = center_align
            c_j.number_format = '#,##0.000'
            c_k.number_format = '#,##0.000'
            c_j.fill = PatternFill(fill_type=None)
            c_k.fill = PatternFill(fill_type=None)
            c_j.border = Border(top=med_side, bottom=med_side, left=thin_side, right=thin_side)
            c_k.border = Border(top=med_side, bottom=med_side, left=thin_side, right=thin_side)
            curr_start = None
            curr_end = None
        elif a_val == 3:
            if curr_start is None:
                curr_start = r
            curr_end = r
            gid_val = ws_gruplar.cell(r, 2).value
            c_j = ws_gruplar.cell(r, 10)
            c_k = ws_gruplar.cell(r, 11)
            i_border = ws_gruplar.cell(r, 9).border
            top_b = i_border.top if i_border and i_border.top else thin_side
            bot_b = i_border.bottom if i_border and i_border.bottom else thin_side
            cell_border = Border(top=top_b, bottom=bot_b, left=thin_side, right=thin_side)
            c_j.border = cell_border
            c_k.border = cell_border
            c_j.fill = PatternFill(fill_type=None)
            c_k.fill = PatternFill(fill_type=None)
            c_j.font = data_font
            c_k.font = data_font
            c_j.alignment = center_align
            c_k.alignment = center_align
            c_j.number_format = '#,##0.000'
            c_k.number_format = '#,##0.000'

            if gid_val is not None:
                gid = str(gid_val).strip()
                matched_gids.add(gid)
                taahhut = float(ws_gruplar.cell(r, 9).value or 0)
                yatan = round(float(yatan_map.get(gid, 0.0)), 3)
                kalan = round(taahhut - yatan, 3)

                c_j.value = yatan
                c_k.value = f"=I{r}-J{r}"

                if kalan < 0:
                    c_k.fill = over_fill
                    c_k.font = over_font
                elif kalan == 0:
                    c_k.fill = done_fill
                    c_k.font = done_font

                farmer_records.append({
                    'GRUP ID': gid,
                    'T.C.': ws_gruplar.cell(r, 3).value,
                    'Üye No': ws_gruplar.cell(r, 4).value,
                    'Sıra': ws_gruplar.cell(r, 5).value,
                    'Adı Soyadı': str(ws_gruplar.cell(r, 8).value).strip() if ws_gruplar.cell(r, 8).value else '',
                    'Baba Adı': str(ws_gruplar.cell(r, 6).value).strip() if ws_gruplar.cell(r, 6).value else '',
                    'Doğum Tarihi': str(ws_gruplar.cell(r, 7).value).strip() if ws_gruplar.cell(r, 7).value else '',
                    'Telefon': ws_gruplar.cell(r, 12).value,
                    'Kantar': str(ws_gruplar.cell(r, 13).value).strip() if ws_gruplar.cell(r, 13).value else 'BELİRTİLMEMİŞ',
                    'Köy': str(ws_gruplar.cell(r, 14).value).strip() if ws_gruplar.cell(r, 14).value else 'BELİRTİLMEMİŞ',
                    'Sorumlu Çavuş': str(ws_gruplar.cell(r, 15).value).strip() if ws_gruplar.cell(r, 15).value else 'BELİRTİLMEMİŞ',
                    'Sefer Sayısı': int(sefer_map.get(gid, 0)),
                    'Taahhüt (ton)': taahhut,
                    'Yatan Pancar (ton)': yatan,
                    'Kalan Pancar (ton)': kalan,
                })
            else:
                c_j.value = None
                c_k.value = None
        elif a_val == 4 and curr_start is not None:
            c_j = ws_gruplar.cell(r, 10)
            c_k = ws_gruplar.cell(r, 11)
            c_j.value = f"=SUM(J{curr_start}:J{curr_end})"
            c_k.value = f"=SUM(K{curr_start}:K{curr_end})"
            c_j.font = tot_font
            c_k.font = tot_font
            c_j.alignment = center_align
            c_k.alignment = center_align
            c_j.number_format = '#,##0.000'
            c_k.number_format = '#,##0.000'
            c_j.fill = PatternFill(fill_type=None)
            c_k.fill = PatternFill(fill_type=None)
            c_j.border = Border(top=med_side, bottom=med_side, left=thin_side, right=thin_side)
            c_k.border = Border(top=med_side, bottom=med_side, left=thin_side, right=thin_side)

    ws_gruplar.column_dimensions['I'].width = 11.5
    ws_gruplar.column_dimensions['J'].width = 14.5
    ws_gruplar.column_dimensions['K'].width = 14.5

    # Ek sekmeler için stiller
    NAVY_HEADER = PatternFill(fill_type='solid', fgColor='1F4E78')
    ZEBRA_FILL = PatternFill(fill_type='solid', fgColor='F4F7FA')
    TOTAL_FILL = PatternFill(fill_type='solid', fgColor='D9E1F2')
    KPI_BG = PatternFill(fill_type='solid', fgColor='EDF2F8')

    WHITE_BOLD = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
    TITLE_FONT = Font(name='Calibri', size=14, bold=True, color='1F4E78')
    SUBTITLE_FONT = Font(name='Calibri', size=10, italic=True, color='4A5568')
    SEC_FONT = Font(name='Calibri', size=11, bold=True, color='1F4E78')
    REG_FONT = Font(name='Calibri', size=10, bold=False, color='1A202C')
    BOLD_FONT = Font(name='Calibri', size=10, bold=True, color='1A202C')
    KPI_LBL_FONT = Font(name='Calibri', size=9, bold=True, color='4A5568')
    KPI_VAL_FONT = Font(name='Calibri', size=13, bold=True, color='1F4E78')

    GRID_BORDER = Border(
        left=Side(style='thin', color='D0D7DE'),
        right=Side(style='thin', color='D0D7DE'),
        top=Side(style='thin', color='D0D7DE'),
        bottom=Side(style='thin', color='D0D7DE')
    )
    TOTAL_BORDER = Border(
        left=Side(style='thin', color='8FAADC'),
        right=Side(style='thin', color='8FAADC'),
        top=Side(style='medium', color='1F4E78'),
        bottom=Side(style='double', color='1F4E78')
    )

    log(68, "Özet ve Dashboard sekmesi hazırlanıyor...")
    ws_dash = wb.create_sheet(title='Özet ve Dashboard')
    ws_dash.views.sheetView[0].showGridLines = True

    log(74, "Çiftçi Bazında Özet sekmesi oluşturuluyor...")
    ws_farmers = wb.create_sheet(title='Çiftçi Bazında Özet')
    ws_farmers.views.sheetView[0].showGridLines = True

    farmer_cols = [
        'GRUP ID', 'T.C.', 'Üye No', 'Sıra', 'Adı Soyadı', 'Baba Adı',
        'Doğum Tarihi', 'Telefon', 'Kantar', 'Köy', 'Sorumlu Çavuş',
        'Sefer Sayısı', 'Taahhüt (ton)', 'Yatan Pancar (ton)',
        'Kalan Pancar (ton)', 'Gerçekleşme (%)', 'Kota Durumu'
    ]
    ws_farmers.append(farmer_cols)
    ws_farmers.row_dimensions[1].height = 28
    for c_idx in range(1, len(farmer_cols) + 1):
        cell = ws_farmers.cell(1, c_idx)
        cell.font = WHITE_BOLD
        cell.fill = NAVY_HEADER
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = GRID_BORDER

    for idx, rec in enumerate(farmer_records, start=2):
        row_vals = [
            rec['GRUP ID'], rec['T.C.'], rec['Üye No'], rec['Sıra'],
            rec['Adı Soyadı'], rec['Baba Adı'], rec['Doğum Tarihi'], rec['Telefon'],
            rec['Kantar'], rec['Köy'], rec['Sorumlu Çavuş'],
            rec['Sefer Sayısı'], rec['Taahhüt (ton)'], rec['Yatan Pancar (ton)'],
            f"=M{idx}-N{idx}",
            f"=IF(M{idx}>0, N{idx}/M{idx}, 0)",
            f'=IF(O{idx}<0, "Kota Aşıldı", IF(O{idx}=0, "Tamamlandı", IF(N{idx}=0, "Teslimat Yok", "Devam Ediyor")))'
        ]
        ws_farmers.append(row_vals)
        fill = ZEBRA_FILL if idx % 2 == 0 else PatternFill(fill_type=None)
        for c_idx in range(1, len(farmer_cols) + 1):
            cell = ws_farmers.cell(idx, c_idx)
            cell.font = REG_FONT
            if fill.fill_type:
                cell.fill = fill
            cell.border = GRID_BORDER
            if c_idx in (1, 2, 3, 4, 7, 8, 9, 17):
                cell.alignment = Alignment(horizontal='center', vertical='center')
            elif c_idx in (5, 6, 10, 11):
                cell.alignment = Alignment(horizontal='left', vertical='center')
            else:
                cell.alignment = Alignment(horizontal='right', vertical='center')

        ws_farmers.cell(idx, 2).number_format = '0'
        ws_farmers.cell(idx, 8).number_format = '0'
        ws_farmers.cell(idx, 12).number_format = '#,##0'
        ws_farmers.cell(idx, 13).number_format = '#,##0.000'
        ws_farmers.cell(idx, 14).number_format = '#,##0.000'
        ws_farmers.cell(idx, 15).number_format = '#,##0.000'
        ws_farmers.cell(idx, 16).number_format = '0.0%'

    last_f_row = len(farmer_records) + 1
    tot_f_row = last_f_row + 1
    ws_farmers.cell(tot_f_row, 1, 'GENEL TOPLAM')
    ws_farmers.cell(tot_f_row, 5, f'=COUNTA(A2:A{last_f_row})&" Üretici"')
    ws_farmers.cell(tot_f_row, 12, f'=SUM(L2:L{last_f_row})')
    ws_farmers.cell(tot_f_row, 13, f'=SUM(M2:M{last_f_row})')
    ws_farmers.cell(tot_f_row, 14, f'=SUM(N2:N{last_f_row})')
    ws_farmers.cell(tot_f_row, 15, f'=SUM(O2:O{last_f_row})')
    ws_farmers.cell(tot_f_row, 16, f'=N{tot_f_row}/M{tot_f_row}')

    ws_farmers.row_dimensions[tot_f_row].height = 24
    for c_idx in range(1, len(farmer_cols) + 1):
        cell = ws_farmers.cell(tot_f_row, c_idx)
        cell.font = BOLD_FONT
        cell.fill = TOTAL_FILL
        cell.border = TOTAL_BORDER
    ws_farmers.cell(tot_f_row, 12).number_format = '#,##0'
    ws_farmers.cell(tot_f_row, 13).number_format = '#,##0.000'
    ws_farmers.cell(tot_f_row, 14).number_format = '#,##0.000'
    ws_farmers.cell(tot_f_row, 15).number_format = '#,##0.000'
    ws_farmers.cell(tot_f_row, 16).number_format = '0.0%'

    ws_farmers.freeze_panes = 'A2'
    ws_farmers.auto_filter.ref = f'A1:Q{last_f_row}'
    ws_farmers.conditional_formatting.add(
        f'O2:O{last_f_row}',
        CellIsRule(operator='lessThan', formula=['0'], stopIfTrue=False, fill=over_fill, font=over_font)
    )
    ws_farmers.conditional_formatting.add(
        f'O2:O{last_f_row}',
        CellIsRule(operator='equal', formula=['0'], stopIfTrue=False, fill=done_fill, font=done_font)
    )

    f_widths = [12, 14, 9, 6, 24, 16, 13, 13, 13, 18, 20, 12, 15, 17, 17, 15, 15]
    for idx, w in enumerate(f_widths, start=1):
        ws_farmers.column_dimensions[get_column_letter(idx)].width = w

    log(82, "Birleştirilmiş Tesellüm sekmesi oluşturuluyor...")
    ws_deliv = wb.create_sheet(title='Birleştirilmiş Tesellüm')
    ws_deliv.views.sheetView[0].showGridLines = True

    deliv_cols = [
        'Sıra No', 'Kaynak Dosya', 'Fiş No', 'Plaka No', 'Kantar', 'Köy',
        'Grup', 'Sıra', 'GRUP ID', 'Çiftçi Adı Soyadı', 'Giriş Tarihi',
        'Çıkış Tarihi', 'Daralı (kg)', 'Dara (kg)', 'Darasız (kg)',
        'Fire (%)', 'Firesiz (kg)', 'Firesiz (ton)', 'Polar (%)',
        'Boşaltma Şekli', 'Barkod'
    ]
    ws_deliv.append(deliv_cols)
    ws_deliv.row_dimensions[1].height = 28
    for c_idx in range(1, len(deliv_cols) + 1):
        cell = ws_deliv.cell(1, c_idx)
        cell.font = WHITE_BOLD
        cell.fill = NAVY_HEADER
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = GRID_BORDER

    deliv_tuples = list(all_deliv.itertuples(index=False, name=None))
    for i, row_data in enumerate(deliv_tuples, start=2):
        giris_dt = row_data[9].to_pydatetime() if pd.notna(row_data[9]) else None
        cikis_dt = row_data[10].to_pydatetime() if pd.notna(row_data[10]) else None
        polar_val = float(row_data[17]) if pd.notna(row_data[17]) else None
        vals = [
            i - 1,
            row_data[0],
            int(row_data[1]) if pd.notna(row_data[1]) and str(row_data[1]).isdigit() else row_data[1],
            row_data[2],
            row_data[3],
            row_data[4],
            int(row_data[5]) if pd.notna(row_data[5]) else None,
            int(row_data[6]) if pd.notna(row_data[6]) else None,
            row_data[7],
            row_data[8],
            giris_dt,
            cikis_dt,
            float(row_data[11]) if pd.notna(row_data[11]) else 0,
            float(row_data[12]) if pd.notna(row_data[12]) else 0,
            float(row_data[13]) if pd.notna(row_data[13]) else 0,
            float(row_data[14]) if pd.notna(row_data[14]) else 0,
            float(row_data[15]) if pd.notna(row_data[15]) else 0,
            round(float(row_data[16]), 3) if pd.notna(row_data[16]) else 0,
            polar_val,
            row_data[18],
            row_data[19]
        ]
        ws_deliv.append(vals)

    for r_idx in range(2, len(deliv_tuples) + 2):
        ws_deliv.cell(r_idx, 11).number_format = 'dd.mm.yyyy hh:mm'
        ws_deliv.cell(r_idx, 12).number_format = 'dd.mm.yyyy hh:mm'
        ws_deliv.cell(r_idx, 13).number_format = '#,##0'
        ws_deliv.cell(r_idx, 14).number_format = '#,##0'
        ws_deliv.cell(r_idx, 15).number_format = '#,##0'
        ws_deliv.cell(r_idx, 16).number_format = '0.00'
        ws_deliv.cell(r_idx, 17).number_format = '#,##0'
        ws_deliv.cell(r_idx, 18).number_format = '#,##0.000'
        if ws_deliv.cell(r_idx, 19).value is not None:
            ws_deliv.cell(r_idx, 19).number_format = '0.00'

    last_d_row = len(deliv_tuples) + 1
    tot_d_row = last_d_row + 1
    ws_deliv.cell(tot_d_row, 1, 'GENEL TOPLAM')
    ws_deliv.cell(tot_d_row, 2, f'=COUNTA(A2:A{last_d_row})&" Sefer"')
    ws_deliv.cell(tot_d_row, 13, f'=SUM(M2:M{last_d_row})')
    ws_deliv.cell(tot_d_row, 14, f'=SUM(N2:N{last_d_row})')
    ws_deliv.cell(tot_d_row, 15, f'=SUM(O2:O{last_d_row})')
    ws_deliv.cell(tot_d_row, 16, f'=AVERAGE(P2:P{last_d_row})')
    ws_deliv.cell(tot_d_row, 17, f'=SUM(Q2:Q{last_d_row})')
    ws_deliv.cell(tot_d_row, 18, f'=SUM(R2:R{last_d_row})')

    for c_idx in range(1, len(deliv_cols) + 1):
        cell = ws_deliv.cell(tot_d_row, c_idx)
        cell.font = BOLD_FONT
        cell.fill = TOTAL_FILL
        cell.border = TOTAL_BORDER
    for c_num in (13, 14, 15, 17):
        ws_deliv.cell(tot_d_row, c_num).number_format = '#,##0'
    ws_deliv.cell(tot_d_row, 16).number_format = '0.00'
    ws_deliv.cell(tot_d_row, 18).number_format = '#,##0.000'

    ws_deliv.freeze_panes = 'A2'
    ws_deliv.auto_filter.ref = f'A1:U{last_d_row}'

    d_widths = [10, 22, 10, 13, 13, 18, 9, 7, 12, 24, 17, 17, 14, 13, 14, 10, 14, 15, 10, 15, 13]
    for idx, w in enumerate(d_widths, start=1):
        ws_deliv.column_dimensions[get_column_letter(idx)].width = w

    # Eşleşmeyen kayıt varsa ayrı sekme ekle
    unmatched_df = agg_gid[~agg_gid['GRUP ID'].isin(matched_gids)].copy()
    if len(unmatched_df) > 0:
        ws_unm = wb.create_sheet(title='Eşleşmeyen Kayıtlar')
        ws_unm.append(['GRUP ID', 'Çiftçi (Kantar)', 'Köy (Kantar)', 'Sefer Sayısı', 'Darasız (kg)', 'Firesiz (kg)', 'Firesiz (ton)'])
        for r_u in unmatched_df.itertuples(index=False):
            ws_unm.append([r_u.GRUP_ID, r_u.CIFTCI_DELIV, r_u.KOY_DELIV, r_u.SEFER_SAYISI, r_u.DARASIZ_KG, r_u.FIRESIZ_KG, round(r_u.YATAN_TON, 3)])

    log(90, "Özet tablolar ve grafikler oluşturuluyor...")
    ws_dash.merge_cells('A1:I1')
    ws_dash['A1'] = 'EREĞLİ ŞEKER FABRİKASI — KARAPINAR ZİRAAT BÖLGE ŞEFLİĞİ'
    ws_dash['A1'].font = TITLE_FONT
    ws_dash['A1'].alignment = Alignment(horizontal='left', vertical='center')
    ws_dash.row_dimensions[1].height = 26

    ws_dash.merge_cells('A2:I2')
    ws_dash['A2'] = f'Birleştirilmiş Tesellüm ve Çiftçi Bazında Pancar Kota Mutabakat Raporu (Oluşturma: {datetime.now().strftime("%d.%m.%Y %H:%M")})'
    ws_dash['A2'].font = SUBTITLE_FONT
    ws_dash['A2'].alignment = Alignment(horizontal='left', vertical='center')
    ws_dash.row_dimensions[2].height = 18

    kpis = [
        ('A', 'B', 'TOPLAM ÜRETİCİ', f"='Çiftçi Bazında Özet'!E{tot_f_row}", '@'),
        ('C', 'C', 'TOPLAM SEFER', f"='Birleştirilmiş Tesellüm'!A{last_d_row}", '#,##0'),
        ('D', 'E', 'TOPLAM TAAHHÜT (TON)', f"='Çiftçi Bazında Özet'!M{tot_f_row}", '#,##0.000'),
        ('F', 'G', 'YATAN PANCAR - FİRESİZ (TON)', f"='Çiftçi Bazında Özet'!N{tot_f_row}", '#,##0.000'),
        ('H', 'H', 'NET KALAN PANCAR (TON)', f"='Çiftçi Bazında Özet'!O{tot_f_row}", '#,##0.000'),
        ('I', 'I', 'GERÇEKLEŞME ORANI', f"='Çiftçi Bazında Özet'!P{tot_f_row}", '0.00%'),
    ]
    ws_dash.row_dimensions[4].height = 18
    ws_dash.row_dimensions[5].height = 26
    for c_start, c_end, lbl, formula_str, num_fmt in kpis:
        if c_start != c_end:
            ws_dash.merge_cells(f'{c_start}4:{c_end}4')
            ws_dash.merge_cells(f'{c_start}5:{c_end}5')
        ws_dash[f'{c_start}4'] = lbl
        ws_dash[f'{c_start}4'].font = KPI_LBL_FONT
        ws_dash[f'{c_start}4'].alignment = Alignment(horizontal='center', vertical='center')
        ws_dash[f'{c_start}5'] = formula_str
        ws_dash[f'{c_start}5'].font = KPI_VAL_FONT
        ws_dash[f'{c_start}5'].alignment = Alignment(horizontal='center', vertical='center')
        ws_dash[f'{c_start}5'].number_format = num_fmt
        s_idx = openpyxl.utils.column_index_from_string(c_start)
        e_idx = openpyxl.utils.column_index_from_string(c_end)
        for r_k in (4, 5):
            for c_k in range(s_idx, e_idx + 1):
                cell_k = ws_dash.cell(r_k, c_k)
                cell_k.fill = KPI_BG
                cell_k.border = GRID_BORDER

    ws_dash['A7'] = '1. BİRLEŞTİRİLEN KANTAR VE TESELLÜM DOSYALARI ÖZETİ'
    ws_dash['A7'].font = SEC_FONT
    ws_dash.row_dimensions[7].height = 22

    src_headers = [
        'Kaynak Dosya', 'Rapor Kapsamı', 'Sefer Sayısı', 'Daralı (ton)',
        'Dara (ton)', 'Darasız (ton)', 'Firesiz (ton)', 'Ort. Fire (%)', 'Pay (%)'
    ]
    ws_dash.row_dimensions[8].height = 24
    for c_idx, h in enumerate(src_headers, start=1):
        cell = ws_dash.cell(8, c_idx, h)
        cell.font = WHITE_BOLD
        cell.fill = NAVY_HEADER
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = GRID_BORDER

    src_tot_row = 9 + len(source_names)
    for idx, src_key in enumerate(source_names, start=9):
        ws_dash.row_dimensions[idx].height = 20
        ws_dash.cell(idx, 1, src_key)
        ws_dash.cell(idx, 2, 'Tesellüm / Kantar Kaydı')
        ws_dash.cell(idx, 3, f'=COUNTIF(\'Birleştirilmiş Tesellüm\'!$B$2:$B${last_d_row}, A{idx})')
        ws_dash.cell(idx, 4, f'=SUMIF(\'Birleştirilmiş Tesellüm\'!$B$2:$B${last_d_row}, A{idx}, \'Birleştirilmiş Tesellüm\'!$M$2:$M${last_d_row})/1000')
        ws_dash.cell(idx, 5, f'=SUMIF(\'Birleştirilmiş Tesellüm\'!$B$2:$B${last_d_row}, A{idx}, \'Birleştirilmiş Tesellüm\'!$N$2:$N${last_d_row})/1000')
        ws_dash.cell(idx, 6, f'=SUMIF(\'Birleştirilmiş Tesellüm\'!$B$2:$B${last_d_row}, A{idx}, \'Birleştirilmiş Tesellüm\'!$O$2:$O${last_d_row})/1000')
        ws_dash.cell(idx, 7, f'=SUMIF(\'Birleştirilmiş Tesellüm\'!$B$2:$B${last_d_row}, A{idx}, \'Birleştirilmiş Tesellüm\'!$R$2:$R${last_d_row})')
        ws_dash.cell(idx, 8, f'=IF(F{idx}>0, (F{idx}-G{idx})/F{idx}, 0)')
        ws_dash.cell(idx, 9, f'=G{idx}/$G${src_tot_row}')
        for c_idx in range(1, 10):
            c = ws_dash.cell(idx, c_idx)
            c.font = REG_FONT
            c.border = GRID_BORDER
            if idx % 2 == 0:
                c.fill = ZEBRA_FILL
        ws_dash.cell(idx, 3).number_format = '#,##0'
        for c_n in (4, 5, 6, 7):
            ws_dash.cell(idx, c_n).number_format = '#,##0.000'
        ws_dash.cell(idx, 8).number_format = '0.00%'
        ws_dash.cell(idx, 9).number_format = '0.0%'

    ws_dash.row_dimensions[src_tot_row].height = 22
    ws_dash.cell(src_tot_row, 1, 'GENEL TOPLAM')
    ws_dash.cell(src_tot_row, 2, f'{len(source_names)} Dosya Birleştirilmiş')
    ws_dash.cell(src_tot_row, 3, f'=SUM(C9:C{src_tot_row-1})')
    ws_dash.cell(src_tot_row, 4, f'=SUM(D9:D{src_tot_row-1})')
    ws_dash.cell(src_tot_row, 5, f'=SUM(E9:E{src_tot_row-1})')
    ws_dash.cell(src_tot_row, 6, f'=SUM(F9:F{src_tot_row-1})')
    ws_dash.cell(src_tot_row, 7, f'=SUM(G9:G{src_tot_row-1})')
    ws_dash.cell(src_tot_row, 8, f'=IF(F{src_tot_row}>0,(F{src_tot_row}-G{src_tot_row})/F{src_tot_row},0)')
    ws_dash.cell(src_tot_row, 9, f'=SUM(I9:I{src_tot_row-1})')
    for c_idx in range(1, 10):
        c = ws_dash.cell(src_tot_row, c_idx)
        c.font = BOLD_FONT
        c.fill = TOTAL_FILL
        c.border = TOTAL_BORDER
    ws_dash.cell(src_tot_row, 3).number_format = '#,##0'
    for c_n in (4, 5, 6, 7):
        ws_dash.cell(src_tot_row, c_n).number_format = '#,##0.000'
    ws_dash.cell(src_tot_row, 8).number_format = '0.00%'
    ws_dash.cell(src_tot_row, 9).number_format = '0.0%'

    # Çavuş Özeti
    c_sec_row = src_tot_row + 2
    ws_dash.cell(c_sec_row, 1, '2. SORUMLU ÇAVUŞ BAZINDA KOTA VE TESLİMAT ÖZETİ').font = SEC_FONT
    ws_dash.row_dimensions[c_sec_row].height = 22

    c_hdr_row = c_sec_row + 1
    cavus_headers = [
        'Sorumlu Çavuş', 'Üretici Sayısı', 'Teslimat Yapan', 'Sefer Sayısı',
        'Taahhüt (ton)', 'Yatan Pancar (ton)', 'Kalan Pancar (ton)', 'Gerçekleşme (%)', 'Durum'
    ]
    ws_dash.row_dimensions[c_hdr_row].height = 24
    for c_idx, h in enumerate(cavus_headers, start=1):
        cell = ws_dash.cell(c_hdr_row, c_idx, h)
        cell.font = WHITE_BOLD
        cell.fill = NAVY_HEADER
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = GRID_BORDER

    df_f_summary = pd.DataFrame(farmer_records)
    cavus_order = (
        df_f_summary.groupby('Sorumlu Çavuş')['Taahhüt (ton)']
        .sum()
        .sort_values(ascending=False)
        .index.tolist()
    )

    c_start_row = c_hdr_row + 1
    for offset, cavus_name in enumerate(cavus_order):
        r_idx = c_start_row + offset
        ws_dash.row_dimensions[r_idx].height = 20
        ws_dash.cell(r_idx, 1, cavus_name)
        ws_dash.cell(r_idx, 2, f'=COUNTIF(\'Çiftçi Bazında Özet\'!$K$2:$K${last_f_row}, A{r_idx})')
        ws_dash.cell(r_idx, 3, f'=COUNTIFS(\'Çiftçi Bazında Özet\'!$K$2:$K${last_f_row}, A{r_idx}, \'Çiftçi Bazında Özet\'!$N$2:$N${last_f_row}, ">0")')
        ws_dash.cell(r_idx, 4, f'=SUMIF(\'Çiftçi Bazında Özet\'!$K$2:$K${last_f_row}, A{r_idx}, \'Çiftçi Bazında Özet\'!$L$2:$L${last_f_row})')
        ws_dash.cell(r_idx, 5, f'=SUMIF(\'Çiftçi Bazında Özet\'!$K$2:$K${last_f_row}, A{r_idx}, \'Çiftçi Bazında Özet\'!$M$2:$M${last_f_row})')
        ws_dash.cell(r_idx, 6, f'=SUMIF(\'Çiftçi Bazında Özet\'!$K$2:$K${last_f_row}, A{r_idx}, \'Çiftçi Bazında Özet\'!$N$2:$N${last_f_row})')
        ws_dash.cell(r_idx, 7, f'=E{r_idx}-F{r_idx}')
        ws_dash.cell(r_idx, 8, f'=IF(E{r_idx}>0, F{r_idx}/E{r_idx}, 0)')
        ws_dash.cell(r_idx, 9, f'=IF(G{r_idx}<0, "Kota Aşıldı", IF(H{r_idx}>=0.9, "Tamamlanmak Üzere", "Devam Ediyor"))')
        for c_idx in range(1, 10):
            c = ws_dash.cell(r_idx, c_idx)
            c.font = REG_FONT
            c.border = GRID_BORDER
            if offset % 2 == 1:
                c.fill = ZEBRA_FILL
        for c_n in (2, 3, 4):
            ws_dash.cell(r_idx, c_n).number_format = '#,##0'
        for c_n in (5, 6, 7):
            ws_dash.cell(r_idx, c_n).number_format = '#,##0.000'
        ws_dash.cell(r_idx, 8).number_format = '0.0%'
        ws_dash.cell(r_idx, 9).alignment = Alignment(horizontal='center', vertical='center')

    c_end_row = c_start_row + len(cavus_order) - 1
    c_tot_row = c_end_row + 1
    ws_dash.row_dimensions[c_tot_row].height = 22
    ws_dash.cell(c_tot_row, 1, 'GENEL TOPLAM')
    for col_i, col_let in [(2, 'B'), (3, 'C'), (4, 'D'), (5, 'E'), (6, 'F'), (7, 'G')]:
        ws_dash.cell(c_tot_row, col_i, f'=SUM({col_let}{c_start_row}:{col_let}{c_end_row})')
    ws_dash.cell(c_tot_row, 8, f'=F{c_tot_row}/E{c_tot_row}')
    ws_dash.cell(c_tot_row, 9, 'Mutabık')
    for c_idx in range(1, 10):
        c = ws_dash.cell(c_tot_row, c_idx)
        c.font = BOLD_FONT
        c.fill = TOTAL_FILL
        c.border = TOTAL_BORDER
    for c_n in (2, 3, 4):
        ws_dash.cell(c_tot_row, c_n).number_format = '#,##0'
    for c_n in (5, 6, 7):
        ws_dash.cell(c_tot_row, c_n).number_format = '#,##0.000'
    ws_dash.cell(c_tot_row, 8).number_format = '0.0%'
    ws_dash.cell(c_tot_row, 9).alignment = Alignment(horizontal='center', vertical='center')

    # Köy Özeti
    v_sec_row = c_tot_row + 2
    ws_dash.cell(v_sec_row, 1, '3. KÖY BAZINDA KOTA VE TESLİMAT ÖZETİ').font = SEC_FONT
    ws_dash.row_dimensions[v_sec_row].height = 22

    v_hdr_row = v_sec_row + 1
    v_headers = [
        'Köy Adı', 'Üretici Sayısı', 'Teslimat Yapan', 'Sefer Sayısı',
        'Taahhüt (ton)', 'Yatan Pancar (ton)', 'Kalan Pancar (ton)', 'Gerçekleşme (%)', 'Durum'
    ]
    ws_dash.row_dimensions[v_hdr_row].height = 24
    for c_idx, h in enumerate(v_headers, start=1):
        cell = ws_dash.cell(v_hdr_row, c_idx, h)
        cell.font = WHITE_BOLD
        cell.fill = NAVY_HEADER
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = GRID_BORDER

    koy_order = (
        df_f_summary.groupby('Köy')['Taahhüt (ton)']
        .sum()
        .sort_values(ascending=False)
        .index.tolist()
    )

    v_start_row = v_hdr_row + 1
    for offset, koy_name in enumerate(koy_order):
        r_idx = v_start_row + offset
        ws_dash.row_dimensions[r_idx].height = 20
        ws_dash.cell(r_idx, 1, koy_name)
        ws_dash.cell(r_idx, 2, f'=COUNTIF(\'Çiftçi Bazında Özet\'!$J$2:$J${last_f_row}, A{r_idx})')
        ws_dash.cell(r_idx, 3, f'=COUNTIFS(\'Çiftçi Bazında Özet\'!$J$2:$J${last_f_row}, A{r_idx}, \'Çiftçi Bazında Özet\'!$N$2:$N${last_f_row}, ">0")')
        ws_dash.cell(r_idx, 4, f'=SUMIF(\'Çiftçi Bazında Özet\'!$J$2:$J${last_f_row}, A{r_idx}, \'Çiftçi Bazında Özet\'!$L$2:$L${last_f_row})')
        ws_dash.cell(r_idx, 5, f'=SUMIF(\'Çiftçi Bazında Özet\'!$J$2:$J${last_f_row}, A{r_idx}, \'Çiftçi Bazında Özet\'!$M$2:$M${last_f_row})')
        ws_dash.cell(r_idx, 6, f'=SUMIF(\'Çiftçi Bazında Özet\'!$J$2:$J${last_f_row}, A{r_idx}, \'Çiftçi Bazında Özet\'!$N$2:$N${last_f_row})')
        ws_dash.cell(r_idx, 7, f'=E{r_idx}-F{r_idx}')
        ws_dash.cell(r_idx, 8, f'=IF(E{r_idx}>0, F{r_idx}/E{r_idx}, 0)')
        ws_dash.cell(r_idx, 9, f'=IF(G{r_idx}<0, "Kota Aşıldı", IF(H{r_idx}>=0.9, "Tamamlanmak Üzere", "Devam Ediyor"))')
        for c_idx in range(1, 10):
            c = ws_dash.cell(r_idx, c_idx)
            c.font = REG_FONT
            c.border = GRID_BORDER
            if offset % 2 == 1:
                c.fill = ZEBRA_FILL
        for c_n in (2, 3, 4):
            ws_dash.cell(r_idx, c_n).number_format = '#,##0'
        for c_n in (5, 6, 7):
            ws_dash.cell(r_idx, c_n).number_format = '#,##0.000'
        ws_dash.cell(r_idx, 8).number_format = '0.0%'
        ws_dash.cell(r_idx, 9).alignment = Alignment(horizontal='center', vertical='center')

    v_end_row = v_start_row + len(koy_order) - 1
    v_tot_row = v_end_row + 1
    ws_dash.row_dimensions[v_tot_row].height = 22
    ws_dash.cell(v_tot_row, 1, 'GENEL TOPLAM')
    for col_i, col_let in [(2, 'B'), (3, 'C'), (4, 'D'), (5, 'E'), (6, 'F'), (7, 'G')]:
        ws_dash.cell(v_tot_row, col_i, f'=SUM({col_let}{v_start_row}:{col_let}{v_end_row})')
    ws_dash.cell(v_tot_row, 8, f'=F{v_tot_row}/E{v_tot_row}')
    ws_dash.cell(v_tot_row, 9, 'Mutabık')
    for c_idx in range(1, 10):
        c = ws_dash.cell(v_tot_row, c_idx)
        c.font = BOLD_FONT
        c.fill = TOTAL_FILL
        c.border = TOTAL_BORDER
    for c_n in (2, 3, 4):
        ws_dash.cell(v_tot_row, c_n).number_format = '#,##0'
    for c_n in (5, 6, 7):
        ws_dash.cell(v_tot_row, c_n).number_format = '#,##0.000'
    ws_dash.cell(v_tot_row, 8).number_format = '0.0%'
    ws_dash.cell(v_tot_row, 9).alignment = Alignment(horizontal='center', vertical='center')

    if len(cavus_order) > 0:
        chart1 = BarChart()
        chart1.type = 'col'
        chart1.style = 10
        chart1.grouping = 'clustered'
        chart1.title = 'Sorumlu Çavuş Bazında Taahhüt ve Yatan Pancar (ton)'
        chart1.y_axis.title = 'Ton'
        chart1.x_axis.title = 'Sorumlu Çavuş'
        data_ref1 = Reference(ws_dash, min_col=5, min_row=c_hdr_row, max_col=6, max_row=c_end_row)
        cats_ref1 = Reference(ws_dash, min_col=1, min_row=c_start_row, max_row=c_end_row)
        chart1.add_data(data_ref1, titles_from_data=True)
        chart1.set_categories(cats_ref1)
        chart1.width = 18
        chart1.height = 11
        ws_dash.add_chart(chart1, 'K7')

    if len(koy_order) > 0:
        top_n = min(12, len(koy_order))
        chart2 = BarChart()
        chart2.type = 'bar'
        chart2.style = 11
        chart2.grouping = 'clustered'
        chart2.title = f'En Yüksek Taahhütlü {top_n} Köy: Taahhüt vs. Yatan Pancar (ton)'
        chart2.x_axis.title = 'Ton'
        data_ref2 = Reference(ws_dash, min_col=5, min_row=v_hdr_row, max_col=6, max_row=v_start_row + top_n - 1)
        cats_ref2 = Reference(ws_dash, min_col=1, min_row=v_start_row, max_row=v_start_row + top_n - 1)
        chart2.add_data(data_ref2, titles_from_data=True)
        chart2.set_categories(cats_ref2)
        chart2.width = 18
        chart2.height = 14
        ws_dash.add_chart(chart2, 'K29')

    dash_widths = [24, 24, 15, 16, 18, 19, 19, 16, 20]
    for idx, w in enumerate(dash_widths, start=1):
        ws_dash.column_dimensions[get_column_letter(idx)].width = w

    log(96, "Excel dosyası diske kaydediliyor...")
    wb.save(output_file_path)
    log(100, "İşlem başarıyla tamamlandı!")

    total_taahhut = df_f_summary['Taahhüt (ton)'].sum()
    total_yatan = df_f_summary['Yatan Pancar (ton)'].sum()
    total_kalan = df_f_summary['Kalan Pancar (ton)'].sum()
    return {
        'total_sefer': len(all_deliv),
        'total_farmers': len(df_f_summary),
        'active_farmers': int((df_f_summary['Yatan Pancar (ton)'] > 0).sum()),
        'total_taahhut': total_taahhut,
        'total_yatan': total_yatan,
        'total_kalan': total_kalan,
        'pct': (total_yatan / total_taahhut * 100) if total_taahhut > 0 else 0,
        'unmatched_gids': len(unmatched_df),
        'output_path': output_file_path,
    }


class PancarApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Ereğli Şeker — Pancar Kantar Birleştirme ve Kota Mutabakat Programı")
        self.root.geometry("820x660")
        self.root.configure(bg="#F4F7FA")
        self.root.resizable(True, True)

        self.quota_path = tk.StringVar()
        self.output_path = tk.StringVar()
        self.delivery_files = []
        self.last_generated_file = None

        self._build_ui()

    def _build_ui(self):
        # Üst Başlık Bandı
        header = tk.Frame(self.root, bg="#1F4E78", height=70)
        header.pack(fill="x")
        header.pack_propagate(False)

        tk.Label(
            header,
            text="PANCAR TESELLÜM BİRLEŞTİRME VE KOTA MUTABAKAT PROGRAMI",
            font=("Segoe UI", 13, "bold"),
            fg="white",
            bg="#1F4E78"
        ).pack(anchor="w", padx=20, pady=(12, 2))

        tk.Label(
            header,
            text="Kantar / Tesellüm Excel dosyalarını birleştirir ve 3 No'lu Kota dosyasındaki boş sütunları otomatik doldurur.",
            font=("Segoe UI", 9),
            fg="#D9E1F2",
            bg="#1F4E78"
        ).pack(anchor="w", padx=20)

        body = tk.Frame(self.root, bg="#F4F7FA")
        body.pack(fill="both", expand=True, padx=20, pady=15)

        # 1. Kutu: Kota Dosyası Seçimi
        f1 = tk.LabelFrame(
            body,
            text=" 1. ADIM: Kota Şablon Dosyasını Seçin (3 Numaralı Dosya - 'Gruplar' Sayfası) ",
            font=("Segoe UI", 10, "bold"),
            fg="#1F4E78",
            bg="#FFFFFF",
            padx=12,
            pady=10
        )
        f1.pack(fill="x", pady=(0, 12))

        row1 = tk.Frame(f1, bg="#FFFFFF")
        row1.pack(fill="x")
        tk.Entry(row1, textvariable=self.quota_path, font=("Segoe UI", 9), state="readonly").pack(
            side="left", fill="x", expand=True, padx=(0, 8), ipady=4
        )
        tk.Button(
            row1,
            text="Kota Dosyası Seç...",
            font=("Segoe UI", 9, "bold"),
            bg="#2F5597",
            fg="white",
            relief="flat",
            padx=14,
            pady=4,
            cursor="hand2",
            command=self.select_quota_file
        ).pack(side="right")

        # 2. Kutu: Kantar / Tesellüm Dosyaları
        f2 = tk.LabelFrame(
            body,
            text=" 2. ADIM: Birleştirilecek Kantar / Tesellüm Dosyalarını Ekleyin (1, 2, 4, 5 No'lu Dosyalar) ",
            font=("Segoe UI", 10, "bold"),
            fg="#1F4E78",
            bg="#FFFFFF",
            padx=12,
            pady=10
        )
        f2.pack(fill="both", expand=True, pady=(0, 12))

        btn_bar = tk.Frame(f2, bg="#FFFFFF")
        btn_bar.pack(fill="x", pady=(0, 8))

        tk.Button(
            btn_bar,
            text="+ Dosyaları Seç (Çoklu)",
            font=("Segoe UI", 9, "bold"),
            bg="#2E7D32",
            fg="white",
            relief="flat",
            padx=12,
            pady=4,
            cursor="hand2",
            command=self.add_delivery_files
        ).pack(side="left", padx=(0, 8))

        tk.Button(
            btn_bar,
            text="Seçili Dosyayı Çıkar",
            font=("Segoe UI", 9),
            bg="#E2E8F0",
            fg="#1A202C",
            relief="flat",
            padx=10,
            pady=4,
            cursor="hand2",
            command=self.remove_selected_delivery
        ).pack(side="left", padx=(0, 8))

        tk.Button(
            btn_bar,
            text="Listeyi Temizle",
            font=("Segoe UI", 9),
            bg="#FEE2E2",
            fg="#991B1B",
            relief="flat",
            padx=10,
            pady=4,
            cursor="hand2",
            command=self.clear_delivery_files
        ).pack(side="left")

        list_frame = tk.Frame(f2, bg="#FFFFFF")
        list_frame.pack(fill="both", expand=True)

        scrollbar = tk.Scrollbar(list_frame)
        scrollbar.pack(side="right", fill="y")

        self.listbox = tk.Listbox(
            list_frame,
            selectmode=tk.EXTENDED,
            font=("Segoe UI", 9),
            bg="#F8FAFC",
            fg="#1A202C",
            yscrollcommand=scrollbar.set,
            height=7,
            relief="solid",
            bd=1
        )
        self.listbox.pack(side="left", fill="both", expand=True)
        scrollbar.config(command=self.listbox.yview)

        # 3. Kutu: Kayıt Yeri
        f3 = tk.LabelFrame(
            body,
            text=" 3. ADIM: Oluşturulacak Nihai Excel Dosyasının Konumu ",
            font=("Segoe UI", 10, "bold"),
            fg="#1F4E78",
            bg="#FFFFFF",
            padx=12,
            pady=10
        )
        f3.pack(fill="x", pady=(0, 12))

        row3 = tk.Frame(f3, bg="#FFFFFF")
        row3.pack(fill="x")
        tk.Entry(row3, textvariable=self.output_path, font=("Segoe UI", 9)).pack(
            side="left", fill="x", expand=True, padx=(0, 8), ipady=4
        )
        tk.Button(
            row3,
            text="Farklı Kaydet...",
            font=("Segoe UI", 9),
            bg="#E2E8F0",
            fg="#1A202C",
            relief="flat",
            padx=12,
            pady=4,
            cursor="hand2",
            command=self.select_output_file
        ).pack(side="right")

        # İlerleme Çubuğu ve İşlem Butonları
        action_frame = tk.Frame(body, bg="#F4F7FA")
        action_frame.pack(fill="x", pady=(2, 8))

        self.run_btn = tk.Button(
            action_frame,
            text="BİRLEŞTİR VE EXCEL DOSYASINI OLUŞTUR",
            font=("Segoe UI", 10, "bold"),
            bg="#1F4E78",
            fg="white",
            relief="flat",
            padx=20,
            pady=8,
            cursor="hand2",
            command=self.start_processing
        )
        self.run_btn.pack(side="left")

        self.open_btn = tk.Button(
            action_frame,
            text="Oluşan Excel'i Aç",
            font=("Segoe UI", 9, "bold"),
            bg="#2E7D32",
            fg="white",
            relief="flat",
            padx=14,
            pady=8,
            state="disabled",
            cursor="hand2",
            command=self.open_generated_excel
        )
        self.open_btn.pack(side="right")

        self.progress = ttk.Progressbar(body, mode="determinate", maximum=100)
        self.progress.pack(fill="x", pady=(4, 4))

        self.status_lbl = tk.Label(
            body,
            text="Hazır. Lütfen kota dosyasını ve kantar dosyalarını seçin.",
            font=("Segoe UI", 9),
            fg="#334155",
            bg="#F4F7FA",
            anchor="w"
        )
        self.status_lbl.pack(fill="x")

        # Sonuç Özeti Kutusu
        self.summary_box = tk.Text(
            body,
            height=6,
            font=("Consolas", 9),
            bg="#FFFFFF",
            fg="#0F172A",
            relief="solid",
            bd=1,
            state="disabled"
        )
        self.summary_box.pack(fill="x", pady=(6, 0))

    def select_quota_file(self):
        path = filedialog.askopenfilename(
            title="Kota Dosyasını Seçin (3 Numaralı Dosya)",
            filetypes=[("Excel Dosyaları", "*.xlsx *.xlsm"), ("Tüm Dosyalar", "*.*")]
        )
        if path:
            self.quota_path.set(path)
            if not self.output_path.get():
                folder = os.path.dirname(path)
                stamp = datetime.now().strftime("%Y-%m-%d_%H%M")
                self.output_path.set(os.path.join(folder, f"Birlesik_Pancar_Kotalari_{stamp}.xlsx"))

    def add_delivery_files(self):
        paths = filedialog.askopenfilename(
            title="Kantar / Tesellüm Dosyalarını Seçin",
            filetypes=[("Excel Dosyaları", "*.xlsx *.xlsm"), ("Tüm Dosyalar", "*.*")]
        )
        for p in paths:
            if p not in self.delivery_files:
                self.delivery_files.append(p)
                self.listbox.insert(tk.END, f"  {os.path.basename(p)}   ({p})")

    def remove_selected_delivery(self):
        sel = list(self.listbox.curselection())
        for idx in reversed(sel):
            self.listbox.delete(idx)
            del self.delivery_files[idx]

    def clear_delivery_files(self):
        self.listbox.delete(0, tk.END)
        self.delivery_files.clear()

    def select_output_file(self):
        path = filedialog.asksaveasfilename(
            title="Nihai Excel Dosyasını Kaydet",
            defaultextension=".xlsx",
            filetypes=[("Excel Dosyası", "*.xlsx")]
        )
        if path:
            self.output_path.set(path)

    def _update_progress(self, pct, msg):
        self.root.after(0, lambda: self._apply_progress(pct, msg))

    def _apply_progress(self, pct, msg):
        self.progress["value"] = pct
        self.status_lbl.config(text=msg)

    def start_processing(self):
        q_path = self.quota_path.get().strip()
        out_path = self.output_path.get().strip()

        if not q_path or not os.path.isfile(q_path):
            messagebox.showwarning("Eksik Dosya", "Lütfen geçerli bir Kota Şablon Dosyası (3 Numaralı Dosya) seçin.")
            return
        if not self.delivery_files:
            messagebox.showwarning("Eksik Dosya", "Lütfen en az bir Kantar / Tesellüm dosyası ekleyin.")
            return
        if not out_path:
            messagebox.showwarning("Kayıt Yeri", "Lütfen oluşturulacak Excel dosyasının kayıt yerini belirleyin.")
            return

        self.run_btn.config(state="disabled")
        self.open_btn.config(state="disabled")
        self.progress["value"] = 0

        t = threading.Thread(target=self._worker, args=(q_path, list(self.delivery_files), out_path), daemon=True)
        t.start()

    def _worker(self, q_path, d_paths, out_path):
        try:
            res = merge_and_fill_quota(q_path, d_paths, out_path, progress_callback=self._update_progress)
            self.last_generated_file = res['output_path']
            self.root.after(0, lambda: self._on_success(res))
        except Exception as exc:
            err_msg = str(exc)
            self.root.after(0, lambda: self._on_error(err_msg))

    def _on_success(self, res):
        self.run_btn.config(state="normal")
        self.open_btn.config(state="normal")
        summary_text = (
            f"MUTABAKAT TAMAMLANDI  ->  {os.path.basename(res['output_path'])}\n"
            f"-----------------------------------------------------------------------\n"
            f"Birleştirilen Sefer Sayısı : {res['total_sefer']:,} sefer  (Eşleşmeyen Grup ID: {res['unmatched_gids']})\n"
            f"Kayıtlı / Aktif Üretici    : {res['total_farmers']:,} kayıtlı / {res['active_farmers']:,} teslimat yapan\n"
            f"Toplam Taahhüt Kotası      : {res['total_taahhut']:,.3f} ton\n"
            f"Yatan Pancar (Firesiz)     : {res['total_yatan']:,.3f} ton  (Gerçekleşme: %{res['pct']:.2f})\n"
            f"Net Kalan Pancar           : {res['total_kalan']:,.3f} ton"
        )
        self.summary_box.config(state="normal")
        self.summary_box.delete("1.0", tk.END)
        self.summary_box.insert(tk.END, summary_text)
        self.summary_box.config(state="disabled")
        messagebox.showinfo("İşlem Tamamlandı", "Tüm dosyalar birleştirildi ve kota tablosu başarıyla dolduruldu!")

    def _on_error(self, err_msg):
        self.run_btn.config(state="normal")
        self.status_lbl.config(text=f"Hata oluştu: {err_msg}")
        messagebox.showerror("Hata", f"İşlem sırasında bir hata oluştu:\n\n{err_msg}")

    def open_generated_excel(self):
        if self.last_generated_file and os.path.isfile(self.last_generated_file):
            if sys.platform.startswith("win"):
                os.startfile(self.last_generated_file)
            elif sys.platform == "darwin":
                subprocess.run(["open", self.last_generated_file])
            else:
                subprocess.run(["xdg-open", self.last_generated_file])


if __name__ == "__main__":
    root = tk.Tk()
    app = PancarApp(root)
    root.mainloop()
