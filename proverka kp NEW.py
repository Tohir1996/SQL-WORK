# -*- coding: utf-8 -*-
"""
КП ПРОВЕРКА v43 — «Упрощенный КП»: категория качества ва резервни дни просрочки бўйича текшириш.
Асос: фойдаланувчининг «КП ПРОВЕРКА.py» (Audit Pro v42.9.3). Категория қоидалари, 1-кат. 0%,
16803 ни чиқариш, РУЧНОЙ.xlsx ва сақлаш папкаси — ўзгармаган.

v43 (28.12.2026) ўзгаришлари:   # <<< ИЗМЕНЕНО
  1. Категория тўғри, резерв нотўғри бўлса ҳам ҳисоботга чиқади («Резерв хатоси» варағи ва
     «Результат аудита» да «РЕЗЕРВ»).
  2. Резерв ОД + фоизлар (16399) + пеня (16499) бўйича ҳисобланади:
       ОД     = «Остаток ОД / NPL» × ставка
       16399  = («Начисленные проценты» + «Просроченные проценты») × ставка
       16499  = («Остаток на счете начисленной пени 16405» + «Сальдо проср. пени экв - 16405») × ставка
  3. ПИНФЛи бўш кредит ҳисоботдан тушиб қолмайди (Код контрагента бўйича гуруҳланади).
  4. ПИНФЛ «0» / «000…» — бўш деб олинади (бир мижоз бўлиб қолмайди).
  5. РУЧНОЙ.xlsx да такрор DEALID — биттаси (охирги FROMDATE) олинади, қатор кўпаймайди.
  6. Суд: «Из них Судебные ОД» ёки «Просроченые Судебные ОД» (15703) > 0 ва категория < 3 бўлса —
     камида 3-категория, резерв 3-категория (25%) бўйича ҳисобланади.
  7. Списанные қолдиқлар (95413, 91501, 91505 ва «Итого списанные» = 95413+91501+91505)
     ҳисобот охирига қўшилди. Резервга кирмайди (баланседан ташқари).
  10. «Аудит» варағи — фақат категория хатолари. Барча резерв хатолари
      (категория ўзгаргани учун ҳам, ставкага тўғри келмагани учун ҳам) — «Резерв хатоси» варағида.
  11. Сортировка — ПИНФЛ бўйича (ПИНФЛсиз кредитлар охирида).
  12. «Аудит» охирида «Изох»: списанные (95413+91501+91505 > 0) — бўш; «OK» ва «Дата остановки» бўш — бўш;
      «НИЗКАЯ (Контрагент)», «[Кредит N из M]» ёки «Дата остановки» бор — «Автомат»;
      қолганлари — «Ручной». «Формирования резерва после изменения категории» «Аудит» га қайтарилди.
  13. Суд (15703) да қолдиқ ва категория < 3 — «Изох» = «Ручной» (дата остановки ва «Кредит N из M» дан устун,
      списанныедан кейин).
  14. «[Кредит 2 из 2]» ва «Дата остановки» бўш — «Изох» бўш (суд қоидасидан кейин).
  9. Ҳар бир танлаш ойнасидан олдин хабар: қайси файлни танлаш кераклиги (Mac'да сарлавҳа кўринмайди).
  8. РУЧНОЙ файли ойнада сўралади (КП файлидан кейин). «Отмена» босилса — «остановка» устунлари
     бўш қолади. Сақлаш папкаси топилмаса (масалан, Mac) — натижа КП файли ёнига сақланади.
     os.startfile фақат Windows'да.
Созламалар — пастдаги СОЗЛАМАЛАР блокида.
Керак: pip install pandas python-calamine xlsxwriter openpyxl
"""
import os
import re
import sys
import subprocess
import traceback
from datetime import datetime

import numpy as np
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox

# ============================ СОЗЛАМАЛАР ============================  # <<< ИЗМЕНЕНО
TARGET_FOLDER = r"C:\Users\shavkat.arifxodjaev\Desktop\Кредит портфель\ПАЙТОН\СВЕРКА ПОРТФЕЛЯ"
RATES = {1: 0.00, 2: 0.10, 3: 0.25, 4: 0.50, 5: 1.00}   # 1-кат.: 0% (ЦБ бўйича 1% — 0.01 қўйинг)
TOLERANCE = 1000          # сўм: шундан кам резерв фарқи хато ҳисобланмайди
COURT_MIN_CAT = 3         # 15703 (суд) да қолдиқ бўлса — камида шу категория
EXCLUDE_16803 = True      # «Сокр. БС» 16803 — чиқариб ташланади (асл коддагидек)
FILTER_MFO = "1158"       # «МФО» — фақат шу МФО олинади (None / "" бўлса — барчаси)
# =====================================================================


def norm(s):
    return re.sub(r'\s+', ' ', str(s)).strip().lower()


def find_col(df, *names, required=True):
    """Устунни сарлавҳа бўйича топиш: аввал аниқ, кейин бўшлиқ/регистрсиз, кейин бошланиши."""
    cols = {norm(c): c for c in df.columns}
    for n in names:
        if n in df.columns:
            return n
        if norm(n) in cols:
            return cols[norm(n)]
    for n in names:
        for k, c in cols.items():
            if k.startswith(norm(n)):
                return c
    if required:
        raise KeyError(f"Устун топилмади: {names[0]}")
    return None


def num(df, col):
    if col is None:
        return pd.Series(0.0, index=df.index)
    return pd.to_numeric(df[col], errors='coerce').fillna(0.0)


def clean_format(x):
    if pd.isna(x) or str(x).strip().lower() in ['nan', 'none', '']:
        return np.nan
    try:
        return f"{float(x):.0f}"
    except Exception:
        return str(x).strip()


def clean_pinfl(x):                                                   # <<< ИЗМЕНЕНО (4)
    v = clean_format(x)
    if isinstance(v, str) and re.fullmatch(r'0*', v):
        return np.nan
    return v


def get_required_cat(days):
    if days > 365:
        return 5
    elif days > 180:
        return 4
    elif days > 90:
        return 3
    elif days > 30:
        return 2
    return 1


def open_file(path):
    try:
        if sys.platform.startswith('win'):
            os.startfile(path)
        elif sys.platform == 'darwin':
            subprocess.call(['open', path])
    except Exception:
        pass


class UltimateAuditAppV43:
    def __init__(self, root):
        self.root = root
        self.root.title("Audit Pro v43 (Cat 1: 0-30, Cat 2: 31-90, суд ≥ 3)")
        self.root.geometry("440x250")
        self.root.configure(bg='#f4f7f6')
        tk.Label(root, text="🚀 Финальный Аудит: категория + резерв", font=("Segoe UI", 10, "bold"),
                 bg='#f4f7f6').pack(pady=20)
        self.start_btn = tk.Button(root, text="📁 Выбрать файл и запустить", command=self.run_process,
                                   bg='#27ae60', fg='white', font=("Segoe UI", 11, "bold"),
                                   padx=20, pady=15, cursor="hand2", relief="flat")
        self.start_btn.pack(pady=20)

    # ------------------------------------------------------------------
    def load_manual(self, path):
        cols = ['DEALID', 'Дата остановки', 'Коментарии остановки', 'Код качест.остановки']
        if not path or not os.path.exists(path):
            return pd.DataFrame(columns=cols), False
        m_df = pd.read_excel(path, engine='calamine') if path.lower().endswith('.xlsb') else pd.read_excel(path)
        m_df.columns = m_df.columns.astype(str).str.strip()
        for col in ['DEALID', 'FROMDATE', 'COMMENTARY', 'QUALITYCLASSID']:
            if col not in m_df.columns:
                m_df[col] = ""
        if 'TILLDATE' in m_df.columns:
            m_df['TILLDATE_STR'] = m_df['TILLDATE'].astype(str)
            m_df = m_df[m_df['TILLDATE_STR'].str.contains("01.01.3500|3500-01-01", na=False)].copy()
        m_df['FROMDATE'] = pd.to_datetime(m_df['FROMDATE'], errors='coerce').dt.date
        m_df['DEALID'] = m_df['DEALID'].astype(str).str.replace(r'\.0$', '', regex=True).str.strip()
        # <<< ИЗМЕНЕНО (5): битта анкета — битта қатор (охирги FROMDATE)
        m_df = m_df.sort_values('FROMDATE', na_position='first').drop_duplicates('DEALID', keep='last')
        m_df = m_df.rename(columns={'FROMDATE': 'Дата остановки', 'COMMENTARY': 'Коментарии остановки',
                                    'QUALITYCLASSID': 'Код качест.остановки'})
        return m_df[cols].copy(), True

    # ------------------------------------------------------------------
    def run_process(self):
        # <<< ИЗМЕНЕНО (9): ҳар ойнадан олдин қайси файл танланиши айтилади (Mac'да ойна сарлавҳаси кўринмайди)
        messagebox.showinfo("1-қадам", "Сейчас выберите файл:\n«Упрощенный КП …» (.xlsb / .xlsx)")
        file_path = filedialog.askopenfilename(title="1. Выберите файл «Упрощенный КП»",
                                               filetypes=[("Excel Files", "*.xlsb *.xlsx")])
        if not file_path:
            return

        # <<< ИЗМЕНЕНО (8): РУЧНОЙ файли ойнада сўралади
        messagebox.showinfo("2-қадам", "Сейчас выберите файл:\n«РУЧНОЙ» (остановки по анкетам)\n\n"
                                       "Если его нет — нажмите «Отмена».")
        manual_path = filedialog.askopenfilename(
            title="2. Выберите файл «РУЧНОЙ» (Отмена — без него)",
            initialdir=TARGET_FOLDER if os.path.isdir(TARGET_FOLDER) else os.path.dirname(file_path),
            filetypes=[("Excel Files", "*.xlsx *.xls *.xlsb")])

        folder = TARGET_FOLDER if os.path.isdir(TARGET_FOLDER) else os.path.dirname(file_path)   # <<< ИЗМЕНЕНО (8)
        current_time = datetime.now().strftime("%d-%m-%Y_%H-%M")
        file_name = f"ИТОГОВЫЙ_РЕЗУЛЬТАТ_АУДИТА_v43_{current_time}.xlsx"
        save_path = os.path.join(folder, file_name)

        if os.path.exists(save_path):
            try:
                os.rename(save_path, save_path)
            except OSError:
                messagebox.showerror("Ошибка доступа", "Закройте файл в Excel!")
                return

        try:
            self.start_btn.config(state="disabled", text="⌛ Обработка...")
            self.root.update()

            m_subset, manual_found = self.load_manual(manual_path)
            report_df, rez_df, stats = self.audit(file_path, m_subset)
            self.write_excel(save_path, report_df, rez_df, stats)

            open_file(save_path)
            msg = f"Отчет готов!\nФайл сақланди: {save_path}"
            if not manual_found:
                msg += "\n\nРУЧНОЙ файли танланмади — «остановка» устунлари бўш."
            messagebox.showinfo("Готово", msg)

        except Exception:
            print("\n" + "=" * 60)
            print("❌ ХАТОЛИК (Қуйидаги матнни кўчириб олинг):")
            print(traceback.format_exc())
            print("=" * 60 + "\n")
            messagebox.showerror("Ошибка", "Произошла ошибка!\nПожалуйста, посмотрите консоль (Run/Terminal).")
        finally:
            self.start_btn.config(state="normal", text="📁 Выбрать файл и запустить")

    # ------------------------------------------------------------------
    def audit(self, file_path, m_subset):
        df = pd.read_excel(file_path, engine='calamine', header=2)
        df.columns = df.columns.astype(str).str.strip()

        c_bs = find_col(df, 'Сокр. БС', required=False)
        if EXCLUDE_16803 and c_bs:
            df[c_bs] = df[c_bs].astype(str).str.strip()
            df = df[~df[c_bs].str.contains('16803', na=False)].copy()

        c_mfo = find_col(df, 'МФО', 'MFO', required=bool(FILTER_MFO))
        if FILTER_MFO and c_mfo:
            target_mfo = clean_format(FILTER_MFO)
            df = df[df[c_mfo].apply(clean_format) == target_mfo].copy()
        c_pinfl = find_col(df, 'ПИНФЛ')
        c_id = find_col(df, 'Код контрагента')
        c_ank = find_col(df, 'Код анкеты')
        c_kat = find_col(df, 'Код категория качества')
        c_day = find_col(df, 'Макс.факт.кол-во дней просрочки')
        c_debt = find_col(df, 'Общая задолженность + 95413 + 91501+91505', 'Общая задолженность + 95413')
        c_od = find_col(df, 'Остаток ОД / NPL')
        c_type = find_col(df, 'Описание типа коммерческого кредита', required=False)
        # резерв (амалдаги)
        c_r_od = find_col(df, 'Остаток резерва по ОД (эквивалент)')
        c_r_int = find_col(df, 'Остаток резерва по процентам', required=False)
        c_r_pen = find_col(df, 'Остаток резерва по пению', required=False)
        # база
        c_int1 = find_col(df, 'Начисленные проценты', required=False)
        c_int2 = find_col(df, 'Просроченные проценты', required=False)
        c_pen1 = find_col(df, 'Остаток на счете начисленной пени 16405', required=False)
        c_pen2 = find_col(df, 'Сальдо проср. пени экв - 16405', 'Сальдо проср. пени', required=False)
        # суд (15703)
        c_court1 = find_col(df, 'Из них Судебные ОД', required=False)
        c_court2 = find_col(df, 'Просроченые Судебные ОД', 'Просроченные Судебные ОД', required=False)
        # списанные
        c_95413 = find_col(df, 'Остаток 95413 (общий) экв.', required=False)
        c_91501 = find_col(df, 'Остаток 91501 (общий) экв.', required=False)
        c_91505 = find_col(df, 'Остаток 91505 (общий) экв.', required=False)

        df['_debt'] = num(df, c_debt)
        df = df[df['_debt'] > 0].copy()

        df['K_num'] = df[c_kat].fillna("0").astype(str).str.extract(r'(\d+)', expand=False).astype(float).fillna(0)
        df['D_num'] = pd.to_numeric(df[c_day], errors='coerce').fillna(0)
        df['_od'] = num(df, c_od)
        df['_int'] = num(df, c_int1) + num(df, c_int2)
        df['_pen'] = num(df, c_pen1) + num(df, c_pen2)
        df['_r_od'] = num(df, c_r_od)
        df['_r_int'] = num(df, c_r_int)
        df['_r_pen'] = num(df, c_r_pen)
        df['_court'] = num(df, c_court1) + num(df, c_court2)
        df['Списанные 95413'] = num(df, c_95413)
        df['Списанные 91501'] = num(df, c_91501)
        df['Списанные 91505'] = num(df, c_91505)
        df['Итого списанные (95413+91501+91505)'] = df['Списанные 95413'] + df['Списанные 91501'] + df['Списанные 91505']

        df[c_pinfl] = df[c_pinfl].apply(clean_pinfl).astype(object)
        df[c_id] = df[c_id].apply(clean_format).astype(object)
        df[c_ank] = df[c_ank].apply(clean_format).astype(object)

        # <<< ИЗМЕНЕНО (3): мижоз калити — ПИНФЛ, бўлмаса Код контрагента, бўлмаса анкета
        df['_client'] = df[c_pinfl].where(df[c_pinfl].notna(), 'ID_' + df[c_id].fillna('').astype(str))
        df.loc[df['_client'] == 'ID_', '_client'] = 'ANK_' + df[c_ank].fillna('').astype(str)

        df['Кредит_№'] = df.groupby('_client').cumcount() + 1
        df['Всего_кредитов'] = df.groupby('_client')[c_ank].transform('size')

        g = df.dropna(subset=[c_id]).groupby(c_id).agg(MxD_I=('D_num', 'max'), MxK_I=('K_num', 'max'))
        df = df.merge(g, left_on=c_id, right_index=True, how='left')
        g = df.dropna(subset=[c_pinfl]).groupby(c_pinfl).agg(MxD_P=('D_num', 'max'), MxK_P=('K_num', 'max'))
        df = df.merge(g, left_on=c_pinfl, right_index=True, how='left')
        for a, b in [('MxD_I', 'D_num'), ('MxK_I', 'K_num'), ('MxD_P', 'D_num'), ('MxK_P', 'K_num')]:
            df[a] = df[a].fillna(df[b])

        def audit_logic(row):
            kc = row['K_num']
            di, ki = row['MxD_I'], row['MxK_I']
            dp, kp = row['MxD_P'], row['MxK_P']
            court = row['_court'] > 0
            c_num, c_total = int(row['Кредит_№']), int(row['Всего_кредитов'])
            prefix = f"[Кредит {c_num} из {c_total}] " if c_total > 1 else ""

            req_cat_i = get_required_cat(di)
            req_cat_p = get_required_cat(dp)
            req_court = COURT_MIN_CAT if court else 1                                   # <<< ИЗМЕНЕНО (6)
            rec_kat = int(max(req_cat_i, req_cat_p, ki, kp, req_court))

            def lvl(d):
                return ("❌ ОШИБКА", ">365") if d > 365 else ("⚠️ НИЗКАЯ", ">180" if d > 180 else
                                                             (">90" if d > 90 else ">30"))

            if kc < req_cat_i:
                s, t = lvl(di)
                return prefix + f"{s} (Контрагент): Просрочка {t} дн.", "Код контрагента", rec_kat
            if kc < ki:
                return prefix + f"🔍 РАСХОЖДЕНИЕ (Контрагент): Худшая кат. {int(ki)}", "Код контрагента", rec_kat
            if kc < req_cat_p:
                s, t = lvl(dp)
                return prefix + f"{s} (ПИНФЛ): Просрочка {t} дн.", "ПИНФЛ", rec_kat
            if kc < kp:
                return prefix + f"🔍 РАСХОЖДЕНИЕ (ПИНФЛ): Худшая кат. {int(kp)}", "ПИНФЛ", rec_kat
            if kc < req_court:
                return prefix + f"⚖️ СУД (15703): кат. {int(kc)} < {COURT_MIN_CAT}", "Суд 15703", rec_kat
            return prefix + "OK", "-", rec_kat

        if df.empty:
            df['Результат аудита'] = pd.Series(dtype=str)
            df['Источник ошибки'] = pd.Series(dtype=str)
            df['Рекомендованная категория'] = pd.Series(dtype=int)
        else:
            res = df.apply(audit_logic, axis=1, result_type='expand')
            df['Результат аудита'], df['Источник ошибки'], df['Рекомендованная категория'] = res[0], res[1], res[2]

        # <<< ИЗМЕНЕНО (2): резерв ОД + % + пеня, рекомендованная категория бўйича
        rate = df['Рекомендованная категория'].map(RATES).fillna(0.0)
        df['Нужный резерв ОД'] = df['_od'] * rate
        df['Нужный резерв % (16399)'] = df['_int'] * rate
        df['Нужный резерв пеня (16499)'] = df['_pen'] * rate
        df['Нужный резерв итого'] = df['Нужный резерв ОД'] + df['Нужный резерв % (16399)'] + df['Нужный резерв пеня (16499)']
        df['Текущий резерв итого'] = df['_r_od'] + df['_r_int'] + df['_r_pen']
        df['Формирования резерва ОД'] = df['Нужный резерв ОД'] - df['_r_od']
        df['Формирования резерва %'] = df['Нужный резерв % (16399)'] - df['_r_int']
        df['Формирования резерва пеня'] = df['Нужный резерв пеня (16499)'] - df['_r_pen']
        df['Формирования резерва после изменения категории'] = df['Нужный резерв итого'] - df['Текущий резерв итого']
        df['Ставка резерва, %'] = rate * 100

        # <<< ИЗМЕНЕНО (1, 10): резерв хатолари — алоҳида варақ, «Аудит» — фақат категория (резервсиз)
        rez_bad = (df['Формирования резерва ОД'].abs() > TOLERANCE) | \
                  (df['Формирования резерва %'].abs() > TOLERANCE) | \
                  (df['Формирования резерва пеня'].abs() > TOLERANCE)
        cat_bad = ~df['Результат аудита'].str.endswith('OK')
        df['Причина резерва'] = np.where(cat_bad, 'После изменения категории (' + df['Источник ошибки'] + ')',
                                         'Категория OK, резерв не по ставке')

        df = df.merge(m_subset, left_on=c_ank, right_on='DEALID', how='left')
        df = df.rename(columns={'D_num': 'Тек.категория (дни)', 'MxD_I': 'Макс.дни (Контрагент)',
                                'MxD_P': 'Макс.дни (ПИНФЛ)', '_court': 'Суд 15703 (ОД + просроч.)'})

        def order(part):                                                  # <<< ИЗМЕНЕНО (11): ПИНФЛ бўйича
            if part.empty:
                return part
            part = part.copy()
            part['_no_pinfl'] = part[c_pinfl].isna()                     # ПИНФЛсизлар — охирида
            return part.sort_values(['_no_pinfl', c_pinfl, '_client', 'Кредит_№'], na_position='last')

        def izoh(row):                                                    # <<< ИЗМЕНЕНО (12): «Изох»
            res = str(row['Результат аудита'])
            has_date = pd.notna(row['Дата остановки']) and str(row['Дата остановки']).strip() != ''
            if row['Итого списанные (95413+91501+91505)'] > 0:
                return ''
            if row['Суд 15703 (ОД + просроч.)'] > 0 and row['K_num'] < COURT_MIN_CAT:   # <<< ИЗМЕНЕНО (13)
                return 'Ручной'
            if res.endswith('OK') and not has_date:
                return ''
            if res.startswith('[Кредит 2 из 2]') and not has_date:                    # <<< ИЗМЕНЕНО (14)
                return ''
            if ('НИЗКАЯ (Контрагент)' in res
                    or re.match(r'\[Кредит \d+ из \d+\]', res) or has_date):
                return 'Автомат'
            return 'Ручной'

        key = [c for c in [c_mfo, c_pinfl, c_id, c_ank, c_kat] if c]
        tail = ([c_type] if c_type else []) + ['Списанные 95413', 'Списанные 91501', 'Списанные 91505',
                                                'Итого списанные (95413+91501+91505)']   # <<< ИЗМЕНЕНО (7)

        # Аудит: мижозда категория хатоси бўлса — мижознинг барча кредитлари, резерв устунларисиз
        bad_clients = df.loc[cat_bad.values, '_client'].unique()
        audit_cols = key + ['Тек.категория (дни)', 'Макс.дни (Контрагент)', 'Макс.дни (ПИНФЛ)',
                            'Суд 15703 (ОД + просроч.)', 'Результат аудита', 'Источник ошибки',
                            'Дата остановки', 'Коментарии остановки', 'Код качест.остановки',
                            'Рекомендованная категория',
                            'Формирования резерва после изменения категории'] + tail + ['Изох']
        report = order(df[df['_client'].isin(bad_clients)])
        if not report.empty:
            report['Изох'] = report.apply(izoh, axis=1)
        report_df = report.reindex(columns=audit_cols)

        # Резерв хатоси: нужный резерв (рекомендованная категория бўйича) − текущий > допуск
        rez_cols = key + ['Тек.категория (дни)', 'Суд 15703 (ОД + просроч.)', 'Рекомендованная категория',
                          'Ставка резерва, %', 'Причина резерва',
                          'Текущий резерв итого', 'Нужный резерв итого',
                          'Формирования резерва ОД', 'Формирования резерва %', 'Формирования резерва пеня',
                          'Формирования резерва после изменения категории'] + tail
        rez_df = order(df[rez_bad.values]).reindex(columns=rez_cols)

        frm = df.loc[rez_bad.values, 'Формирования резерва после изменения категории']
        stats = [
            ('Кредитов проверено (общая задолженность > 0)', len(df)),
            ('Кредитов с ошибкой категории (лист «Аудит»)', int(cat_bad.sum())),
            ('   из них суд 15703 (кат. < 3)', int((df['Источник ошибки'] == 'Суд 15703').sum())),
            ('Кредитов с ошибкой резерва (лист «Резерв хатоси»)', int(rez_bad.sum())),
            ('   из них категория OK, резерв не по ставке', int((rez_bad & ~cat_bad).sum())),
            ('Доформировать резерв (сумма > 0), сум', float(frm.clip(lower=0).sum())),
            ('Излишний резерв (сумма < 0), сум', float(frm.clip(upper=0).sum())),
            ('Списанные 95413+91501+91505 по всем кредитам, сум', float(df['Итого списанные (95413+91501+91505)'].sum())),
            ('Ставки резерва по категориям', ', '.join(f'{k}: {v:.0%}' for k, v in RATES.items())),
            ('Допуск по резерву, сум', TOLERANCE),
            ('Фильтр по МФО', FILTER_MFO if FILTER_MFO else 'Все'),
            ('Файл КП', os.path.basename(file_path)),
        ]
        return report_df, rez_df, stats

    # ------------------------------------------------------------------
    def write_excel(self, save_path, report_df, rez_df, stats):
        with pd.ExcelWriter(save_path, engine='xlsxwriter',
                            engine_kwargs={'options': {'nan_inf_to_errors': True}}) as writer:
            wb = writer.book
            h_fmt = wb.add_format({'bold': True, 'bg_color': '#4F81BD', 'font_color': 'white', 'border': 1,
                                   'align': 'center', 'valign': 'vcenter', 'text_wrap': True})
            num_fmt = wb.add_format({'num_format': '#,##0.00', 'border': 1})
            cell_fmt = wb.add_format({'border': 1})
            date_fmt = wb.add_format({'num_format': 'dd.mm.yyyy', 'border': 1})
            money = {'Текущий резерв итого', 'Нужный резерв итого', 'Формирования резерва ОД',
                     'Формирования резерва %', 'Формирования резерва пеня',
                     'Формирования резерва после изменения категории', 'Списанные 95413', 'Списанные 91501',
                     'Списанные 91505', 'Итого списанные (95413+91501+91505)', 'Суд 15703 (ОД + просроч.)'}

            def sheet(name, data):
                ws = wb.add_worksheet(name)
                for i, col in enumerate(data.columns):
                    ws.write(0, i, col, h_fmt)
                    ws.set_column(i, i, 18 if col in money else 15)
                ws.set_row(0, 45)
                for r, row in enumerate(data.itertuples(index=False), start=1):
                    for c, (col, val) in enumerate(zip(data.columns, row)):
                        if val is None or (isinstance(val, float) and np.isnan(val)) or val is pd.NaT:
                            ws.write_blank(r, c, None, cell_fmt)
                        elif col in money:
                            ws.write_number(r, c, float(val), num_fmt)
                        elif hasattr(val, 'year'):
                            ws.write_datetime(r, c, datetime(val.year, val.month, val.day), date_fmt)
                        else:
                            ws.write(r, c, val if not isinstance(val, (np.integer, np.floating)) else val.item(), cell_fmt)
                ws.freeze_panes(1, 0)
                ws.autofilter(0, 0, max(len(data), 1), len(data.columns) - 1)

            sheet('Аудит', report_df)
            sheet('Резерв хатоси', rez_df)
            ws = wb.add_worksheet('Свод')
            ws.set_column(0, 0, 55); ws.set_column(1, 1, 25)
            for r, (a, v) in enumerate(stats):
                ws.write(r, 0, a, cell_fmt)
                ws.write(r, 1, v, num_fmt if isinstance(v, float) else cell_fmt)


if __name__ == "__main__":
    root = tk.Tk()
    app = UltimateAuditAppV43(root)
    root.mainloop()
