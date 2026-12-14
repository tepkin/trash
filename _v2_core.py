
# ==========================================================
# v2: ДОМЕННАЯ КОНФИГУРАЦИЯ БИЛЛИНГОВОЙ СВЕРКИ
# ==========================================================

# Ключевые столбцы, типичные для выгрузок биллинга
BILLING_KEY_COLUMNS = ["PERIOD", "HOUSE_ID", "KP", "SERV_ID"]

# Финансовые атрибуты начислений — лист «Атрибуты»
ATTR_COLUMNS = ["NACH_ALL_SUM", "PREF_SUM", "CALC_SUM", "SUBS_SUM", "NACH_SUM"]

# Допуск по умолчанию для финансовых атрибутов (копейки)
DEFAULT_ATTR_TOLERANCE = 0.05

# Столбцы-описания, которые разумно перевести в «Игнор» автоматически
BILLING_INFO_COLUMNS = ["ADDRESS", "EPD_TYPE", "UK_NAME", "SERV_NAME", "UNITS", "TERRIT", "POSTAV"]


def apply_billing_wizard(column_configs):
    """
    Интеллектуальная автонастройка ролей столбцов под домен биллинга.
    Возвращает список сообщений о применённых правилах.
    """
    applied = []
    names = {cfg.name for cfg in column_configs}

    used_keys = [c for c in BILLING_KEY_COLUMNS if c in names]
    if used_keys:
        for cfg in column_configs:
            if cfg.name in used_keys:
                cfg.is_key.set(True)
        applied.append("Ключи: " + ", ".join(used_keys))

    for cfg in column_configs:
        if cfg.name in ATTR_COLUMNS and not cfg.is_key.get():
            cur = str(cfg.number_tolerance.get()).strip()
            if cur in ("", "0", "0.0"):
                cfg.number_tolerance.set(str(DEFAULT_ATTR_TOLERANCE))
            applied.append(f"Допуск ±{DEFAULT_ATTR_TOLERANCE:g}: {cfg.name}")

    for cfg in column_configs:
        if cfg.name in BILLING_INFO_COLUMNS and not cfg.is_key.get():
            cfg.ignore_compare.set(True)
            applied.append("Игнор (описание): " + cfg.name)

    return applied


# ==========================================================
# v2: УМНОЕ ЧТЕНИЕ CSV (разделитель | и не только)
# ==========================================================

CSV_SEPARATORS = ["|", ";", "\t", ","]
CSV_ENCODINGS = ["utf-8-sig", "cp1251", "utf-8"]


def sniff_csv_params(filepath):
    """Определяет разделитель и кодировку CSV-файла по заголовку."""
    for enc in CSV_ENCODINGS:
        try:
            with open(filepath, "r", encoding=enc, newline="") as f:
                first_line = f.readline()
            if not first_line.strip():
                continue
            counts = {sep: first_line.count(sep) for sep in CSV_SEPARATORS}
            best_sep = max(counts, key=lambda s: counts[s])
            if counts[best_sep] == 0:
                best_sep = "|"
            return enc, best_sep
        except Exception:
            continue
    return "cp1251", "|"


def is_csv_path(filepath):
    return str(filepath).lower().endswith(".csv")


# ==========================================================
# v2: РАЗБОР СТРОКИ РЕЗУЛЬТАТА СРАВНЕНИЯ («v1 -> v2»)
# ==========================================================

_ARROW = " -> "
_DELTA_MARK = " (Δ "


def parse_pair(text):
    """
    Разбирает объединённую ячейку результата 'v1 -> v2 (Δ d)' на пару чисел.
    Пустые значения считаются нулями. Возвращает (v1, v2) или None.
    """
    if text is None:
        return None
    s = str(text)
    if _DELTA_MARK in s:
        s = s.split(_DELTA_MARK)[0]
    if _ARROW in s:
        a, b = s.split(_ARROW, 1)
    else:
        a, b = s, s

    def num(x):
        x = x.strip().replace(",", ".")
        if x == "" or x.lower() in ("nan", "none"):
            return 0.0
        try:
            return float(x)
        except ValueError:
            return None

    na, nb = num(a), num(b)
    if na is None or nb is None:
        return None
    return na, nb


# ==========================================================
# v2: АТРИБУТНЫЙ АНАЛИЗ (лист «Атрибуты»)
# ==========================================================

def build_attribute_df(result_df, key_cols, attr_cols, stats=None):
    """
    По каждой услуге (уникальность SERV_ID; если его нет —
    по первому ключевому столбцу) считает суммарные расхождения
    по финансовым атрибутам: Σ|Δ|, Σ(нов-стар), доли от общего расхождения.
    """
    if result_df is None or len(result_df) == 0:
        return pd.DataFrame()

    attrs = [c for c in attr_cols if c in result_df.columns]
    if not attrs:
        return pd.DataFrame()

    group_col = "SERV_ID" if "SERV_ID" in result_df.columns else (
        key_cols[0] if key_cols else None
    )
    if group_col is None:
        return pd.DataFrame()

    rows_map = {}
    status_all = result_df["Статус"] if "Статус" in result_df.columns else None

    values_by_col = {c: result_df[c].tolist() for c in attrs}
    serv_list = result_df[group_col].tolist()
    status_list = status_all.tolist() if status_all is not None else [""] * len(result_df)

    for i in range(len(result_df)):
        serv_raw = serv_list[i]
        serv = str(serv_raw).strip()
        if serv.endswith(".0"):
            serv = serv[:-2]
        st = str(status_list[i])
        rec = rows_map.setdefault(serv, {"serv": serv_raw, "total": 0, "mismatch": 0})
        rec["total"] += 1
        if st == "Есть расхождения":
            rec["mismatch"] += 1

        for col in attrs:
            cell = rec.setdefault(col, {"abs": 0.0, "signed": 0.0, "cnt": 0})
            pair = parse_pair(values_by_col[col][i])
            if pair is None:
                continue
            v1, v2 = pair
            d = v2 - v1
            if abs(d) > 1e-9:
                cell["abs"] += abs(d)
                cell["signed"] += d
                cell["cnt"] += 1

    grand_abs = {c: sum(r[c]["abs"] for r in rows_map.values()) for c in attrs}

    records = []
    for serv, rec in sorted(rows_map.items(), key=lambda kv: (len(str(kv[0])), str(kv[0]))):
        row = {"SERV_ID": rec["serv"], "Строк": rec["total"],
               "Строк с расхождением": rec["mismatch"]}
        row["% строк с расхождением"] = (
            round(100.0 * rec["mismatch"] / rec["total"], 2) if rec["total"] else 0.0
        )
        for c in attrs:
            cell = rec[c]
            row[f"{c} Σ|Δ|"] = round(cell["abs"], 2)
            row[f"{c} Σ(нов-стар)"] = round(cell["signed"], 2)
            row[f"{c} расхожд."] = cell["cnt"]
            share = (cell["abs"] / grand_abs[c] * 100.0) if grand_abs[c] > 0 else 0.0
            row[f"{c} доля %"] = round(share, 2)
        records.append(row)

    df = pd.DataFrame(records)
    if df.empty:
        return df

    total_row = {"SERV_ID": "ИТОГО",
                 "Строк": int(df["Строк"].sum()),
                 "Строк с расхождением": int(df["Строк с расхождением"].sum())}
    t = total_row["Строк"]
    total_row["% строк с расхождением"] = (
        round(100.0 * total_row["Строк с расхождением"] / t, 2) if t else 0.0
    )
    for c in attrs:
        total_row[f"{c} Σ|Δ|"] = round(float(df[f"{c} Σ|Δ|"].sum()), 2)
        total_row[f"{c} Σ(нов-стар)"] = round(float(df[f"{c} Σ(нов-стар)"].sum()), 2)
        total_row[f"{c} расхожд."] = int(df[f"{c} расхожд."].sum())
        total_row[f"{c} доля %"] = 100.0 if grand_abs[c] > 0 else 0.0
    df = pd.concat([df, pd.DataFrame([total_row])], ignore_index=True)

    return df


# ==========================================================
# v2: ИНТЕЛЛЕКТУАЛЬНЫЕ ИНСАЙТЫ И ОЦЕНКА ГОТОВНОСТИ
# ==========================================================

def build_insights(result_df, key_cols, attr_cols, stats):
    """
    Эвристический анализатор результата: выявляет систематические
    паттерны расхождений и выдаёт текстовые инсайты + вердикт готовности.
    """
    insights = []

    total = stats.get("total", 0)
    only1 = stats.get("only_file_1", 0)
    only2 = stats.get("only_file_2", 0)
    match_rate = (stats.get("matches", 0) / total * 100.0) if total else 0.0

    mismatch_counts = stats.get("mismatch_counts", {})
    both_rows = total - only1 - only2 if total else 0

    # 1. Расхождение по атрибуту почти во всех парных строках = методология
    for c in attr_cols:
        cnt = mismatch_counts.get(c)
        if cnt is None or both_rows <= 0:
            continue
        rate = cnt / both_rows
        if rate > 0.9:
            insights.append(
                f"«{c}»: расхождение в {rate*100:.1f}% сопоставленных строк — "
                f"это НЕ разовые ошибки, а систематическое отличие методики расчёта/учёта в новой системе."
            )
        elif rate > 0.5:
            insights.append(
                f"«{c}»: расходится более половины строк ({rate*100:.1f}%) — вероятен групповой "
                f"паттерн (тип услуги / период), нужен разбор по сервисам (лист «Атрибуты»)."
            )

    # 2. Направление смещения по NACH_SUM (кто начисляет больше)
    if "NACH_SUM" in attr_cols and result_df is not None and len(result_df) \
            and "NACH_SUM" in result_df.columns:
        over_sum = under_sum = 0.0
        over_cnt = under_cnt = 0
        for v in result_df["NACH_SUM"].tolist():
            pair = parse_pair(v)
            if pair is None:
                continue
            d = pair[1] - pair[0]
            if d > 1e-9:
                over_sum += d
                over_cnt += 1
            elif d < -1e-9:
                under_sum += -d
                under_cnt += 1
        if over_cnt + under_cnt > 0:
            if over_sum > 3 * under_sum and over_cnt > under_cnt:
                insights.append(
                    f"NACH_SUM: новая система стабильно начисляет БОЛЬШЕ legacy "
                    f"(перерасход Σ+{over_sum:,.2f} в {over_cnt:,} строк; недонос {under_sum:,.2f}). "
                    f"Похоже на задвоение компонента (например, субсидии/перерасчёта)."
                )
            elif under_sum > 3 * over_sum and under_cnt > over_cnt:
                insights.append(
                    f"NACH_SUM: новая система стабильно начисляет МЕНЬШЕ legacy "
                    f"(недонос Σ-{under_sum:,.2f} в {under_cnt:,} строк). Риск недобора платежей."
                )
            else:
                insights.append(
                    f"NACH_SUM: отклонения двусторонние (+{over_sum:,.2f} / -{under_sum:,.2f}, "
                    f"нетто {over_sum - under_sum:+,.2f}) — скорее точечные пересчёты, чем системная ошибка."
                )

    # 3. Дубликаты ключей
    dup_info = stats.get("dup_info")
    if dup_info:
        insights.append(dup_info)

    # 4. Потери записей
    if both_rows > 0:
        loss_rate = (only1 + only2) / (both_rows + only1 + only2) * 100.0
        if only1 + only2 == 0:
            insights.append("Записи мигрированы полностью: потерь по ключам нет.")
        elif loss_rate > 5:
            insights.append(
                f"Только в одном файле: {only1 + only2:,} строк ({loss_rate:.1f}%) — "
                f"потери/избыток записей при миграции выше приемлемого уровня."
            )
        else:
            insights.append(
                f"Только в одном файле: {only1 + only2:,} строк ({loss_rate:.1f}%) — "
                f"штатные различия объёмов, требует точечной проверки."
            )

    # 5. Нулевые суммы в новой системе там, где в старой были значения
    if "NACH_SUM" in attr_cols and result_df is not None and len(result_df) \
            and "NACH_SUM" in result_df.columns:
        zero_new = nonzero_old = 0
        for v in result_df["NACH_SUM"].tolist():
            pair = parse_pair(v)
            if pair is None:
                continue
            if abs(pair[0]) > 1e-9:
                nonzero_old += 1
                if abs(pair[1]) <= 1e-9:
                    zero_new += 1
        if nonzero_old and zero_new / nonzero_old > 0.05:
            insights.append(
                f"В {zero_new:,} строк стартовая система имела начисление, а новая даёт 0 "
                f"({zero_new/nonzero_old*100:.1f}% непустых) — возможная потеря данных расчёта."
            )

    # 6. Колонки с массовыми расхождениями среди не-денежных
    top_cols = sorted(mismatch_counts.items(), key=lambda x: -x[1])[:3]
    hot = [f"{c} ({n:,})" for c, n in top_cols if n > 0 and c not in attr_cols]
    if hot:
        insights.append("Наибольшие расхождения среди справочных/расчётных полей: " + ", ".join(hot) + ".")

    # Вердикт готовности
    money_bad_rate = 0.0
    if both_rows > 0 and attr_cols:
        worst = max(mismatch_counts.get(c, 0) for c in attr_cols)
        money_bad_rate = worst / both_rows * 100.0

    if match_rate >= 98 and money_bad_rate < 2:
        verdict = ("ЗЕЛЁНЫЙ", "Расхождения единичны — система готова к продуктиву")
    elif match_rate >= 90 and money_bad_rate < 10:
        verdict = ("ЖЁЛТЫЙ", "Основные потоки сходятся, нужны точечные доработки")
    elif money_bad_rate >= 50:
        verdict = ("КРАСНЫЙ", "Системное расхождение денежных атрибутов — методология расчёта не совпадает")
    else:
        verdict = ("КРАСНЫЙ", "Высокая доля расхождений — к продуктиву не готова")

    if not insights:
        insights.append("Аномальных паттернов не обнаружено: расхождения носят точечный характер.")

    return insights, verdict, money_bad_rate


def build_verdict_rows(stats, insights, verdict, money_bad_rate):
    """Строки раздела «Интеллектуальный анализ» для листа Сводка."""
    total = stats.get("total", 0)
    match_rate = (stats.get("matches", 0) / total * 100.0) if total else 0.0
    color, text = verdict
    rows = [
        ("Интеллектуальный анализ", "Вердикт готовности", f"{color} — {text}"),
        ("Интеллектуальный анализ", "Готовность (% сошлось)", f"{match_rate:.2f}%"),
        ("Интеллектуальный анализ", "Пороги вердикта",
         "ЗЕЛЁНЫЙ ≥98% и деньги <2%; ЖЁЛТЫЙ ≥90% и деньги <10%; иначе КРАСНЫЙ"),
        ("Интеллектуальный анализ", "Худший денежный атрибут",
         f"{money_bad_rate:.2f}% сопоставленных строк с расхождением"),
    ]
    for i, ins in enumerate(insights, 1):
        rows.append(("Интеллектуальный анализ", f"Инсайт №{i}", ins))
    return rows
