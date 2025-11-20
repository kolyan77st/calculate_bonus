import pandas as pd
from tkinter import Tk, filedialog, messagebox
import os

def load_file():
    Tk().withdraw()
    file_path = filedialog.askopenfilename(
        title="Выберите Excel файл",
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )
    return file_path

def safe_lower_series(s):
    return s.astype(str).str.strip().str.lower()

def main():
    file_path = load_file()
    if not file_path:
        messagebox.showerror("Ошибка", "Файл не выбран")
        return

    try:
        df = pd.read_excel(file_path)
    except Exception as e:
        messagebox.showerror("Ошибка", f"Не удалось открыть файл:\n{e}")
        return

    # Проверяем наличие ключевых колонок — если нет, создаём пустые, чтобы код не ломался
    required_cols = ["NAME_AGENT", "tip", "NUM_BILET", "NAME_KLIENT", "opis", "DATE_ORDER", "rashod", "prihod", "NAME_SRC"]
    for c in required_cols:
        if c not in df.columns:
            df[c] = ""

    # Копируем оригинал (на случай проверки) и создаём рабочую копию
    df_orig = df.copy()
    df_work = df.copy()

    # Нормализуем текстовые поля в нижний регистр для корректного поиска
    text_cols = ["NAME_SRC", "NAME_AGENT", "NAME_KLIENT", "opis", "tip"]
    for col in text_cols:
        df_work[col] = safe_lower_series(df_work[col])

    # Приводим даты
    df_work["DATE_ORDER"] = pd.to_datetime(df_work["DATE_ORDER"], errors="coerce")
    df_work["DATE_ONLY"] = df_work["DATE_ORDER"].dt.date

    # Приводим финансовые колонки в числовой тип
    df_work["rashod"] = pd.to_numeric(df_work["rashod"], errors="coerce").fillna(0)
    df_work["prihod"] = pd.to_numeric(df_work["prihod"], errors="coerce").fillna(0)

    # --- 1) Исключение по словам в NAME_SRC ---
    exclude_words = ["частичное погашение", "частичный выкуп", "скопирован"]
    # составляем регулярку, экранируем слова корректно
    import re
    pattern = "|".join([re.escape(w) for w in exclude_words])
    mask_excluded = df_work["NAME_SRC"].str.contains(pattern, na=False)
    df_filtered = df_work[~mask_excluded].copy()

    # --- 2) Исключение: если в один день у одного клиента и одного агента с одинаковым opis есть и rashod и prihod ---
    # Группируем по NAME_KLIENT, NAME_AGENT, DATE_ONLY, opis
    grp = df_filtered.groupby(["NAME_KLIENT", "NAME_AGENT", "DATE_ONLY", "opis"], dropna=False)

    # Находим группы, где есть хотя бы один rashod>0 и хотя бы один prihod>0
    groups_to_drop = []
    for key, g in grp:
        has_rashod = (g["rashod"] > 0).any()
        has_prihod = (g["prihod"] > 0).any()
        if has_rashod and has_prihod:
            groups_to_drop.append(key)

    if groups_to_drop:
        # Создаём булевую маску для удаления всех строк, принадлежащих таким группам
        mask_drop = pd.Series(False, index=df_filtered.index)
        for k in groups_to_drop:
            name_k, name_a, date_only, opis_val = k
            cond = (
                (df_filtered["NAME_KLIENT"] == name_k) &
                (df_filtered["NAME_AGENT"] == name_a) &
                (df_filtered["DATE_ONLY"] == date_only) &
                (df_filtered["opis"] == opis_val)
            )
            mask_drop = mask_drop | cond
        df_filtered = df_filtered[~mask_drop].copy()

    # --- 3) "Входит в комплект" — если есть несколько строк с одинаковым NUM_BILET и NAME_AGENT, считаем только одну ---
    mask_in_complect = df_filtered["NAME_SRC"].str.contains("входит в комплект", na=False)
    df_complect = df_filtered[mask_in_complect].copy()
    df_non_complect = df_filtered[~mask_in_complect].copy()

    # Оставляем только одну строку в комплекте для каждой пары (NUM_BILET, NAME_AGENT)
    if not df_complect.empty:
        df_complect_unique = df_complect.drop_duplicates(subset=["NUM_BILET", "NAME_AGENT"])
    else:
        df_complect_unique = df_complect

    # Собираем обратно
    df_final = pd.concat([df_non_complect, df_complect_unique], ignore_index=True)

    # --- 4) Начисление премии: каждая строка где rashod > 0 даёт 200 тг ---
    df_final["bonus"] = df_final["rashod"].apply(lambda x: 200 if x > 0 else 0)

    # Итоговая сводка по сотрудникам — суммируем bonus по NAME_AGENT
    bonus_summary = (
        df_final.groupby("NAME_AGENT", dropna=False)["bonus"]
        .sum()
        .reset_index()
        .sort_values(by="bonus", ascending=False)
    )

    # Для удобства: восстановим читаемые имена агентов из оригинального файла (без lower)
    # Если в оригинале были разные регистры — возьмём наиболее частое представление
    if "NAME_AGENT" in df_orig.columns:
        agent_names = (
            df_orig["NAME_AGENT"]
            .fillna("")
            .astype(str)
            .str.strip()
            .value_counts()
            .index.tolist()
        )
        # Попробуем маппинг: lower -> original (первое встретившееся)
        mapping = {}
        for val in df_orig["NAME_AGENT"].fillna("").astype(str):
            mapping[val.strip().lower()] = mapping.get(val.strip().lower(), val.strip())
        bonus_summary["NAME_AGENT_DISPLAY"] = bonus_summary["NAME_AGENT"].map(lambda x: mapping.get(str(x), x))

    # Сохраняем результат
    base, ext = os.path.splitext(file_path)
    output_path = f"{base}_bonus.xlsx"
    try:
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            # Сохраняем детальные строки (вернём колонки к оригинальным именам/значениям где возможно)
            # Для детального листа лучше положить оригинальный df с отметкой, какие строки прошли фильтры.
            # Создадим метку 'included_in_bonus' в исходном df_orig
            df_orig_work = df_orig.copy()
            df_orig_work["included_in_bonus"] = False
            # Совпадение индексов по нескольким ключам: используем merge на ключевые столбцы
            keys = ["NAME_AGENT", "NUM_BILET", "NAME_KLIENT", "opis", "DATE_ORDER"]
            # Для безопасного мерджа приведём всё к строкам (чтобы совпадения работали корректно)
            for k in keys:
                if k in df_final.columns and k in df_orig_work.columns:
                    df_final[k+"_merge"] = df_final[k].astype(str)
                    df_orig_work[k+"_merge"] = df_orig_work[k].astype(str)
            # Простая запись: положим df_final как "Детали" (работать с merge в общем случае громоздко)
            df_final.to_excel(writer, sheet_name="Детали", index=False)
            bonus_summary.to_excel(writer, sheet_name="Премии", index=False)
        messagebox.showinfo("Готово", f"Файл сохранён:\n{output_path}")
    except Exception as e:
        messagebox.showerror("Ошибка при сохранении", str(e))


if __name__ == "__main__":
    main()
