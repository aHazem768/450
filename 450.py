import os
import time
import base64
import pythoncom
import numpy as np
import pandas as pd
import streamlit as st
import matplotlib.pyplot as plt
from scipy.interpolate import interp1d
from comtypes.client import CreateObject
import streamlit as st
import pandas as pd
import numpy as np
from st_aggrid import AgGrid, GridOptionsBuilder, DataReturnMode, GridUpdateMode
from scipy.interpolate import interp1d
import io






# _________________________________________________________________________________________________________________
# _________________________________________________________________________________________________________________
# -------------------------------------
# Загрузка и отображение произвольного Excel файла
# -------------------------------------
# زال هذه السطر الموجود عند نهاية الكود (احذفه)
# st.set_page_config(page_title="عرض ملف Excel", layout="centered")

st.sidebar.title("📁 Параметры загрузки")

# زر اختيار إظهار زر رفع الملف
show_upload = st.sidebar.checkbox("Расчет фермы (из два уголка)")

if show_upload:
    uploaded_excel = st.sidebar.file_uploader("Загрузить файл РСУ .Excel", type=["xlsx"])
    if uploaded_excel is not None:
        st.title("📊 РСУ в стержнях")
        import pandas as pd
        # df = pd.read_excel(uploaded_excel)
        # st.dataframe(df)
else:
    st.sidebar.info("فعّل الخيار أعلاه لرفع ملف Excel")


interp_data = {
    "lambda_bar": [0.4, 0.6, 0.8, 1.0, 1.2, 1.4, 1.6, 1.8, 2.0, 2.2, 2.4, 2.6, 2.8, 3.0,
                   3.2, 3.4, 3.6, 3.8, 4.0, 4.2, 4.4, 4.6, 4.8, 5.0, 5.2, 5.4, 5.6, 5.8,
                   6.0, 6.2, 6.4, 6.6, 6.8, 7.0, 7.2, 7.4, 7.6, 7.8, 8.0, 8.5, 9.0, 9.5, 10.0],
    "phi_coeff": [984, 956, 929, 901, 872, 842, 811, 778, 744, 709, 672, 635, 598, 562,
                  527, 493, 460, 430, 402, 375, 351, 329, 308, 289, 271, 255, 241, 226,
                  211, 198, 186, 174, 164, 155, 147, 139, 132, 125, 119, 105, 94, 84, 76]
}

interp_df = pd.DataFrame(interp_data)
phi_interp_func = interp1d(
    interp_df["lambda_bar"], interp_df["phi_coeff"],
    kind='linear', fill_value="extrapolate"
)

def format_arabic_number(num, decimals=3):
    try:
        formatted = f"{num:,.{decimals}f}"
        formatted = formatted.replace(",", "X").replace(".", ",").replace("X", ".")
        return formatted
    except:
        return str(num)

def calculate_phi(row):
    if row["Работать на ?"] == "Сжатие":
        try:
            λ_bar = float(row["λ̅"])
            phi_val = phi_interp_func(λ_bar)
            phi_val_scaled = float(phi_val) / 1000
            return round(phi_val_scaled, 4)
        except:
            return "-"
    else:
        return "-"

def calculate_A_tr(row):
    try:
        N_value = row.get("N(кН)", None)
        if N_value is None:
            N_value = row.iloc[3]
        N = abs(float(N_value))

        Ry = float(row.get("Ry", 0))
        gamma_c = float(row.get("γc", 1))

        if row["Работать на ?"] == "Сжатие":
            phi = row.get("𝜑", None)
            if phi in [None, "-", "", 0]:
                return "-"
            if isinstance(phi, str):
                phi = float(phi.replace(',', '.'))
            Ry_div = Ry / 10  
            area_mm2 = (N * 1000) / (phi * Ry_div * gamma_c)
            area_cm2 = area_mm2 / 100  
            area_cm2 = area_cm2 / 10  
        elif row["Работать на ?"] == "Растяжение":
            area_mm2 = (N * 1000) / (Ry * gamma_c)
            area_cm2 = area_mm2 / 100
        else:
            return "-"

        return format_arabic_number(area_cm2, 3)
    except:
        return "-"

def calculate_thickness(row, n_col_name):
    try:
        N_value = row.get(n_col_name, None)
        if N_value is None:
            return "-"
        N = abs(float(N_value))  # 👈 تحويل الرقم إلى قيمة موجبة
        if N <= 250:
            return 8
        elif 251 <= N <= 450:
            return 10
        elif 451 <= N <= 800:
            return 12
        elif 801 <= N <= 1200:
            return 14
        else:
            return "-"
    except:
        return "-"


if uploaded_excel is not None:
    try:
        df_excel = pd.read_excel(uploaded_excel)
        st.success("✅ Файл успешно загружен!")


        st.dataframe(df_excel)

        cols_to_keep = [0, 6 ]
        cols_to_keep = [i for i in cols_to_keep if i < len(df_excel.columns)]

        df_filtered = df_excel.iloc[:, cols_to_keep]
        df_filtered = df_filtered.fillna(0)
        df_filtered.iloc[:, 1:] = df_filtered.iloc[:, 1:].apply(pd.to_numeric, errors='coerce').fillna(0)

        target_col = df_filtered.columns[1]
        df_filtered["abs_val"] = df_filtered[target_col].abs()
        idx_max = df_filtered.groupby(df_filtered.columns[0])["abs_val"].idxmax()
        df_final = df_filtered.loc[idx_max].reset_index(drop=True)
        df_final.drop(columns=["abs_val"], inplace=True)
        st.dataframe(df_final)

        element_names = [
            "Нижний пояс",
            "Верхний пояс",
            "Основные стойки",
            "Промежуточные стойки",
            "Опорные раскосы",
            "Промежуточные раскосы"
        ]

        stress_types = ["Сжатие", "Растяжение"]

        df_final.insert(0, "Название предмета", element_names[0])  # يمكنك التعديل هنا لاحقًا
        df_final.insert(1, "Работать на ?", stress_types[0])

        col_num_3 = df_final.columns[3]

        def set_stress_type_based_on_col3(val):
            try:
                val = float(val)
                if val < 0:
                    return "Сжатие"
                else:
                    return "Растяжение"
            except:
                return "Сжатие"

        df_final["Работать на ?"] = df_final[col_num_3].apply(set_stress_type_based_on_col3)

        df_merged = df_final.copy()  # مفيش تجميع، نفس البيانات

        # إعادة ترتيب الأعمدة إذا حابب
        cols_order = ['Название предмета', 'Работать на ?'] + \
                    [col for col in df_merged.columns if col not in ['Название предмета', 'Работать на ?']]
        df_merged = df_merged[cols_order]

        # إضافة الأعمدة الجديدة
        df_merged["Геометрическая длина l, СМ"] = 0.0
        df_merged["Расчетные длины в плоскости lx,ef, СМ"] = 0.0
        df_merged["из плоскости ly,ef, СМ"] = 0.0
        df_merged["Ry"] = 350
        df_merged["γc"] = 1.0
        df_merged["λ"] = ""
        df_merged["Е"] = 2.06e5
        df_merged["𝜑"] = ""
        df_merged["λ̅"] = ""


        st.markdown("### ✏️ Таблица доступна для редактирования:")






        gb = GridOptionsBuilder.from_dataframe(df_merged)

        gb.configure_column(
            "Название предмета",
            editable=True,
            cellEditor='agSelectCellEditor',
            cellEditorParams={'values': element_names}
        )
        gb.configure_column(
            "Работать на ?",
            editable=True,
            cellEditor='agSelectCellEditor',
            cellEditorParams={'values': stress_types}
        )

        editable_columns = ["Геометрическая длина l, СМ", "Расчетные длины в плоскости lx,ef, СМ",
                            "из плоскости ly,ef, СМ", "Ry", "γc", "λ", "Е", "𝜑", "λ̅"]

        for col in editable_columns:
            gb.configure_column(col, editable=True)

        gb.configure_default_column(editable=True)

        grid_options = gb.build()

        grid_response = AgGrid(
            df_merged,
            gridOptions=grid_options,
            data_return_mode=DataReturnMode.FILTERED_AND_SORTED,
            update_mode=GridUpdateMode.MODEL_CHANGED,
            fit_columns_on_grid_load=True,
            enable_enterprise_modules=False,
            height=450,
            reload_data=True
        )

        df_edited = grid_response['data']
        

        def update_lambda(row):
            if row["Работать на ?"] == "Растяжение":
                return "-"
            elif row["Работать на ?"] == "Сжатие":
                if str(row["λ"]).strip() in ["", "-", "nan", "None"]:
                    subject = str(row["Название предмета"]).strip()
                    if subject == "Опорные раскосы":
                        return 100
                    elif subject == "Промежуточные раскосы":
                        return 120
                    elif subject == "Основные стойки":
                        return 120
                    elif subject == "Промежуточные стойки":
                        return 120
                    else:
                        return 80
                    
                else:
                    return row["λ"]
            return row["λ"]






        df_edited["λ"] = df_edited.apply(update_lambda, axis=1)

        def compute_lambda_bar(row):
            if row["Работать на ?"] == "Сжатие":
                try:
                    λ = float(row["λ"])
                    Ry = float(row["Ry"])
                    E = float(row["Е"])
                    result = λ * np.sqrt(Ry / E)
                    return round(result, 3)
                except:
                    return "-"
            else:
                return "-"

        df_edited["λ̅"] = df_edited.apply(compute_lambda_bar, axis=1)
        

        df_edited["𝜑"] = df_edited.apply(calculate_phi, axis=1)

        df_edited["A_тр"] = df_edited.apply(calculate_A_tr, axis=1)

        def calc_new_column(val):
            try:
                val_clean = str(val).replace('.', '').replace(',', '.')
                num = float(val_clean)
                return round(num / 2, 3)
            except:
                return "-"

        if "A_тр" in df_edited.columns:
            df_edited["A_тр(1-уголка)"] = df_edited["A_тр"].apply(calc_new_column)
        else:
            st.warning("⚠️ العمود 'A_тр' غير موجود، لم يتم إضافة العمود 'A_тр(1-уголка)'.")

        n_col_name = df_edited.columns[3]
        df_edited["толщина фасонка"] = df_edited.apply(lambda row: calculate_thickness(row, n_col_name), axis=1)

        # إضافة عمود Сечения بعد толщинa фасонка
        insert_after_col = "толщина фасонка"
        pos = df_edited.columns.get_loc(insert_after_col)
        df_edited.insert(pos + 1, "Сечения", "")  # عمود جديد فارغ
        df_edited.insert(pos + 2, "A,см2", "")  # عمود جديد فارغ للمستخدم
        df_edited.insert(pos + 3, "ix", "")  # عمود جديد فارغ للمستخدم
        df_edited.insert(pos + 4, "ТФ=8", "-")  # عمود جديد فارغ للمستخدم
        df_edited.insert(pos + 5, "ТФ=10", "-")  # عمود جديد فارغ للمستخدم
        df_edited.insert(pos + 6, "ТФ=12", "-")  # عمود جديد فارغ للمستخدم
        df_edited.insert(pos + 7, "ТФ=14", "-")  # عمود جديد فارغ للمستخدم
        df_edited.insert(pos + 8, "λx", "")  # عمود جديد فارغ للمستخدم
        df_edited.insert(pos + 9, "λy", "-")  # عمود جديد فارغ للمستخدم
        df_edited.insert(pos + 10, "λmax", "-")  # عمود جديد فارغ للمستخدم
        df_edited.insert(pos + 11, "λ ̅max", "-")  # عمود جديد فارغ للمستخدم
        df_edited.insert(pos + 12, "𝜑е", "-")  # عمود جديد فارغ للمستخدم
        df_edited.insert(pos + 13, "α", "-")  # عمود جديد فارغ للمستخدم
        df_edited.insert(pos + 14, "Проверка ?", "-")  # عمود جديد فارغ للمستخدم
        df_edited.insert(pos + 15, "λu", "-")  # عمود جديد فارغ للمستخدم
        df_edited.insert(pos + 16, "Проверка гибкость", "-")  # عمود جديد فارغ للمستخدم
        


        st.markdown("### 📋 Таблица с колонкой 'Сечения' для выбора:")

        

        section_types  = [
    "50x50x4", "50x50x5", "50x50x6",
    "56x56x4", "56x56x5",
    "63x63x4", "63x63x5", "63x63x6",
    "70x70x4,5", "70x70x5", "70x70x6", "70x70x7", "70x70x8",
    "75x75x5", "75x75x6", "75x75x7", "75x75x8", "75x75x9",
    "80x80x5,5", "80x80x6", "80x80x7", "80x80x8",
    "90x90x6", "90x90x7", "90x90x8", "90x90x9",
    "100x100x6,5", "100x100x7", "100x100x8", "100x100x10", "100x100x12", "100x100x14", "100x100x16",
    "110x110x7", "110x110x8",
    "125x125x8", "125x125x9", "125x125x10", "125x125x12", "125x125x14", "125x125x16",
    "140x140x9", "140x140x10", "140x140x12",
    "160x160x10", "160x160x11", "160x160x12", "160x160x14", "160x160x16", "160x160x18", "160x160x20",
    "180x180x11", "180x180x12",
    "200x200x12", "200x200x13", "200x200x14", "200x200x16", "200x200x20", "200x200x25", "200x200x30",
    "220x220x14", "220x220x16",
    "250x250x16", "250x250x18", "250x250x20", "250x250x22", "250x250x25", "250x250x28", "250x250x30", "250x250x35"
]
   


        gb2 = GridOptionsBuilder.from_dataframe(df_edited)
        gb2.configure_column(
            "Сечения",
            editable=True,
            cellEditor='agSelectCellEditor',
            cellEditorParams={'values': section_types}
        )
       
        
        gb2.configure_column("A,см2", editable=True)
        gb2.configure_column("ix", editable=True)
        gb2.configure_column("ТФ=8", editable=True)
        gb2.configure_column("ТФ=10", editable=True)
        gb2.configure_column("ТФ=12", editable=True)
        gb2.configure_column("ТФ=14", editable=True)
        gb2.configure_column("λx", editable=True)
        gb2.configure_column("λy", editable=True)
        gb2.configure_column("λmax", editable=True)
        gb2.configure_column("λ ̅max", editable=True)
        gb2.configure_column("𝜑е", editable=True)
        gb2.configure_column("α", editable=True)
        gb2.configure_column("Проверка ?", editable=True)
        gb2.configure_column("λu", editable=True)
        gb2.configure_column("Проверка гибкость", editable=True)


        grid_options2 = gb2.build()

        grid_response2 = AgGrid(
            df_edited,
            gridOptions=grid_options2,
            data_return_mode=DataReturnMode.FILTERED_AND_SORTED,
            update_mode=GridUpdateMode.MODEL_CHANGED,
            fit_columns_on_grid_load=True,
            enable_enterprise_modules=False,
            height=450,
            reload_data=True
        )
        

        df_final_result = grid_response2['data']
        

        # st.markdown("### ✅ النتيجة النهائية:")
        # st.dataframe(df_final_result)

    except Exception as e:
        st.error(f"❌ حدث خطأ أثناء معالجة الملف: {e}")
else:
    st.info("📌 يرجى رفع ملف Excel من الشريط الجانبي")


section_data1 = {
    "50x50x4":    {"A": 3.89,   "ix": 1.54, "iу_8": 2.35,  "iу_10": 2.43,  "iу_12": 2.51,  "iу_14": 2.51},
    "50x50x5":    {"A": 4.8,    "ix": 1.53, "iу_8": 2.38,  "iу_10": 2.45,  "iу_12": 2.53,  "iу_14": 2.53},
    "50x50x6":    {"A": 5.69,   "ix": 1.52, "iу_8": 2.40,  "iу_10": 2.48,  "iу_12": 2.56,  "iу_14": 2.56},
    "56x56x4":    {"A": 4.38,   "ix": 1.73, "iу_8": 2.58,  "iу_10": 2.66,  "iу_12": 2.74,  "iу_14": 2.74},
    "56x56x5":    {"A": 5.41,   "ix": 1.72, "iу_8": 2.61,  "iу_10": 2.69,  "iу_12": 2.77,  "iу_14": 2.77},
    "63x63x4":    {"A": 4.96,   "ix": 1.95, "iу_8": 2.86,  "iу_10": 2.93,  "iу_12": 3.01,  "iу_14": 3.01},
    "63x63x5":    {"A": 6.13,   "ix": 1.94, "iу_8": 2.89,  "iу_10": 2.96,  "iу_12": 3.04,  "iу_14": 3.04},
    "63x63x6":    {"A": 7.28,   "ix": 1.93, "iу_8": 2.91,  "iу_10": 2.99,  "iу_12": 3.06,  "iу_14": 3.06},
    "70x70x4,5":  {"A": 6.2,    "ix": 2.16, "iу_8": 3.14,  "iу_10": 3.22,  "iу_12": 3.29,  "iу_14": 3.29},
    "70x70x5":    {"A": 6.86,   "ix": 2.16, "iу_8": 3.15,  "iу_10": 3.23,  "iу_12": 3.3,   "iу_14": 3.3},
    "70x70x6":    {"A": 8.15,   "ix": 2.15, "iу_8": 3.18,  "iу_10": 3.25,  "iу_12": 3.33,  "iу_14": 3.33},
    "70x70x7":    {"A": 9.42,   "ix": 2.14, "iу_8": 3.21,  "iу_10": 3.28,  "iу_12": 3.36,  "iу_14": 3.36},
    "70x70x8":    {"A": 10.67,  "ix": 2.12, "iу_8": 3.22,  "iу_10": 3.3,   "iу_12": 3.37,  "iу_14": 3.37},
    "75x75x5":    {"A": 7.39,   "ix": 2.31, "iу_8": 3.35,  "iу_10": 3.42,  "iу_12": 3.49,  "iу_14": 3.49},
    "75x75x6":    {"A": 8.78,   "ix": 2.3,  "iу_8": 3.37,  "iу_10": 3.44,  "iу_12": 3.52,  "iу_14": 3.52},
    "75x75x7":    {"A": 10.15,  "ix": 2.29, "iу_8": 3.39,  "iу_10": 3.47,  "iу_12": 3.54,  "iу_14": 3.54},
    "75x75x8":    {"A": 11.5,   "ix": 2.28, "iу_8": 3.42,  "iу_10": 3.5,   "iу_12": 3.57,  "iу_14": 3.57},
    "75x75x9":    {"A": 12.83,  "ix": 2.27, "iу_8": 3.44,  "iу_10": 3.51,  "iу_12": 3.59,  "iу_14": 3.59},
    "80x80x5,5":  {"A": 8.63,   "ix": 2.47, "iу_8": 3.56,  "iу_10": 3.64,  "iу_12": 3.71,  "iу_14": 3.71},
    "80x80x6":    {"A": 9.38,   "ix": 2.47, "iу_8": 3.58,  "iу_10": 3.65,  "iу_12": 3.72,  "iу_14": 3.72},
    "80x80x7":    {"A": 10.85,  "ix": 2.45, "iу_8": 3.6,   "iу_10": 3.67,  "iу_12": 3.75,  "iу_14": 3.75},
    "80x80x8":    {"A": 12.3,   "ix": 2.44, "iу_8": 3.62,  "iу_10": 3.69,  "iу_12": 3.77,  "iу_14": 3.77},
    "90x90x6":    {"A": 10.61,  "ix": 2.78, "iу_8": 3.97,  "iу_10": 4.04,  "iу_12": 4.11,  "iу_14": 4.11},
    "90x90x7":    {"A": 12.28,  "ix": 2.77, "iу_8": 3.99,  "iу_10": 4.06,  "iу_12": 4.14,  "iу_14": 4.14},
    "90x90x8":    {"A": 13.93,  "ix": 2.76, "iу_8": 4.01,  "iу_10": 4.08,  "iу_12": 4.16,  "iу_14": 4.16},
    "90x90x9":    {"A": 15.6,   "ix": 2.75, "iу_8": 4.03,  "iу_10": 4.11,  "iу_12": 4.18,  "iу_14": 4.18},
    "100x100x6,5":{"A": 12.82,  "ix": 3.09, "iу_8": 4.36,  "iу_10": 4.43,  "iу_12": 4.5,   "iу_14": 4.5},
    "100x100x7":  {"A": 13.75,  "ix": 3.08, "iу_8": 4.38,  "iу_10": 4.45,  "iу_12": 4.52,  "iу_14": 4.52},
    }

section_data1.update({
    "100x100x8":    {"A": 15.6,   "ix": 3.07, "iу_8": 4.40,  "iу_10": 4.47,  "iу_12": 4.55,  "iу_14": 4.55},
    "100x100x10":   {"A": 19.24,  "ix": 3.05, "iу_8": 4.44,  "iу_10": 4.52,  "iу_12": 4.59,  "iу_14": 4.59},
    "100x100x12":   {"A": 22.8,   "ix": 3.03, "iу_8": 4.49,  "iу_10": 4.56,  "iу_12": 4.63,  "iу_14": 4.63},
    "100x100x14":   {"A": 26.28,  "ix": 3.00, "iу_8": 4.53,  "iу_10": 4.60,  "iу_12": 4.68,  "iу_14": 4.68},
    "100x100x16":   {"A": 29.68,  "ix": 2.98, "iу_8": 4.57,  "iу_10": 4.64,  "iу_12": 4.72,  "iу_14": 4.72},
    "110x110x7":    {"A": 15.15,  "ix": 3.40, "iу_8": 4.78,  "iу_10": 4.85,  "iу_12": 4.93,  "iу_14": 4.93},
    "110x110x8":    {"A": 17.2,   "ix": 3.39, "iу_8": 4.80,  "iу_10": 4.88,  "iу_12": 4.95,  "iу_14": 4.95},
    "125x125x8":    {"A": 19.69,  "ix": 3.87, "iу_8": 5.39,  "iу_10": 5.46,  "iу_12": 5.53,  "iу_14": 5.53},
    "125x125x9":    {"A": 22.0,   "ix": 3.86, "iу_8": 5.42,  "iу_10": 5.49,  "iу_12": 5.56,  "iу_14": 5.56},
    "125x125x10":   {"A": 24.33,  "ix": 3.85, "iу_8": 5.44,  "iу_10": 5.51,  "iу_12": 5.58,  "iу_14": 5.58},
    "125x125x12":   {"A": 28.89,  "ix": 3.82, "iу_8": 5.48,  "iу_10": 5.55,  "iу_12": 5.63,  "iу_14": 5.63},
    "125x125x14":   {"A": 33.37,  "ix": 3.80, "iу_8": 5.52,  "iу_10": 5.60,  "iу_12": 5.67,  "iу_14": 5.67},
    "125x125x16":   {"A": 37.77,  "ix": 3.78, "iу_8": 5.56,  "iу_10": 5.63,  "iу_12": 5.71,  "iу_14": 5.71},
    "140x140x9":    {"A": 24.72,  "ix": 4.34, "iу_8": 6.01,  "iу_10": 6.08,  "iу_12": 6.15,  "iу_14": 6.15},
    "140x140x10":   {"A": 27.33,  "ix": 4.33, "iу_8": 6.05,  "iу_10": 6.12,  "iу_12": 6.19,  "iу_14": 6.19},
    "140x140x12":   {"A": 32.49,  "ix": 4.31, "iу_8": 6.09,  "iу_10": 6.16,  "iу_12": 6.23,  "iу_14": 6.23},
    "160x160x10":   {"A": 31.43,  "ix": 4.96, "iу_8": 6.84,  "iу_10": 6.90,  "iу_12": 6.97,  "iу_14": 6.97},
    "160x160x11":   {"A": 34.42,  "ix": 4.95, "iу_8": 6.86,  "iу_10": 6.93,  "iу_12": 7.00,  "iу_14": 7.00},
    "160x160x12":   {"A": 37.39,  "ix": 4.94, "iу_8": 6.88,  "iу_10": 6.95,  "iу_12": 7.02,  "iу_14": 7.02},
    "160x160x14":   {"A": 43.57,  "ix": 4.92, "iу_8": 6.91,  "iу_10": 6.98,  "iу_12": 7.05,  "iу_14": 7.05},
    "160x160x16":   {"A": 49.07,  "ix": 4.89, "iу_8": 6.96,  "iу_10": 7.03,  "iу_12": 7.10,  "iу_14": 7.10},
    "160x160x18":   {"A": 54.79,  "ix": 4.87, "iу_8": 6.99,  "iу_10": 7.06,  "iу_12": 7.13,  "iу_14": 7.13},
    "160x160x20":   {"A": 60.4,   "ix": 4.85, "iу_8": 7.04,  "iу_10": 7.11,  "iу_12": 7.18,  "iу_14": 7.18},
    "180x180x11":   {"A": 38.8,   "ix": 5.60, "iу_8": 7.68,  "iу_10": 7.74,  "iу_12": 7.81,  "iу_14": 7.81},
    "180x180x12":   {"A": 42.19,  "ix": 5.59, "iу_8": 7.69,  "iу_10": 7.76,  "iу_12": 7.83,  "iу_14": 7.83},
    "200x200x12":   {"A": 47.1,   "ix": 6.22, "iу_8": 8.48,  "iу_10": 8.55,  "iу_12": 8.62,  "iу_14": 8.62},
    "200x200x13":   {"A": 50.85,  "ix": 6.21, "iу_8": 8.51,  "iу_10": 8.58,  "iу_12": 8.65,  "iу_14": 8.65},
    "200x200x14":   {"A": 54.6,   "ix": 6.20, "iу_8": 8.53,  "iу_10": 8.60,  "iу_12": 8.67,  "iу_14": 8.67},
    "200x200x16":   {"A": 61.98,  "ix": 6.17, "iу_8": 8.57,  "iу_10": 8.64,  "iу_12": 8.71,  "iу_14": 8.71},
    "200x200x20":   {"A": 74.06,  "ix": 6.12, "iу_8": 8.62,  "iу_10": 8.69,  "iу_12": 8.77,  "iу_14": 8.77},
})
section_data1.update({
    "200x200x20":   {"A": 76.54,  "ix": 6.12, "iу_8": 8.64,  "iу_10": 8.72,  "iу_12": 8.79,  "iу_14": 8.79},
    "200x200x25":   {"A": 94.29,  "ix": 6.06, "iу_8": 8.74,  "iу_10": 8.81,  "iу_12": 8.88,  "iу_14": 8.88},
    "200x200x30":   {"A": 111.54, "ix": 6.00, "iу_8": 8.83,  "iу_10": 8.90,  "iу_12": 8.97,  "iу_14": 8.97},
    "220x220x14":   {"A": 60.38,  "ix": 6.83, "iу_8": 9.30,  "iу_10": 9.36,  "iу_12": 9.43,  "iу_14": 9.43},
    "220x220x16":   {"A": 68.58,  "ix": 6.80, "iу_8": 9.36,  "iу_10": 9.42,  "iу_12": 9.49,  "iу_14": 9.49},
    "250x250x16":   {"A": 78.40,  "ix": 7.76, "iу_8": 10.55, "iу_10": 10.62, "iу_12": 10.69, "iу_14": 10.69},
    "250x250x18":   {"A": 87.72,  "ix": 7.73, "iу_8": 10.59, "iу_10": 10.66, "iу_12": 10.72, "iу_14": 10.72},
    "250x250x20":   {"A": 96.96,  "ix": 7.71, "iу_8": 10.63, "iу_10": 10.69, "iу_12": 10.76, "iу_14": 10.76},
    "250x250x22":   {"A": 106.12, "ix": 7.69, "iу_8": 10.67, "iу_10": 10.74, "iу_12": 10.81, "iу_14": 10.81},
    "250x250x25":   {"A": 119.71, "ix": 7.65, "iу_8": 10.72, "iу_10": 10.79, "iу_12": 10.86, "iу_14": 10.86},
    "250x250x28":   {"A": 133.12, "ix": 7.61, "iу_8": 10.78, "iу_10": 10.85, "iу_12": 10.92, "iу_14": 10.92},
    "250x250x30":   {"A": 141.96, "ix": 7.59, "iу_8": 10.82, "iу_10": 10.89, "iу_12": 10.96, "iу_14": 10.96},
    "250x250x35":   {"A": 163.71, "ix": 7.53, "iу_8": 10.94, "iу_10": 11.01, "iу_12": 11.08, "iу_14": 11.08},
})


# selected_section = st.selectbox("اختر مقطع:", section_data1.keys())

# if selected_section:
#     data = section_data1[selected_section]
    # تحويل البيانات لقالب DataFrame للعرض كجدول
    # df = pd.DataFrame([data], index=[selected_section])
    # عرض الجدول
    # st.table(df)
    # دالة لتحديث أعمدة A,см2 و ТФ حسب المقطع المختار في "Сечения"
def update_section_data(row):
    section = row.get("Сечения", "")
    if section in section_data1:
        row["A,см2"] = section_data1[section]["A"]
        row["ix"] = section_data1[section]["ix"]
        # يمكن تحديث كل عمود ТФ حسب سمك фасонка
        thickness = row.get("толщина фасонка", None)
        if thickness == 8:
            row["ТФ=8"] = section_data1[section]["iу_8"]
        elif thickness == 10:
            row["ТФ=10"] = section_data1[section]["iу_10"]
        elif thickness == 12:
            row["ТФ=12"] = section_data1[section]["iу_12"]
        elif thickness == 14:
            row["ТФ=14"] = section_data1[section]["iу_14"]
        else:
            # لو سمك غير معروف نصفر الأعمدة أو نتركها فارغة
            row["ТФ=8"] = "-"
            row["ТФ=10"] = "-"
            row["ТФ=12"] = "-"
            row["ТФ=14"] = "-"
    else:
        # لو المقطع غير موجود نصفر القيم
        row["A,см2"] = ""
        row["ТФ=8"] = "-"
        row["ТФ=10"] = "-"
        row["ТФ=12"] = "-"
        row["ТФ=14"] = "-"
    return row


# _________________________________________________________________________________________________________________
# _________________________________________________________________________________________________________________
# _________________________________________________________________________________________________________________
# _________________________________________________________________________________________________________________

# بيانات الانتربوليشن
lambda_bar_list = [0.4, 0.6, 0.8, 1.0, 1.2, 1.4, 1.6, 1.8, 2.0, 2.2, 2.4, 2.6, 2.8, 3.0,
                   3.2, 3.4, 3.6, 3.8, 4.0, 4.2, 4.4, 4.6, 4.8, 5.0, 5.2, 5.4, 5.6, 5.8,
                   6.0, 6.2, 6.4, 6.6, 6.8, 7.0, 7.2, 7.4, 7.6, 7.8, 8.0, 8.5, 9.0, 9.5, 10.0]

phi_list = [984, 956, 929, 901, 872, 842, 811, 778, 744, 709, 672, 635, 598, 562,
            527, 493, 460, 430, 402, 375, 351, 329, 308, 289, 271, 255, 241, 226,
            211, 198, 186, 174, 164, 155, 147, 139, 132, 125, 119, 105, 94, 84, 76]

# --- استبدل df_final_result ببياناتك الحقيقية ---

# دالة التحديث (لو عندك دالة update_section_data عرفها، أو احذف السطر ده)
df_final_result = df_final_result.apply(update_section_data, axis=1)

# تحويل الأعمدة الرقمية
col6  = pd.to_numeric(df_final_result.iloc[:, 5], errors='coerce')
col7  = pd.to_numeric(df_final_result.iloc[:, 6], errors='coerce')
col8  = pd.to_numeric(df_final_result.iloc[:, 7], errors='coerce')
col9  = pd.to_numeric(df_final_result.iloc[:, 8], errors='coerce')
col11 = pd.to_numeric(df_final_result.iloc[:, 10], errors='coerce')
col18 = pd.to_numeric(df_final_result.iloc[:, 17], errors='coerce')
col19 = pd.to_numeric(df_final_result.iloc[:, 18], errors='coerce')
col20 = pd.to_numeric(df_final_result.iloc[:, 19], errors='coerce')
col21 = pd.to_numeric(df_final_result.iloc[:, 20], errors='coerce')
col22 = pd.to_numeric(df_final_result.iloc[:, 21], errors='coerce')
col23 = pd.to_numeric(df_final_result.iloc[:, 22], errors='coerce')
col4  = pd.to_numeric(df_final_result.iloc[:, 3], errors='coerce')

# العمود 24 = العمود 6 ÷ العمود 19
df_final_result.iloc[:, 23] = (col6 / col19.replace(0, pd.NA)).round(3)

# حساب العمود 25 بطريقة ذكية
def smart_division(row):
    for col in [col20, col21, col22, col23]:
        val = col[row.name]
        if pd.notna(val) and val != 0:
            return round(col7[row.name] / val, 3)
    return pd.NA

df_final_result.iloc[:, 24] = df_final_result.apply(smart_division, axis=1)

# العمود 26 = Max(24, 25)
def max_col_24_25(row):
    val1 = row.iloc[23]
    val2 = row.iloc[24]
    if pd.notna(val1) and pd.notna(val2):
        return round(max(val1, val2), 3)
    elif pd.notna(val1):
        return round(val1, 3)
    elif pd.notna(val2):
        return round(val2, 3)
    else:
        return pd.NA

df_final_result.iloc[:, 25] = df_final_result.apply(max_col_24_25, axis=1)



# العمود 27 = حسب نوع القوة
def compute_col27(row):
    col2 = str(row.iloc[1])
    val26 = row.iloc[25]
    col8_val = row.iloc[7]
    col11_val = row.iloc[10]
    val24 = row.iloc[23]
    val25 = row.iloc[24]

    try:
        if col2 == "Сжатие":
            if pd.notna(val26) and pd.notna(col8_val) and pd.notna(col11_val) and col11_val != 0:
                return round(val26 * np.sqrt(col8_val / col11_val), 3)
        elif col2 == "Растяжение":
            if pd.notna(val24) and pd.notna(val25):
                return round(max(val24, val25), 3)
            elif pd.notna(val24):
                return round(val24, 3)
            elif pd.notna(val25):
                return round(val25, 3)
    except:
        return pd.NA

    return pd.NA

df_final_result.iloc[:, 26] = df_final_result.apply(compute_col27, axis=1)

# العمود 28: حساب 𝜑 باستخدام الانتربوليشن
def interpolate_phi(row):
    col2_val = str(row.iloc[1])
    if col2_val == "Сжатие":
        x = row.iloc[26]
        if pd.isna(x):
            return pd.NA
        if x <= lambda_bar_list[0]:
            val = phi_list[0]
        elif x >= lambda_bar_list[-1]:
            val = phi_list[-1]
        else:
            val = np.interp(x, lambda_bar_list, phi_list)
        return round(val / 1000, 4)
    elif col2_val == "Растяжение":
        return "-"
    else:
        return pd.NA

df_final_result.iloc[:, 27] = df_final_result.apply(interpolate_phi, axis=1)

# العمود 29: الحساب النهائي مع تحويل العمود 4 لموجب
def compute_col29(row):
    col2 = str(row.iloc[1])            # العمود 2
    col4_val = abs(row.iloc[3])        # العمود 4 (نأخذ القيمة المطلقة)
    col8_val = row.iloc[7]             # العمود 8
    col9_val = row.iloc[8]             # العمود 9
    col10_val = row.iloc[9]             # العمود 10
    col18_val = row.iloc[17]           # العمود 18
    col28_val = row.iloc[27]           # العمود 28 (𝜑)

    try:
        if pd.notna(col4_val) and pd.notna(col8_val) and pd.notna(col9_val) and pd.notna(col18_val) and col18_val != 0:
            if col2 == "Сжатие" and pd.notna(col28_val) and col28_val != 0:
                denominator = col18_val * 2 * ((col8_val / 10) * col9_val * col28_val ) 
                if denominator != 0:
                    return round(col4_val / denominator, 4)
            elif col2 == "Растяжение":
                denominator = col18_val * 2 * ((col8_val / 10) * col9_val) 
                if denominator != 0:
                    return round(col4_val / denominator, 4)
    except:
        return pd.NA

    return pd.NA

df_final_result.iloc[:, 28] = df_final_result.apply(compute_col29, axis=1)

# العمود 30: علامة فحص بناءً على العمود 29
def check_col29_status(row):
    val29 = row.iloc[28]
    if pd.notna(val29):
        return "✅" if val29 < 1 else "❌"
    return pd.NA

df_final_result.iloc[:, 29] = df_final_result.apply(check_col29_status, axis=1)

# العمود 31: حساب جديد بناءً على العمود 2 و 29
# العمود 31: حساب جديد بناءً على العمود 2 و 29، مع استثناء لحالة معينة في العمود 1
def compute_col31(row):
    col1 = str(row.iloc[0]).strip()  # العمود 1
    col2 = str(row.iloc[1]).strip()  # العمود 2
    val29 = row.iloc[28]             # العمود 29

    if pd.isna(val29):
        return pd.NA

    if col2 == "Сжатие":
        if col1 == "Промежуточные раскосы":
            result = 210 - 60 * val29
        else:
            result = 180 - 60 * val29
        return round(result, 3)
    
    elif col2 == "Растяжение":
        return 400
    
    else:
        return pd.NA


df_final_result.iloc[:, 30] = df_final_result.apply(compute_col31, axis=1)

# العمود 32: التحقق من القيم حسب نوع القوة
def compute_col32(row):
    col2 = str(row.iloc[1]).strip()     # العمود 2
    val26 = row.iloc[25]                # العمود 26
    val31 = row.iloc[30]                # العمود 31

    if col2 == "Сжатие":
        if pd.notna(val26) and pd.notna(val31):
            return "✅" if val31 > val26 else "❌"
    elif col2 == "Растяжение":
        if pd.notna(val26):
            return "✅" if val26 < 400 else "❌"
    return pd.NA

df_final_result.iloc[:, 31] = df_final_result.apply(compute_col32, axis=1)




# إضافة صف أرقام الأعمدة في أول الجدول
number_row = [str(i + 1) for i in range(len(df_final_result.columns))]
df_with_numbers = pd.concat(
    [pd.DataFrame([number_row], columns=df_final_result.columns), df_final_result],
    ignore_index=True
)


# تلوين الصف الأول
def highlight_number_row(row):
    return ['background-color: lightgray; font-weight: bold;' if row.name == 0 else '' for _ in row]

# # عرض النتيجة (لو تستخدم Streamlit)
# import streamlit as st
# st.markdown("### ✅ النتيجة النهائية بعد تحديث بيانات المقاطع:")
# st.dataframe(df_with_numbers.style.apply(highlight_number_row, axis=1))

st.markdown("### ✅ Итоговый результат после обновления данных сечений:")

st.dataframe(
    df_with_numbers.style
    .apply(highlight_number_row, axis=1)
    .format(precision=3)
)



# _________________________________________________________________________________________________________________
# _________________________________________________________________________________________________________________
# _________________________________________________________________________________________________________________
# _________________________________________________________________________________________________________________

# --- جدول الرموز والوصف ---
data = {
    "Обозначение": ["Ry", "E", "l", "lx,ef", "ly,ef", "γc", "𝜑"],
    "Описание": [
        "расчетное сопротивление стали растяжению, сжатию, изгибу по пределу текучести",
        "модуль упругости материала",
        "геометрическая длина элемента (расстояние от узла до узла);",
        "расчетная длина элемента фермы в плоскости фермы;",
        "расчетная длина элемента фермы из плоскости фермы",
        "коэффициент условий работы",
        "коэффициент устойчивости при центральном сжатии",
    ]
}
df_symbols = pd.DataFrame(data)

# --- قائمة الأعمدة للاختيار ---
all_columns = df_with_numbers.columns.tolist()

# --- حفظ الجداول في حالة الجلسة ---
if "table_count" not in st.session_state:
    st.session_state.table_count = 1

if "saved_tables" not in st.session_state:
    st.session_state.saved_tables = []

# --- لكل جدول، نعرض اختيار أعمدة وزر ---
for i in range(st.session_state.table_count):
    with st.expander(f"🧩 Выберите столбцы, которые вы хотите отобразить в таблице.{i+1}"):
        selected_columns = st.multiselect(
            f"📋 Столбцы для номера таблицы {i+1}",
            options=all_columns,
            key=f"columns_select_{i}"
        )

        if st.button(f"➕ Создать таблицу №  {i+1}", key=f"create_btn_{i}"):
            if selected_columns:
                st.session_state.saved_tables.append(selected_columns.copy())
                st.success(f"✅ تم إنشاء جدول رقم {len(st.session_state.saved_tables)} بنجاح.")
            else:
                st.warning("⚠️ يرجى اختيار عمود واحد على الأقل قبل إنشاء الجدول.")

# --- زر إضافة جدول جديد ---
if st.button("➕ Добавить новую таблицу"):
    st.session_state.table_count += 1

# --- Отображение всех созданных таблиц ---
if st.session_state.saved_tables:
    st.markdown("### 📑 Созданные таблицы:")
    for idx, cols in enumerate(st.session_state.saved_tables):
        st.markdown(f"#### 📋 Таблица №{idx+1} (столбцы: {', '.join(cols)})")
        st.dataframe(
            df_with_numbers[cols].style
            .apply(highlight_number_row, axis=1)
            .format(precision=3)
        )


# --- عرض جدول الرموز والوصف ---
st.markdown("### 📘 Обозначения и описания:")
st.table(df_symbols)

# --- تجهيز الجداول للتحميل ---
tables_dict = {}

# نضيف الجداول المختارة
for i, cols in enumerate(st.session_state.saved_tables):
    tables_dict[f"таблицы Номер {i+1}"] = df_with_numbers[cols]

# نضيف جدول الرموز والوصف
tables_dict["Обозначения и описания"] = df_symbols

# --- اختيار الجداول للتحميل ---
table_options = list(tables_dict.keys())
selected_to_download = st.multiselect("Выберите таблицы, которые вы хотите загрузить:", options=table_options)

if st.button("⬇️ Загрузить выбранные таблицы как файл Excel"):
    if selected_to_download:
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
            for table_name in selected_to_download:
                df_to_save = tables_dict[table_name]
                sheet_name = table_name.replace(" ", "_")[:31]
                df_to_save.to_excel(writer, sheet_name=sheet_name, index=False)

                worksheet = writer.sheets[sheet_name]
                for i, col in enumerate(df_to_save.columns):
                    max_len = max(
                        df_to_save[col].astype(str).map(len).max(),
                        len(str(col))
                    )
                    worksheet.set_column(i, i, max_len + 2)

        output.seek(0)

        st.download_button(
            label="⬇️ Нажмите здесь, чтобы загрузить файл Excel",
            data=output,
            file_name="filtered_tables.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    else:
        st.warning("⚠️ Пожалуйста, выберите хотя бы одну таблицу для загрузки.")


# _________________________________________________________________________________________________________________
# _________________________________________________________________________________________________________________
# _________________________________________________________________________________________________________________
# _________________________________________________________________________________________________________________
