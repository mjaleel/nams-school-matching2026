import streamlit as st
import pandas as pd
import re
from rapidfuzz import fuzz
from openpyxl.styles import PatternFill
from io import BytesIO

# ============ دوال المساعدة ============

def normalize_name(name):
    """تطبيع الاسم للمطابقة - الدالة الأصلية بدون تعديل"""
    if pd.isnull(name):
        return ""
    name = str(name).strip()
    name = name.replace("ه", "ة").replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")
    name = name.replace("ى", "ي").replace("ئ", "ي")
    name = re.sub(r'(عبد)([^\s])', r'\1 \2', name)
    return " ".join(name.split()).lower()


def normalize_school_name(name):
    """
    تطبيع أسماء المدارس مع معالجة الاختصارات والمسافات الزائدة
    يُطبّق normalize_name الأصلية + معالجة اختصارات المدارس
    """
    if pd.isnull(name):
        return ""
    name = str(name).strip()

    # توحيد الاختصارات: إزالة النقطة والمسافة بعدها في بداية الاسم أو داخله
    # مثال: "ع.البصرة" و "ع. البصرة" → "عبدالله البصرة" أو نوحّد الاختصار فقط
    # نوحّد الاختصار بإزالة النقطة والمسافة المحيطة بها
    name = re.sub(r'([اعثمشبتر])\s*\.\s*', r'\1 ', name)  # ع. أو ع.  → ع (مع مسافة)

    # تطبيع التاء المربوطة والهمزات (نفس normalize_name)
    name = name.replace("ه", "ة").replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")
    name = name.replace("ى", "ي").replace("ئ", "ي")
    name = re.sub(r'(عبد)([^\s])', r'\1 \2', name)

    # إزالة المسافات الزائدة وتحويل للأحرف الصغيرة
    return " ".join(name.split()).lower()


def get_first_three_words(name):
    if pd.isnull(name) or name == "":
        return ""
    words = str(name).split()
    return " ".join(words[:3]) if len(words) >= 3 else " ".join(words)


def is_first_three_words_match(name1, name2):
    words1 = name1.split()
    words2 = name2.split()
    length = min(len(words1), len(words2), 3)
    if length == 0:
        return False
    return all(words1[i] == words2[i] for i in range(length))


# ============ دوال المطابقة ============

def match_names(names_df, database_df, name_column_file, name_column_db, selected_columns=None):
    """مطابقة الأسماء العامة - الكود الأصلي بدون أي تعديل"""
    names_df = names_df.copy()
    database_df = database_df.copy()

    names_df["normalized_name"] = names_df[name_column_file].apply(normalize_name)
    database_df["normalized_name"] = database_df[name_column_db].apply(normalize_name)

    database_df = database_df.drop_duplicates(subset=["normalized_name"])

    columns_to_get = [name_column_db]
    if selected_columns:
        columns_to_get.extend([col for col in selected_columns if col != name_column_db])

    database_map = database_df.set_index("normalized_name")[columns_to_get].to_dict(orient="index")

    matched_results = []

    for original_name, normalized_name in zip(names_df[name_column_file], names_df["normalized_name"]):
        best_match = None
        best_score = 0

        for db_name in database_map.keys():
            score = fuzz.ratio(normalized_name, db_name)
            if score > best_score:
                best_score = score
                best_match = db_name

        match_data = None
        if best_score >= 85 and best_match:
            if is_first_three_words_match(normalized_name, best_match) or best_match.startswith(normalized_name):
                match_data = database_map[best_match]

        if not match_data:
            for db_name in database_map.keys():
                if db_name.startswith(normalized_name) or normalized_name.startswith(db_name):
                    match_data = database_map[db_name]
                    best_match = db_name
                    best_score = fuzz.ratio(normalized_name, best_match)
                    break

        if match_data:
            result = {
                "الاسم الأصلي": original_name,
                "الاسم المطابق": match_data[name_column_db],
                "نسبة التطابق": f"{round(best_score)}%",
                "ملاحظة": "✅ تطابق"
            }
            if selected_columns:
                for col in selected_columns:
                    if col in match_data:
                        result[col] = match_data[col]
            matched_results.append(result)
        else:
            result = {
                "الاسم الأصلي": original_name,
                "الاسم المطابق": "",
                "نسبة التطابق": "",
                "ملاحظة": "❌ لم يتم العثور على تطابق"
            }
            if selected_columns:
                for col in selected_columns:
                    result[col] = ""
            matched_results.append(result)

    return pd.DataFrame(matched_results)


def match_school(normalized_val, db_list, threshold=70):
    """
    دالة مطابقة المدرسة باستخدام normalize_school_name
    تستخدم fuzz.ratio + fuzz.partial_ratio للتعامل مع الاختصارات
    """
    best_score = 0
    best_original = ""
    best_normalized = ""

    for orig, norm in db_list:
        score = max(
            fuzz.ratio(normalized_val, norm),
            fuzz.partial_ratio(normalized_val, norm)
        )
        if score > best_score:
            best_score = score
            best_original = orig
            best_normalized = norm

    if best_score >= threshold:
        return best_original, best_score
    return "", 0


def match_names_dual(names_df, database_df, name_column_file, name_column_db,
                     second_col_file, second_col_db, selected_columns=None):
    """
    مطابقة الأسماء مع عمود ثانٍ (اسم المدرسة)
    - منطق مطابقة الاسم: نفس match_names الأصلية تماماً
    - منطق مطابقة المدرسة: normalize_school_name مع معالجة الاختصارات
    """
    names_df = names_df.copy()
    database_df = database_df.copy()

    # تطبيع الأسماء (الطريقة الأصلية)
    names_df["normalized_name"] = names_df[name_column_file].apply(normalize_name)
    database_df["normalized_name"] = database_df[name_column_db].apply(normalize_name)

    # تطبيع أسماء المدارس (الطريقة المحسّنة)
    names_df["normalized_school"] = names_df[second_col_file].apply(normalize_school_name)
    database_df["normalized_school"] = database_df[second_col_db].apply(normalize_school_name)

    # قائمة المدارس من قاعدة البيانات (اسم أصلي + منظّم)
    db_schools = list(zip(database_df[second_col_db].tolist(), database_df["normalized_school"].tolist()))

    # قاموس الأسماء من قاعدة البيانات (نفس أسلوب match_names الأصلية)
    db_name_df = database_df.drop_duplicates(subset=["normalized_name"])
    columns_to_get = [name_column_db]
    if selected_columns:
        columns_to_get.extend([col for col in selected_columns if col not in columns_to_get])
    database_map = db_name_df.set_index("normalized_name")[
        [c for c in columns_to_get if c in db_name_df.columns]
    ].to_dict(orient="index")

    matched_results = []

    for idx, file_row in names_df.iterrows():
        original_name = file_row[name_column_file]
        normalized_name = file_row["normalized_name"]
        original_school = file_row[second_col_file]
        normalized_school = file_row["normalized_school"]

        # --- مطابقة الاسم: نفس منطق match_names الأصلية حرفياً ---
        best_match = None
        best_score = 0
        for db_name in database_map.keys():
            score = fuzz.ratio(normalized_name, db_name)
            if score > best_score:
                best_score = score
                best_match = db_name

        name_match_data = None
        if best_score >= 85 and best_match:
            if is_first_three_words_match(normalized_name, best_match) or best_match.startswith(normalized_name):
                name_match_data = database_map[best_match]

        if not name_match_data:
            for db_name in database_map.keys():
                if db_name.startswith(normalized_name) or normalized_name.startswith(db_name):
                    name_match_data = database_map[db_name]
                    best_match = db_name
                    best_score = fuzz.ratio(normalized_name, best_match)
                    break

        # --- مطابقة المدرسة: normalize_school_name + partial_ratio ---
        matched_school_name, school_score = match_school(normalized_school, db_schools, threshold=70)

        # --- تجميع النتيجة ---
        result = {
            "الاسم الأصلي": original_name,
            "الاسم المطابق": name_match_data[name_column_db] if name_match_data else "",
            "نسبة تطابق الاسم": f"{round(best_score)}%" if name_match_data else "",
            "ملاحظة الاسم": "✅ تطابق" if name_match_data else "❌ لم يتم العثور على تطابق",
            f"{second_col_file} (الأصلي)": original_school,
            f"{second_col_db} (المطابق)": matched_school_name,
            "نسبة تطابق المدرسة": f"{round(school_score)}%" if matched_school_name else "",
            "ملاحظة المدرسة": "✅ تطابق" if matched_school_name else "❌ لم يتم العثور على تطابق",
        }

        if selected_columns and name_match_data:
            for col in selected_columns:
                if col in name_match_data:
                    result[col] = name_match_data[col]

        matched_results.append(result)

    return pd.DataFrame(matched_results)


# ============ دوال التصدير ============

def to_excel_basic(df):
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False)
        wb = writer.book
        ws = wb.active
        red_fill = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
        for column in ws.columns:
            max_length = max(len(str(cell.value)) if cell.value else 0 for cell in column)
            ws.column_dimensions[column[0].column_letter].width = max_length + 2
        note_col_idx = None
        for idx, cell in enumerate(ws[1], 1):
            if "ملاحظة" in str(cell.value):
                note_col_idx = idx
                break
        if note_col_idx:
            for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
                if row[note_col_idx - 1].value and "❌" in str(row[note_col_idx - 1].value):
                    for cell in row:
                        cell.fill = red_fill
    output.seek(0)
    return output


def to_excel_dual(df):
    """🟢 تطابق الاثنان | 🟡 تطابق واحد | 🔴 لا تطابق"""
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False)
        wb = writer.book
        ws = wb.active
        red_fill = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
        green_fill = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")
        yellow_fill = PatternFill(start_color="FFFACD", end_color="FFFACD", fill_type="solid")
        for column in ws.columns:
            max_length = max(len(str(cell.value)) if cell.value else 0 for cell in column)
            ws.column_dimensions[column[0].column_letter].width = max_length + 2
        note_name_idx = None
        note_school_idx = None
        for idx, cell in enumerate(ws[1], 1):
            if cell.value == "ملاحظة الاسم":
                note_name_idx = idx
            if cell.value == "ملاحظة المدرسة":
                note_school_idx = idx
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            name_ok = note_name_idx and "✅" in str(row[note_name_idx - 1].value)
            school_ok = note_school_idx and "✅" in str(row[note_school_idx - 1].value)
            if name_ok and school_ok:
                fill = green_fill
            elif name_ok or school_ok:
                fill = yellow_fill
            else:
                fill = red_fill
            for cell in row:
                cell.fill = fill
    output.seek(0)
    return output


# ============ واجهة المستخدم - التاب الأول فقط ============

st.set_page_config(page_title="مطابقة الأسماء", layout="wide")
st.markdown("### 👨‍💻 برمجة: محمد عبدالجليل")
st.title("🔐 نظام مطابقة الأسماء")

password = st.text_input("أدخل كلمة المرور:", type="password")

if password == "mjaleel":
    st.success("✅ تم التحقق من كلمة المرور.")

    st.subheader("📋 مطابقة الأسماء العامة")

    col1, col2 = st.columns(2)
    with col1:
        file1 = st.file_uploader("📄 ملف الأسماء", type="xlsx", key="file1_name")
    with col2:
        file2 = st.file_uploader("📊 ملف قاعدة البيانات", type="xlsx", key="file2_name")

    if file1 and file2:
        names_df = pd.read_excel(file1)
        db_df = pd.read_excel(file2)

        st.markdown("---")
        st.subheader("⚙️ إعدادات المطابقة")

        col1, col2 = st.columns(2)
        with col1:
            name_col_file = st.selectbox(
                "🔹 عمود الاسم في ملف الأسماء:",
                names_df.columns.tolist(),
                key="name_col_file_tab1"
            )
        with col2:
            name_col_db = st.selectbox(
                "🔹 عمود الاسم في قاعدة البيانات:",
                db_df.columns.tolist(),
                key="name_col_db_tab1"
            )

        # ---- خيار العمود الثاني (اسم المدرسة) ----
        st.markdown("---")
        use_second_column = st.checkbox(
            "➕ إضافة عمود ثانٍ للمطابقة (مثل اسم المدرسة)",
            key="use_second_col_tab1"
        )

        second_col_file = None
        second_col_db = None

        if use_second_column:
            col1, col2 = st.columns(2)
            with col1:
                second_col_file = st.selectbox(
                    "🔸 العمود الثاني في ملف الأسماء:",
                    [c for c in names_df.columns.tolist() if c != name_col_file],
                    key="second_col_file_tab1"
                )
            with col2:
                second_col_db = st.selectbox(
                    "🔸 العمود الثاني في قاعدة البيانات:",
                    [c for c in db_df.columns.tolist() if c != name_col_db],
                    key="second_col_db_tab1"
                )
        # ------------------------------------------------

        st.markdown("---")
        exclude_cols = [name_col_db]
        if second_col_db:
            exclude_cols.append(second_col_db)
        available_columns = [col for col in db_df.columns.tolist() if col not in exclude_cols]
        selected_columns = st.multiselect(
            "📌 اختر الأعمدة المراد جلبها من قاعدة البيانات:",
            available_columns,
            key="cols_tab1"
        )

        st.markdown("---")

        if st.button("🚀 بدء المطابقة", key="match_names_btn"):
            with st.spinner("جاري المطابقة..."):
                if use_second_column and second_col_file and second_col_db:
                    results = match_names_dual(
                        names_df, db_df,
                        name_col_file, name_col_db,
                        second_col_file, second_col_db,
                        selected_columns
                    )
                    st.success("✅ تم المطابقة المزدوجة بنجاح!")

                    total = len(results)
                    matched_name = len(results[results["ملاحظة الاسم"].str.contains("✅", na=False)])
                    matched_school = len(results[results["ملاحظة المدرسة"].str.contains("✅", na=False)])
                    matched_both = len(results[
                        results["ملاحظة الاسم"].str.contains("✅", na=False) &
                        results["ملاحظة المدرسة"].str.contains("✅", na=False)
                    ])

                    col1, col2, col3, col4 = st.columns(4)
                    col1.metric("📊 الإجمالي", total)
                    col2.metric("✅ تطابق الاسم", matched_name)
                    col3.metric("✅ تطابق المدرسة", matched_school)
                    col4.metric("🎯 تطابق الاثنين", matched_both)

                    st.markdown("💡 **ألوان الإكسل:** 🟢 تطابق الاثنين &nbsp;&nbsp; 🟡 تطابق واحد &nbsp;&nbsp; 🔴 لا تطابق")
                    st.dataframe(results, use_container_width=True)

                    excel_data = to_excel_dual(results)
                    st.download_button(
                        "⬇️ تحميل النتائج",
                        excel_data,
                        file_name="نتائج_المطابقة_المزدوجة.xlsx"
                    )

                else:
                    results = match_names(
                        names_df, db_df,
                        name_col_file, name_col_db,
                        selected_columns
                    )
                    st.success("✅ تم المطابقة بنجاح!")

                    total = len(results)
                    matched = len(results[results["ملاحظة"].str.contains("✅", na=False)])

                    col1, col2, col3 = st.columns(3)
                    col1.metric("📊 الإجمالي", total)
                    col2.metric("✅ متطابق", matched)
                    col3.metric("❌ غير متطابق", total - matched)

                    st.dataframe(results, use_container_width=True)

                    excel_data = to_excel_basic(results)
                    st.download_button(
                        "⬇️ تحميل النتائج",
                        excel_data,
                        file_name="نتائج_المطابقة.xlsx"
                    )

elif password:
    st.error("❌ كلمة المرور غير صحيحة.")
