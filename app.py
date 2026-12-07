import streamlit as st
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns

st.set_page_config(page_title="Daily Activity Tracker Dashboard", page_icon="📊", layout="wide")
sns.set_style("whitegrid")

st.title("📊 Daily Activity & Time Allocation Dashboard")
st.markdown("Interactive dashboard displaying data cleaning summaries, descriptive statistics, correlations, and visualizations from **PythonMajor.xlsx**.")

@st.cache_data
def load_and_clean_data(file_source):
    xls = pd.ExcelFile(file_source)
    sheet_names = xls.sheet_names
    target_sheet = "Daily Log" if "Daily Log" in sheet_names else sheet_names[0]

    preview = pd.read_excel(xls, sheet_name=target_sheet, nrows=10, header=None)
    header_row = 0
    for idx, row in preview.iterrows():
        if "Date" in row.astype(str).str.strip().values:
            header_row = idx
            break

    raw_df = pd.read_excel(xls, sheet_name=target_sheet, skiprows=header_row)
    raw_shape = raw_df.shape

    missing = raw_df.isnull().sum()
    missing_percent = (missing / len(raw_df)) * 100
    missing_table = pd.DataFrame({
        "Missing Count": missing,
        "Percentage (%)": missing_percent.round(2)
    })

    df = raw_df.dropna(subset=["Date"]).reset_index(drop=True)
    df["Date"] = pd.to_datetime(df["Date"])

    dups = int(df.duplicated().sum())
    if dups > 0:
        df = df.drop_duplicates().reset_index(drop=True)

    df.columns = [
        c.strip().lower().replace(" ", "_").replace("/", "_").replace("'", "").replace("(", "").replace(")", "")
        for c in df.columns
    ]

    cat_cols = ["days_feeling", "satisfaction_level", "energy_level"]
    for col in cat_cols:
        df[col] = df[col].astype(str).str.strip()

    df["day_type"] = np.where(df["classes_attended"] > 0, "Class Day", "No-Class Day")

    num_cols = [
        "sleep_min", "fitness_min", "study_min", "coding_min",
        "class_min", "classes_attended", "other_activities_min",
        "total_tracked_min", "free_unaccounted_min"
    ]
    for col in num_cols:
        df[col] = pd.to_numeric(df[col], errors="coerce")

    outlier_rows = []
    for col in num_cols:
        q1 = df[col].quantile(0.25)
        q3 = df[col].quantile(0.75)
        iqr = q3 - q1
        low = q1 - 1.5 * iqr
        high = q3 + 1.5 * iqr
        outliers = df[(df[col] < low) | (df[col] > high)]
        outlier_rows.append({
            "Column": col,
            "Outlier Count": len(outliers),
            "Lower Bound": round(low, 2),
            "Upper Bound": round(high, 2)
        })
    outlier_df = pd.DataFrame(outlier_rows)

    return df, sheet_names, raw_shape, missing_table, dups, outlier_df

st.sidebar.header("⚙️ Controls & Filters")
uploaded_file = st.sidebar.file_uploader("Upload Excel File (Optional)", type=["xlsx"])
file_to_load = uploaded_file if uploaded_file is not None else "PythonMajor.xlsx"

try:
    df, sheet_names, raw_shape, missing_table, dups, outlier_df = load_and_clean_data(file_to_load)
except FileNotFoundError:
    st.error("⚠️ `PythonMajor.xlsx` was not found. Please upload it using the sidebar uploader!")
    st.stop()

day_type_filter = st.sidebar.multiselect(
    "Filter by Day Type",
    options=df["day_type"].unique().tolist(),
    default=df["day_type"].unique().tolist()
)

energy_filter = st.sidebar.multiselect(
    "Filter by Energy Level",
    options=df["energy_level"].unique().tolist(),
    default=df["energy_level"].unique().tolist()
)

filtered_df = df[
    (df["day_type"].isin(day_type_filter)) &
    (df["energy_level"].isin(energy_filter))
]

if filtered_df.empty:
    st.warning("No records match your selected filters. Please adjust them.")
    st.stop()

kpi1, kpi2, kpi3, kpi4, kpi5 = st.columns(5)
kpi1.metric("Total Days", len(filtered_df))
kpi2.metric("Avg Sleep", f"{filtered_df['sleep_min'].mean():.0f} min")
kpi3.metric("Avg Study", f"{filtered_df['study_min'].mean():.0f} min")
kpi4.metric("Avg Coding", f"{filtered_df['coding_min'].mean():.0f} min")
kpi5.metric("Avg Fitness", f"{filtered_df['fitness_min'].mean():.0f} min")

st.divider()

tab1, tab2, tab3 = st.tabs([
    "📈 Visualizations (Charts 1–6)",
    "📋 Descriptive Stats & Correlations",
    "🧹 Data Cleaning & Raw Audit"
])

num_cols = [
    "sleep_min", "fitness_min", "study_min", "coding_min",
    "class_min", "classes_attended", "other_activities_min",
    "total_tracked_min", "free_unaccounted_min"
]
activity_cols = ["sleep_min", "fitness_min", "study_min", "coding_min", "class_min", "other_activities_min"]
corr_cols = activity_cols + ["free_unaccounted_min"]
corr_matrix = filtered_df[corr_cols].corr().round(3)

with tab1:
    col1, col2 = st.columns(2)

    with col1:
        st.subheader("1. Distribution of Daily Study Minutes")
        fig1, ax1 = plt.subplots(figsize=(8, 5))
        sns.histplot(filtered_df["study_min"], bins=10, kde=True, color="steelblue", ax=ax1)
        ax1.set_title("1. Distribution of Daily Study Minutes", fontsize=12, fontweight="bold")
        ax1.set_xlabel("Study Duration (minutes)")
        ax1.set_ylabel("Number of Days")
        plt.tight_layout()
        st.pyplot(fig1)

    with col2:
        st.subheader("2. Average Activity Minutes by Day Type")
        fig2, ax2 = plt.subplots(figsize=(8, 5))
        day_means = filtered_df.groupby("day_type")[["sleep_min", "fitness_min", "study_min", "coding_min", "other_activities_min"]].mean().reset_index()
        day_melted = day_means.melt(id_vars="day_type", var_name="Activity", value_name="Average Minutes")
        day_melted["Activity"] = day_melted["Activity"].str.replace("_min", "").str.replace("_", " ").str.title()

        sns.barplot(data=day_melted, x="Activity", y="Average Minutes", hue="day_type", palette="Set2", ax=ax2)
        ax2.set_title("2. Average Daily Activity Minutes: Class Days vs. No-Class Days", fontsize=12, fontweight="bold")
        ax2.set_xlabel("Activity Category")
        ax2.set_ylabel("Average Duration (minutes)")
        ax2.legend(title="Day Type", loc="upper right")
        plt.tight_layout()
        st.pyplot(fig2)

    col3, col4 = st.columns(2)

    with col3:
        st.subheader("3. Duration Spread and Outliers")
        fig3, ax3 = plt.subplots(figsize=(8, 5))
        box_df = filtered_df[activity_cols].copy()
        box_df.columns = ["Sleep", "Fitness", "Study", "Coding", "Class", "Other"]
        sns.boxplot(data=box_df, palette="pastel", width=0.45, ax=ax3)
        ax3.set_title("3. Duration Spread and Outliers Across Daily Activities", fontsize=12, fontweight="bold")
        ax3.set_xlabel("Activity Category")
        ax3.set_ylabel("Duration (minutes)")
        plt.tight_layout()
        st.pyplot(fig3)

    with col4:
        st.subheader("4. Study vs. Coding Minutes by Energy Level")
        fig4, ax4 = plt.subplots(figsize=(8, 5))
        sns.scatterplot(data=filtered_df, x="study_min", y="coding_min", hue="energy_level", style="day_type", s=80, alpha=0.85, palette="Set1", ax=ax4)
        ax4.set_title("4. Study vs. Coding Minutes by Energy Level & Day Type", fontsize=12, fontweight="bold")
        ax4.set_xlabel("Study Duration (minutes)")
        ax4.set_ylabel("Coding Duration (minutes)")
        ax4.legend(title="Energy / Day Type", loc="upper left")
        plt.tight_layout()
        st.pyplot(fig4)

    col5, col6 = st.columns(2)

    with col5:
        st.subheader("5. Correlation Heatmap of Time Allocation")
        fig5, ax5 = plt.subplots(figsize=(8, 6))
        heatmap_df = corr_matrix.copy()
        labels = ["Sleep", "Fitness", "Study", "Coding", "Class", "Other", "Free Time"]
        heatmap_df.index = labels
        heatmap_df.columns = labels
        sns.heatmap(heatmap_df, annot=True, cmap="coolwarm", fmt=".2f", vmin=-1, vmax=1, linewidths=0.5, ax=ax5)
        ax5.set_title("5. Correlation Heatmap of Daily Time Allocation", fontsize=12, fontweight="bold")
        plt.tight_layout()
        st.pyplot(fig5)

    with col6:
        st.subheader("6. Days by Feeling & Satisfaction Level")
        fig6, ax6 = plt.subplots(figsize=(8, 6))
        sns.countplot(
            data=filtered_df,
            x="days_feeling",
            hue="satisfaction_level",
            order=["Excellent", "Good", "Neutral"],
            palette="viridis",
            ax=ax6
        )
        ax6.set_title("6. Distribution of Days by Feeling and Satisfaction Level", fontsize=12, fontweight="bold")
        ax6.set_xlabel("Day's Feeling")
        ax6.set_ylabel("Number of Days")
        ax6.legend(title="Satisfaction Level", loc="upper right")
        plt.tight_layout()
        st.pyplot(fig6)

with tab2:
    st.subheader("Descriptive Statistics")
    summary = filtered_df[num_cols].describe().T
    summary["median"] = filtered_df[num_cols].median()
    summary = summary[["count", "mean", "median", "std", "min", "25%", "50%", "75%", "max"]].round(2)
    summary.index = [
        "Sleep (min)", "Fitness (min)", "Study (min)", "Coding (min)",
        "Class (min)", "Classes Attended", "Other Activities (min)",
        "Total Tracked (min)", "Free/Unaccounted (min)"
    ]
    st.dataframe(summary, use_container_width=True)

    st.divider()
    st.subheader("Category Breakdowns & Average Activity Minutes")
    categories = ["day_type", "days_feeling", "satisfaction_level", "energy_level"]

    for col in categories:
        st.markdown(f"#### Breakdown by `{col}`")
        c1, c2 = st.columns([1, 2])
        with c1:
            counts = filtered_df[col].value_counts()
            percent = (filtered_df[col].value_counts(normalize=True) * 100).round(2)
            cat_table = pd.DataFrame({"Count": counts, "Percentage (%)": percent})
            st.dataframe(cat_table, use_container_width=True)
        with c2:
            grouped = filtered_df.groupby(col)[activity_cols].mean().round(2)
            grouped.columns = ["Sleep Avg", "Fitness Avg", "Study Avg", "Coding Avg", "Class Avg", "Other Avg"]
            st.dataframe(grouped, use_container_width=True)

    st.divider()
    st.subheader("Correlation Matrix")
    st.dataframe(corr_matrix.style.background_gradient(cmap="coolwarm", vmin=-1, vmax=1), use_container_width=True)

with tab3:
    c1, c2, c3 = st.columns(3)
    c1.info(f"**Available Sheets:** {', '.join(sheet_names)}")
    c2.info(f"**Raw Shape:** {raw_shape[0]} rows × {raw_shape[1]} cols | **Cleaned Rows:** {len(df)}")
    c3.info(f"**Duplicate Rows Removed:** {dups}")

    col_a, col_b = st.columns(2)
    with col_a:
        st.subheader("Missing Values (Before Dropping Blank Rows)")
        st.dataframe(missing_table, use_container_width=True)

    with col_b:
        st.subheader("Outliers Detection (IQR Method)")
        st.dataframe(outlier_df, use_container_width=True)

    st.subheader("Cleaned Dataset Preview")
    st.dataframe(filtered_df, use_container_width=True)
