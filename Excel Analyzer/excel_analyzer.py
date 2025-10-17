# excel_analyzer.py
import streamlit as st
import pandas as pd
import plotly.express as px
import pygwalker as pyg
import dtale
from io import BytesIO
import tempfile
import os

# Configure app
st.set_page_config(
    page_title="Excel Analytics Pro",
    page_icon="📊",
    layout="wide"
)


def analyze_data(df):
    """Perform comprehensive data analysis"""
    analysis = {}

    # Basic stats
    analysis['stats'] = df.describe(include='all')

    # Missing values
    analysis['missing'] = df.isnull().sum()

    # Duplicates
    analysis['duplicates'] = df.duplicated().sum()

    # Correlation matrix (for numeric columns)
    numeric_cols = df.select_dtypes(include=['number']).columns
    if len(numeric_cols) > 1:
        analysis['correlation'] = df[numeric_cols].corr()

    return analysis


def visualize_data(df):
    """Generate automatic visualizations"""
    visuals = []
    numeric_cols = df.select_dtypes(include=['number']).columns

    # Histograms for numeric columns
    for col in numeric_cols:
        fig = px.histogram(df, x=col, title=f'Distribution of {col}')
        visuals.append(('histogram', col, fig))

    # Top categories for text columns
    text_cols = df.select_dtypes(include=['object']).columns
    for col in text_cols:
        if df[col].nunique() < 20:  # Avoid columns with too many unique values
            fig = px.bar(
                df[col].value_counts().reset_index(),
                x='index',
                y=col,
                title=f'Top {col} categories'
            )
            visuals.append(('bar', col, fig))

    # Scatter plot if enough numeric columns
    if len(numeric_cols) >= 2:
        fig = px.scatter(
            df,
            x=numeric_cols[0],
            y=numeric_cols[1],
            title=f'{numeric_cols[0]} vs {numeric_cols[1]}'
        )
        visuals.append(('scatter', f'{numeric_cols[0]}_vs_{numeric_cols[1]}', fig))

    return visuals


def main():
    st.title("📊 Excel Analytics Pro")
    st.markdown("""
    Advanced analysis tool for Excel files with automatic insights and visualizations.
    Supports **XLSX, CSV** formats with up to **100,000 rows**.
    """)

    # File upload
    uploaded_file = st.file_uploader(
        "Upload Excel/CSV file",
        type=['xlsx', 'csv', 'xls'],
        accept_multiple_files=False
    )

    if uploaded_file:
        # Read file
        try:
            if uploaded_file.name.endswith('.csv'):
                df = pd.read_csv(uploaded_file)
            else:
                df = pd.read_excel(uploaded_file)
        except Exception as e:
            st.error(f"Error reading file: {str(e)}")
            return

        # Save to temp file for D-Tale
        with tempfile.NamedTemporaryFile(delete=False, suffix='.csv') as tmp:
            df.to_csv(tmp.name, index=False)
            tmp_path = tmp.name

        # Show basic info
        st.success(f"Successfully loaded {len(df)} rows with {len(df.columns)} columns")

        # Tabbed interface
        tab1, tab2, tab3, tab4 = st.tabs([
            "Data Preview",
            "Analysis",
            "Visualizations",
            "Advanced Tools"
        ])

        with tab1:
            st.subheader("First 10 Rows")
            st.dataframe(df.head(10))

            st.subheader("Column Information")
            col_info = pd.DataFrame({
                'Column': df.columns,
                'Type': df.dtypes.values,
                'Unique Values': df.nunique().values,
                'Missing Values': df.isnull().sum().values
            })
            st.dataframe(col_info)

        with tab2:
            st.subheader("Automated Analysis")
            analysis = analyze_data(df)

            st.write("### Basic Statistics")
            st.dataframe(analysis['stats'])

            st.write("### Missing Values")
            st.dataframe(analysis['missing'].rename("Count"))

            st.write("### Duplicate Rows")
            st.write(f"Total duplicates found: {analysis['duplicates']}")

            if 'correlation' in analysis:
                st.write("### Correlation Matrix")
                fig = px.imshow(
                    analysis['correlation'],
                    text_auto=True,
                    aspect="auto"
                )
                st.plotly_chart(fig, use_container_width=True)

        with tab3:
            st.subheader("Automatic Visualizations")
            visuals = visualize_data(df)

            for viz_type, col, fig in visuals:
                st.plotly_chart(fig, use_container_width=True)

        with tab4:
            st.subheader("Interactive Analysis (PyGWalker)")
            st.info("Drag-and-drop interface for custom analysis")
            pyg_html = pyg.walk(df, return_html=True)
            st.components.v1.html(pyg_html, height=1000, scrolling=True)

            st.subheader("Advanced Tools (D-Tale)")
            st.info("Comprehensive data analysis toolkit")
            dtale.show(df)

        # Download processed data
        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='Data')
            analysis['stats'].to_excel(writer, sheet_name='Statistics')

        st.download_button(
            "Download Analysis Report",
            data=output.getvalue(),
            file_name="analysis_report.xlsx",
            mime="application/vnd.ms-excel"
        )

        # Cleanup
        os.unlink(tmp_path)


if __name__ == "__main__":
    main()

#     Supports Excel and CSV files
#
#     Comprehensive statistical analysis
#
#     Automatic visualization generation
#
#     Interactive PyGWalker integration
#
#     D-Tale advanced analytics
#
#     Exportable reports
#
#     Memory-efficient processing