import streamlit as st
import pandas as pd
from io import BytesIO
import re
import datetime


def clean_sizes_column(df, size_col='Size'):
    """Rimuove 'Sizes' alla fine dei valori nella colonna 'Size'."""
    df[size_col] = df[size_col].apply(
        lambda x: re.sub(r'Sizes$', '', str(x).strip())
    )
    return df


def clean_style_number(df):
    """Rimuove il trattino finale dalla colonna 'Style Number'."""
    df['Style Number'] = df['Style Number'].str.rstrip('-')
    return df


def process_toteme(df):
    """Sposta il codice colore finale dello Style Number nella colonna Color."""

    parts = df['Style Number'].astype('string').str.extract(
        r'^(.+)-(\d{3})$'
    )

    valid_rows = parts[0].notna()

    df.loc[valid_rows, 'Style Number'] = parts.loc[valid_rows, 0]

    df.loc[valid_rows, 'Color'] = (
        parts.loc[valid_rows, 1]
        + ' '
        + df.loc[valid_rows, 'Color'].astype('string').str.strip()
    )

    return df


def pivot_sizes(df, toteme=False):
    """Trasforma le righe delle taglie in colonne."""

    df = clean_sizes_column(df)
    df = clean_style_number(df)

    # Elaborazione specifica TOTEME
    if toteme:
        df = process_toteme(df)

    # Rimozione delle colonne non necessarie
    columns_to_remove = [
        'Image',
        'Total Price (EUR)',
        'Total Units',
        'Units per pack'
    ]

    df.drop(
        columns=columns_to_remove,
        errors='ignore',
        inplace=True
    )

    # Creazione del DataFrame pivotato
    df_pivot = df.pivot_table(
        index=["Season", "Color", "Style Number", "Name"],
        columns='Size',
        values='Qty',
        aggfunc='sum'
    ).reset_index()

    # Combina eventuali colonne multi-livello
    df_pivot.columns = [
        ' '.join(col).strip() if isinstance(col, tuple) else col
        for col in df_pivot.columns.values
    ]

    # Sostituzione degli zeri con valori vuoti
    df_pivot.replace({0: None}, inplace=True)

    # Rimozione delle colonne completamente vuote
    df_pivot.dropna(axis=1, how='all', inplace=True)

    # Ordine delle taglie
    predefined_size_order = [
        "OS", "O/S", "One size", "UNI",
        "XXXS", "XXS", "XXS/XS", "XS",
        "XS/S", "S", "S/M", "M", "M/L",
        "L", "L/XL", "XL", "XXL", "XXXL"
    ]

    size_columns = [
        col for col in df_pivot.columns
        if col not in df.columns
    ]

    predefined_sizes = [
        size for size in predefined_size_order
        if size in size_columns
    ]

    undefined_sizes = [
        size for size in size_columns
        if size not in predefined_size_order
    ]

    numeric_sizes = sorted(
        [size for size in undefined_sizes if size.isdigit()],
        key=int
    )

    non_numeric_sizes = sorted(
        [size for size in undefined_sizes if not size.isdigit()]
    )

    final_size_order = (
        predefined_sizes
        + non_numeric_sizes
        + numeric_sizes
    )

    # Unione con le altre colonne
    non_pivot_cols = df.columns.difference(
        ['Size', 'Qty']
    ).tolist()

    df_final = pd.merge(
        df[non_pivot_cols].drop_duplicates(),
        df_pivot,
        on=["Season", "Color", "Style Number", "Name"],
        how='right'
    )

    # Ordine delle colonne principali
    main_cols_order = [
        "Season",
        "Style Number",
        "Color Code",
        "Color",
        "Name",
        "Wholesale (EUR)",
        "M.S.R.P. (EUR)",
        "Division",
        "Department",
        "Category",
        "Subcategory",
        "Product Notes",
        "Ship Start",
        "Ship End",
        "Prebook",
        "Country of Origin",
        "Fabric Description",
        "Total Price (EUR)",
        "Total Units"
    ]

    ordered_main_cols = [
        col for col in main_cols_order
        if col in df_final.columns
    ]

    additional_cols = [
        col for col in non_pivot_cols
        if col not in main_cols_order
        and col in df_final.columns
    ]

    final_columns = (
        ordered_main_cols
        + additional_cols
        + final_size_order
    )

    df_final = df_final[final_columns]

    return df_final


def convert_df_to_excel(df, file_name):
    """Converte il DataFrame in un file Excel."""

    output = BytesIO()

    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(
            writer,
            index=False,
            sheet_name='Sheet1',
            float_format="%.2f",
            na_rep=''
        )

    output.seek(0)

    processed_file_name = (
        file_name.split('.')[0] + '_processed.xlsx'
    )

    return output.getvalue(), processed_file_name


def load_data(file_path):
    """Carica i dati da un file Excel."""
    return pd.read_excel(file_path)


def convert_excel_dates(df):
    """Converte le date nel formato YYYY-MM-DD."""

    date_columns = ['Ship Start', 'Ship End']

    for col in date_columns:
        df[col] = pd.to_datetime(
            df[col],
            unit='d'
        ).dt.strftime('%Y-%m-%d')

    return df


# INTERFACCIA STREAMLIT

st.title('NuOrder > Excel v1.3')

uploaded_file = st.file_uploader(
    "Carica il tuo file Excel",
    type=['xlsx']
)

# Flag TOTEME
toteme = st.checkbox(
    "TOTEME",
    value=False,
    help="Sposta il codice colore finale dello Style Number nella colonna Color."
)

if uploaded_file is not None:

    df = load_data(uploaded_file)

    if not df.empty:

        if toteme:
            st.info("Elaborazione specifica TOTEME attiva.")

        df_final = pivot_sizes(df, toteme=toteme)

        df_final = convert_excel_dates(df_final)

        processed_data, processed_file_name = convert_df_to_excel(
            df_final,
            uploaded_file.name
        )

        st.download_button(
            label="📥 Scarica Excel",
            data=processed_data,
            file_name=processed_file_name,
            mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )

    else:
        st.error(
            "Il DataFrame caricato è vuoto. "
            "Si prega di caricare un file con i dati."
        )

else:
    st.info("Attendere il caricamento di un file Excel.")
