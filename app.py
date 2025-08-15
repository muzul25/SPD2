import streamlit as st
import pandas as pd
import io
import zipfile
from openpyxl import load_workbook

st.set_page_config(page_title="Generator Template SPD 2", page_icon="📄")

st.title("📄 Generator Template SPD 2")

# Upload database dan template
db_file = st.file_uploader("Upload Database (Excel/CSV)", type=["xlsx", "csv"])
template_file = st.file_uploader("Upload Template SPD", type=["xlsx"])

if db_file and template_file:
    # Baca database
    if db_file.name.endswith(".csv"):
        df = pd.read_csv(db_file)
    else:
        df = pd.read_excel(db_file)

    # Pastikan kolom yang dibutuhkan ada
    required_cols = [
        "Nama",
        "Transport tiket berangkat",
        "Taksi berangkat/kereta bandara",
        "Transport tiket pulang",
        "Taksi pulang kereta bandara",
        "Transport Lokal"
    ]

    if not all(col in df.columns for col in required_cols):
        st.error(f"Kolom database harus mengandung: {', '.join(required_cols)}")
    else:
        st.subheader("Preview Database")
        st.dataframe(df.head())

        # -----------------------------
        # DOWNLOAD PER NAMA
        # -----------------------------
        nama_terpilih = st.selectbox("Pilih Nama", df["Nama"].unique())

        if st.button("🔄 Generate Template (Satu Nama)"):
            data_row = df[df["Nama"] == nama_terpilih].iloc[0]
            wb = load_workbook(template_file)
            ws = wb.active

            # Isi data
            ws["D26"] = data_row["Nama"]
            ws["C11"] = data_row["Transport tiket berangkat"]
            ws["C12"] = data_row["Taksi berangkat/kereta bandara"]
            ws["C13"] = data_row["Transport tiket pulang"]
            ws["C14"] = data_row["Taksi pulang kereta bandara"]
            ws["C15"] = data_row["Transport Lokal"]
            ws["C17"] = sum([
                data_row["Transport tiket berangkat"],
                data_row["Taksi berangkat/kereta bandara"],
                data_row["Transport tiket pulang"],
                data_row["Taksi pulang kereta bandara"],
                data_row["Transport Lokal"]
            ])

            buffer = io.BytesIO()
            wb.save(buffer)
            buffer.seek(0)

            st.success(f"Template untuk {nama_terpilih} berhasil dibuat!")
            st.download_button(
                label="📥 Download File",
                data=buffer,
                file_name=f"Template_{nama_terpilih}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

        # -----------------------------
        # DOWNLOAD SEMUA NAMA (ZIP)
        # -----------------------------
        if st.button("📦 Generate Semua Template (ZIP)"):
            zip_buffer = io.BytesIO()

            with zipfile.ZipFile(zip_buffer, "w") as zf:
                for _, row in df.iterrows():
                    wb = load_workbook(template_file)
                    ws = wb.active

                    ws["D26"] = row["Nama"]
                    ws["C11"] = row["Transport tiket berangkat"]
                    ws["C12"] = row["Taksi berangkat/kereta bandara"]
                    ws["C13"] = row["Transport tiket pulang"]
                    ws["C14"] = row["Taksi pulang kereta bandara"]
                    ws["C15"] = row["Transport Lokal"]
                    ws["C17"] = sum([
                        row["Transport tiket berangkat"],
                        row["Taksi berangkat/kereta bandara"],
                        row["Transport tiket pulang"],
                        row["Taksi pulang kereta bandara"],
                        row["Transport Lokal"]
                    ])

                    file_buffer = io.BytesIO()
                    wb.save(file_buffer)
                    file_buffer.seek(0)

                    zf.writestr(f"Template_{row['Nama']}.xlsx", file_buffer.read())

            zip_buffer.seek(0)

            st.success("Semua template berhasil dibuat!")
            st.download_button(
                label="📥 Download ZIP Semua Template",
                data=zip_buffer,
                file_name="Semua_Template_SPD.zip",
                mime="application/zip"
            )
