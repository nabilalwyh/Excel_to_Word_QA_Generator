# Excel to SIT Word Generator

Aplikasi Streamlit untuk mengubah satu file Excel yang sudah berisi test case dan embedded evidence menjadi dokumen Word SIT.

## Menjalankan lokal

```bash
python -m venv .venv
.venv\\Scripts\\activate
pip install -r requirements.txt
streamlit run app.py
```

Template SIT Word sudah disertakan sebagai `template_sit.docx`.

## Format input

- File Excel `.xlsx`
- Worksheet berisi kolom No, Features, Test Case, Test Type, Expected Result, Test Status, Tanggal Test, Capture Test, Keterangan.
- Evidence harus berupa gambar embedded di worksheet yang sama dengan test case.
- Gambar dikaitkan dengan test case berdasarkan anchor barisnya di Excel.
