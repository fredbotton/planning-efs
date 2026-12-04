
import streamlit as st
import subprocess, sys, os, tempfile, datetime as dt

st.set_page_config(page_title="Planning Parkings MTY", layout="centered")
st.title("🚗 Planning Parkings MTY")
st.write("Génère le planning des parkings à partir d'un planning cycle (.xlsm / .xlsx).")

uploaded = st.file_uploader("1. Dépose ton fichier cycle", type=["xlsm","xlsx"])

col1, col2 = st.columns(2)
with col1:
    use_du = st.checkbox("Filtrer à partir du...", value=False)
    date_du = st.date_input("Du", value=dt.date.today(), disabled=not use_du)
with col2:
    use_au = st.checkbox("Filtrer jusqu'au...", value=False)
    date_au = st.date_input("Au", value=dt.date.today(), disabled=not use_au)

if uploaded is not None:
    st.success(f"Fichier reçu : {uploaded.name} ({uploaded.size/1024:.0f} Ko)")
    if st.button("✨ Générer le fichier parkings", type="primary", use_container_width=True):
        with st.spinner("Génération en cours..."):
            with tempfile.TemporaryDirectory() as tmp:
                src_path = os.path.join(tmp, uploaded.name)
                with open(src_path, "wb") as f:
                    f.write(uploaded.getbuffer())
                out_name = "parkings_" + os.path.splitext(uploaded.name)[0] + ".xlsx"
                out_path = os.path.join(tmp, out_name)
                cmd = [sys.executable, "generer_parkings.py", src_path, out_path]
                if use_du:
                    cmd += ["--du", date_du.isoformat()]
                if use_au:
                    cmd += ["--au", date_au.isoformat()]
                proc = subprocess.run(cmd, capture_output=True, text=True, cwd=os.path.dirname(os.path.abspath(__file__)))
                if proc.returncode != 0:
                    st.error("Erreur lors de la génération")
                    st.code(proc.stdout + "\n" + proc.stderr)
                else:
                    st.success("Fichier généré !")
                    st.code(proc.stdout)
                    with open(out_path, "rb") as f:
                        data = f.read()
                    st.download_button("⬇️ Télécharger le fichier parkings", data=data, file_name=out_name, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary", use_container_width=True)
else:
    st.info("En attente de ton fichier cycle...")

st.divider()
st.caption("Onglets produits : Parkings • Détail • Règles — Mêmes règles que ton script actuel.")
