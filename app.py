import io, os, tempfile
import streamlit as st
from memoformat_engine import formater, export_pdf
from engine.metadata import extract_cover_meta

st.set_page_config(page_title="MemoFormat CM – prototype", page_icon="📄")
st.title("📄 MemoFormat CM — prototype")
st.caption("Teste le moteur sur de vrais manuscrits. Rien n'est conservé après le traitement.")

PROFILS = {"Times New Roman 12": ("Times New Roman", 12), "Arial 11": ("Arial", 11), "Calibri 11": ("Calibri", 11)}

src = st.file_uploader("Manuscrit brut (.docx)", type="docx")
c1, c2 = st.columns(2)
type_doc = c1.selectbox("Type", ["RAPPORT DE STAGE", "MÉMOIRE DE FIN D'ÉTUDES"])
profil = c2.selectbox("Police", list(PROFILS))
langue = st.radio("Langue", ["fr", "en"], horizontal=True)

with st.expander("Page de garde", expanded=True):
    mode_meta = st.radio(
        "Remplissage de la page de garde",
        ["Saisie manuelle", "Pré-remplir automatiquement depuis le .docx"],
        horizontal=True,
    )
    prefill = {}
    if mode_meta == "Pré-remplir automatiquement depuis le .docx":
        if src is None:
            st.info("Chargez d'abord un manuscrit `.docx` pour pré-remplir automatiquement les champs.")
        else:
            file_key = (src.name, src.size)
            if st.session_state.get("_meta_file_key") != file_key:
                res_meta = extract_cover_meta(io.BytesIO(src.getvalue()))
                st.session_state["_meta_file_key"] = file_key
                st.session_state["_meta_detected"] = res_meta.get("detected", False)
                st.session_state["_meta_prefill"] = res_meta.get("meta", {})
            prefill = st.session_state.get("_meta_prefill", {})
            if st.session_state.get("_meta_detected") and prefill:
                st.success(f"{len(prefill)} champ(s) extrait(s) automatiquement. Vérifiez et corrigez si besoin.")
            else:
                st.warning("Aucune page de garde claire détectée : complétez les champs manuellement.")

    meta = {"type": type_doc}
    meta["ministere"] = st.text_input("Ministère", prefill.get("ministere", "Ministère de l'Enseignement Supérieur"))
    meta["ministere_en"] = st.text_input("Ministère (anglais, optionnel)", prefill.get("ministere_en", "Ministry of Higher Education"))
    meta["universite"] = st.text_input("Université / Institut", prefill.get("universite", ""))
    meta["filiere"] = st.text_input("Filière / Spécialité", prefill.get("filiere", ""))
    meta["niveau"] = st.text_input("Niveau", prefill.get("niveau", ""))
    meta["theme"] = st.text_area("Thème", prefill.get("theme", ""))
    meta["etudiant"] = st.text_input("Nom de l'étudiant", prefill.get("etudiant", ""))
    meta["matricule"] = st.text_input("Matricule", prefill.get("matricule", ""))
    meta["encadreur_acad"] = st.text_input("Encadreur académique (grade + nom)", prefill.get("encadreur_acad", ""))
    meta["encadreur_pro"] = st.text_input("Encadreur professionnel (fonction + nom)", prefill.get("encadreur_pro", ""))
    meta["entreprise"] = st.text_input("Entreprise d'accueil", prefill.get("entreprise", ""))
    meta["annee"] = st.text_input("Année académique", prefill.get("annee", "2025-2026"))
    logo = st.file_uploader("Logo établissement", type=["png", "jpg", "jpeg"])
    logo_ent = st.file_uploader("Logo entreprise", type=["png", "jpg", "jpeg"])

with st.expander("⚙️ Paramètres avancés", expanded=False):
    api_key = st.text_input(
        "Clé Google AI (Gemini) — optionnelle",
        type="password",
        help="Si renseignée, active la correction sémantique des titres ambigus via Gemini 3.8 Flash.",
        value=os.environ.get("GOOGLE_API_KEY", ""),
    )

# Export PDF temporairement en pause (mise à jour des champs TOC/listes non active sans UNO)
want_pdf = st.checkbox("Générer aussi le PDF (temporairement en pause)", value=False, disabled=True)

if st.button("Formater", type="primary", disabled=src is None):
    with st.spinner("Mise en page en cours…"):
        with tempfile.TemporaryDirectory() as d:
            sp, op = os.path.join(d, "source.docx"), os.path.join(d, "memoire_formate.docx")
            open(sp, "wb").write(src.getvalue())
            font, size = PROFILS[profil]
            rap = formater(sp, op, meta, font, size,
                           io.BytesIO(logo.getvalue()) if logo else None,
                           io.BytesIO(logo_ent.getvalue()) if logo_ent else None,
                           langue, api_key=api_key or None)
            st.session_state.update(docx=open(op, "rb").read(), rap=rap, pdf=None, msg="")
            if want_pdf:
                try:
                    pdf, msg = export_pdf(op, d)
                    st.session_state.update(pdf=open(pdf, "rb").read() if pdf and os.path.exists(pdf) else None, msg=msg)
                except Exception as e:
                    st.session_state["msg"] = f"Erreur PDF : {e}"

if "docx" in st.session_state:
    rap = st.session_state["rap"]
    st.success("Document généré.")
    t = rap["titres"]
    docling_badge = "🟢 Docling actif" if rap.get("docling_available") else "🟢 Mode natif python-docx + XML"
    sem = rap.get("semantic", {})
    if sem.get("gemini_calls", 0) > 0:
        docling_badge += f" · 🤖 Gemini ({sem.get('reclassified', 0)} titre(s) corrigé(s))"
    st.caption(docling_badge)
    sub_levels = sum(t[3:]) if len(t) > 3 else 0
    titres_txt = f"{t[0]} H1, {t[1]} H2, {t[2]} H3" + (f", {sub_levels} H4+" if sub_levels else "")
    st.write(f"**Titres détectés** : {titres_txt} · "
             f"**Figures** : {rap['fig']} · **Tableaux** : {rap['tab']} · "
             f"**Images** : {rap['images']} · **Tableaux (total)** : {rap['tableaux']}")
    for a in rap["alertes"]:
        st.warning(a)
    if st.session_state.get("msg"):
        st.info(st.session_state["msg"])
    st.download_button("⬇️ Télécharger le .docx", st.session_state["docx"], "memoire_formate.docx")
    if st.session_state.get("pdf"):
        st.download_button("⬇️ Télécharger le PDF", st.session_state["pdf"], "memoire_formate.pdf")
    st.caption("Dans Word : à l'ouverture, accepte la mise à jour des champs pour afficher le sommaire.")
