# Clean Geo Canada – Streamlit App

Application Streamlit pour nettoyer et normaliser les champs géographiques canadiens :

- Ville  
- Région / Province  
- Code postal  
- Pays  

Formats supportés : CSV, XLSX

---

## 🚀 Fonctionnalités
- Normalisation des villes (accents, traits d’union, règles personnalisées)
- Conversion des provinces en codes (QC, ON, BC, etc.)
- Inférence de la province à partir de la ville (Canada seulement)
- Normalisation des codes postaux (A1A 1A1)
- Nettoyage du champ Pays
- Téléchargement CSV et Excel

---

## ▶️ Lancer l’application localement

```bash
pip install -r requirements.txt
streamlit run app_clean_geo_canada.py
