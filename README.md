# Internship & Career Recommendation (ML Project)

A Flask web app that uses machine learning (TF-IDF + Random Forest) to recommend internships and career paths. Includes role-based login (Admin / Mentor / Intern), intern registration, and PDF report generation.

## Files
- `app.py` – Flask web app
- `train_model.py` – trains the models from `augmented_internship_data.xlsx`
- `vectorizer.pkl`, `internship_model.pkl`, `career_model.pkl` – trained models used by the app
- `augmented_internship_data.xlsx` – training dataset

## Tech stack
Python, Flask, scikit-learn, pandas, openpyxl, ReportLab

## Run
```bash
pip install -r requirements.txt
python train_model.py   # optional: retrain the models
python app.py           # then open http://127.0.0.1:5000
```

## Demo logins
`admin / admin123`, `mentor / mentor456`, `intern / intern789` (demo only, change before any real deployment).
