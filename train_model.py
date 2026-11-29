import pandas as pd
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.preprocessing import StandardScaler
from sklearn.ensemble import RandomForestClassifier
from sklearn.model_selection import train_test_split
import pickle

# Load the dataset
data = pd.read_excel("augmented_internship_data.xlsx")  # Replace with your file name

# Fill missing values if any
data = data.fillna('')

# Function to combine all features into text for vectorizer
def combine_features(row):
    # Numeric features converted to string
    numeric_features = f"{row['Proficiency']} {row['GPA']} {row['Projects']} {row['Certifications']}"
    # Categorical and text features
    text_features = f"{row['Skills']} {row['Interests']} {row['Environment']} {row['Personality']} {row['PastInternship']}"
    return f"{text_features} {numeric_features}"

# Apply to dataset
data['Combined'] = data.apply(combine_features, axis=1)

# Input features and labels
X_text = data['Combined']
y_internship = data['InternshipMatch']
y_career = data['CareerMatch']

# Vectorize text features
vectorizer = TfidfVectorizer(max_features=1000)
X_vectorized = vectorizer.fit_transform(X_text)

# Split data
X_train_i, X_test_i, y_train_i, y_test_i = train_test_split(X_vectorized, y_internship, test_size=0.2, random_state=42)
X_train_c, X_test_c, y_train_c, y_test_c = train_test_split(X_vectorized, y_career, test_size=0.2, random_state=42)

# Train Random Forest for internships
internship_model = RandomForestClassifier(n_estimators=200, random_state=42)
internship_model.fit(X_train_i, y_train_i)

# Train Random Forest for careers
career_model = RandomForestClassifier(n_estimators=200, random_state=42)
career_model.fit(X_train_c, y_train_c)

# Save models
with open("vectorizer.pkl", "wb") as f:
    pickle.dump(vectorizer, f)
with open("internship_model.pkl", "wb") as f:
    pickle.dump(internship_model, f)
with open("career_model.pkl", "wb") as f:
    pickle.dump(career_model, f)

print("Training complete. Models saved: vectorizer.pkl, internship_model.pkl, career_model.pkl")
