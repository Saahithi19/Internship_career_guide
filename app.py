from flask import Flask, render_template_string, request, redirect, url_for
import os
import tempfile
from openpyxl import Workbook, load_workbook
import pickle
from flask import session
import random
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.lib import colors
from io import BytesIO
from flask import make_response


USERS_FILE = os.path.join(tempfile.gettempdir(), 'users.pkl')

def load_users():
    if os.path.exists(USERS_FILE):
        with open(USERS_FILE, 'rb') as f:
            return pickle.load(f)
    # Default users
    return {
        "admin": {"password": "admin123", "role": "Admin"},
        "mentor": {"password": "mentor456", "role": "Mentor"},
        "intern": {"password": "intern789", "role": "Intern"}
    }

def save_users():
    with open(USERS_FILE, 'wb') as f:
        pickle.dump(USERS, f)



app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "dev-only-change-me")

# Excel file setup
EXCEL_FILE = os.path.join(tempfile.gettempdir(), 'interns.xlsx')

def init_excel():
    if not os.path.exists(EXCEL_FILE):
        wb = Workbook()
        ws = wb.active
        ws.title = "Interns"
        ws.append(["Name", "Email", "Department", "Status"])
        wb.save(EXCEL_FILE)

def save_to_excel(name, email, dept, status):
    try:
        wb = load_workbook(EXCEL_FILE)
        ws = wb["Interns"]
        ws.append([name, email, dept, status])
        wb.save(EXCEL_FILE)
    except Exception as e:
        print("Excel Write Error:", e)

init_excel()

# Load ML models
with open("vectorizer.pkl", "rb") as f:
    vectorizer = pickle.load(f)
with open("internship_model.pkl", "rb") as f:
    internship_model = pickle.load(f)
with open("career_model.pkl", "rb") as f:
    career_model = pickle.load(f)

interns = [
    {"name": "June", "dept": "Python", "status": "Completed"},
    {"name": "Vismay", "dept": "A360", "status": "In Progress"},
    {"name": "Saahithi", "dept": "Python", "status": "Completed"},
]

# ================== Base HTML ==================
base_template = """
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <title>{{ title }} | Interns Guide</title>
  <script src="https://cdn.tailwindcss.com"></script>
  <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css">
</head>
<body class="bg-gradient-to-br from-indigo-50 to-purple-100 min-h-screen flex">

<!-- Sidebar -->
<aside class="w-64 bg-indigo-900 text-white flex flex-col">
  <div class="text-2xl font-bold p-6 border-b border-indigo-700 flex items-center gap-2">
    <p class="text-sm text-indigo-200 mt-2 px-6">ðŸ‘‹ {{ session.get('user') }} ({{ session.get('role') }})</p>
    <i class="fa-solid fa-user-graduate text-yellow-400"></i> Career Guide
  </div>

  <nav class="flex-1 p-4 space-y-2">
    <a href="/" class="block py-2.5 px-4 rounded hover:bg-indigo-700">
      <i class="fa-solid fa-house mr-2"></i>Dashboard
    </a>

    <!-- Register Intern link -->
    <a href="/registration" class="block py-2.5 px-4 rounded hover:bg-indigo-700">
      <i class="fa-solid fa-user-plus mr-2"></i>Register Intern
    </a>

    <a href="/onboarding" class="block py-2.5 px-4 rounded hover:bg-indigo-700">
      <i class="fa-solid fa-list-check mr-2"></i>Onboarding
    </a>
    <a href="/modules" class="block py-2.5 px-4 rounded hover:bg-indigo-700">
      <i class="fa-solid fa-book-open mr-2"></i>Modules
    </a>
    <a href="/career-guide" class="block py-2.5 px-4 rounded hover:bg-indigo-700">
      <i class="fa-solid fa-compass mr-2"></i>Career Guide
    </a>
    <a href="/contact" class="block py-2.5 px-4 rounded hover:bg-indigo-700">
      <i class="fa-solid fa-envelope mr-2"></i>Contact
    </a>

    <!-- Logout Link -->
    {% if session.get('user') %}
    <a href="/logout" class="block py-2.5 px-4 rounded hover:bg-indigo-700 text-red-400">
      <i class="fa-solid fa-right-from-bracket mr-2"></i>Logout
    </a>
    {% endif %}
  </nav>

  <footer class="p-4 text-xs text-center text-gray-300 border-t border-indigo-700">
    Â© 2025 Interns Career Portal
  </footer>
</aside>


  <!-- Main Content -->
  <main class="flex-1 p-10">
    <div class="bg-white rounded-2xl shadow-lg p-8">
      {{ content|safe }}
    </div>
  </main>

</body>
</html>
"""

USERS = {
    "admin": {"password": "admin123", "role": "Admin"},
    "mentor": {"password": "mentor456", "role": "Mentor"},
    "intern": {"password": "intern789", "role": "Intern"}
}


# ================== ROUTES ==================

@app.route('/')
def home():
    role = "Admin"


    total = len(interns)
    in_progress = sum(1 for i in interns if i['status'] == "In Progress")
    completed = sum(1 for i in interns if i['status'] == "Completed")

    if role == "Admin":
        role_msg = f"<p class='text-lg text-gray-700 mt-4'>ðŸ‘‘ Logged in as <b>Admin</b> â€” You can manage all interns and mentors.</p>"
    elif role == "Mentor":
        role_msg = f"<p class='text-lg text-gray-700 mt-4'>ðŸ§‘â€ðŸ« Logged in as <b>Mentor</b> â€” You can view and guide interns in your department.</p>"
    else:
        role_msg = f"<p class='text-lg text-gray-700 mt-4'>ðŸ™‹ Logged in as <b>Intern</b> â€” View your progress and explore learning modules.</p>"

    content = f"""
    <h2 class='text-3xl font-semibold text-indigo-900 mb-6'>ðŸ“Š Dashboard Overview</h2>
    <div class='grid md:grid-cols-3 gap-6'>
      <div class='bg-orange-100 rounded-xl p-6 text-center shadow'>
        <p class='text-5xl font-bold text-orange-600'>{total}</p>
        <p class='text-gray-700 font-semibold mt-2'>Total Interns</p>
      </div>
      <div class='bg-blue-100 rounded-xl p-6 text-center shadow'>
        <p class='text-5xl font-bold text-blue-600'>{in_progress}</p>
        <p class='text-gray-700 font-semibold mt-2'>In Progress</p>
      </div>
      <div class='bg-green-100 rounded-xl p-6 text-center shadow'>
        <p class='text-5xl font-bold text-green-600'>{completed}</p>
        <p class='text-gray-700 font-semibold mt-2'>Completed</p>
      </div>
    </div>
    {role_msg}
    <p class='mt-10 text-gray-600 text-center text-lg'>Welcome to the <b>Intern & Career Guide</b> â€” your AI-powered internship and career navigator ðŸš€</p>
    """
    return render_template_string(base_template, title="Dashboard", content=content)


@app.route('/registration', methods=['GET', 'POST'])
def registration():
    role = session.get('role', 'Admin')  # Using session role

    if role not in ['Admin', 'Mentor']:
        error_msg = "<div class='bg-red-50 border-l-4 border-red-500 text-red-800 p-4 rounded-md mb-5'>âŒ Access denied! Only Admins or Mentors can register interns.</div>"
        return render_template_string(base_template, title="Access Denied", content=error_msg)

    if request.method == 'POST':
        try:
            name = request.form['name']
            username = name.lower().replace(" ", "")
            password = "default123"
            email = request.form['email']
            dept = request.form['dept']

            if username not in USERS:
                USERS[username] = {"password": password, "role": "Intern"}
                save_users()

            interns.append({"name": name, "dept": dept, "status": "In Progress"})
            save_to_excel(name, email, dept, "In Progress")

            success_msg = f"""
            <div class='bg-green-50 border-l-4 border-green-500 text-green-800 p-4 rounded-md mb-5'>
              âœ… <b>{name}</b> registered successfully! Login with username: <b>{username}</b> and password: <b>{password}</b>
            </div>
            """
            return render_template_string(base_template, title="Registration Successful", content=success_msg + registration_form_html())

        except Exception as e:
            error_msg = f"<div class='bg-red-50 border-l-4 border-red-500 text-red-800 p-4 rounded-md'>âŒ Error: {e}</div>"
            return render_template_string(base_template, title="Registration Error", content=error_msg + registration_form_html())

    return render_template_string(base_template, title="Register Intern", content=registration_form_html())


def registration_form_html():
    """Styled registration form with dropdown for department"""
    return """
    <h2 class='text-3xl font-semibold text-indigo-900 mb-4'>ðŸ“ Intern Registration Form</h2>
    <p class='text-gray-700 mb-5'>Fill in the details below to register for the internship program.</p>

    <form method='post' style='max-width:700px; margin:auto;'>

      <label>Full Name:</label>
      <input type='text' name='name' placeholder='Enter your full name' required>

      <label>Email Address:</label>
      <input type='email' name='email' placeholder='example@gmail.com' required>

      <label>Department / Domain:</label>
      <select name='dept' required>
        <option disabled selected value>-- Choose a Department --</option>
        <option>Python</option>
        <option>Data Science</option>
        <option>Web Development</option>
        <option>AI & ML</option>
        <option>Cloud Computing</option>
        <option>UI/UX Design</option>
      </select>

      <input type='submit' value='Register Intern'>

    </form>

    <style>
      form label { display:block; margin-top:15px; font-weight:600; color:#1a237e; }
      form input, form select {
        width:100%; padding:10px; border-radius:8px; border:1px solid #ccc; margin-top:5px;
        transition:0.3s;
      }
      form input:focus, form select:focus {
        border-color:#1a237e; box-shadow:0 0 4px rgba(26,35,126,0.3); outline:none;
      }
      input[type="submit"] {
        margin-top:20px; background:#1a237e; color:white; border:none; cursor:pointer; padding:12px;
        border-radius:8px; font-weight:600;
      }
      input[type="submit"]:hover { background:#0d47a1; transform:scale(1.02); }
    </style>
    """




@app.route('/onboarding')
def onboarding():
            role = "Admin"

            rows = "".join(f"<tr><td class='border p-3'>{i['name']}</td><td class='border p-3'>{i['dept']}</td><td class='border p-3'>{i['status']}</td></tr>" for i in interns)
            content = f"""
    <h2 class='text-3xl font-semibold text-indigo-900 mb-6'>ðŸ§­ Onboarding Status</h2>
    <table class='w-full border border-gray-300 rounded-lg overflow-hidden'>
      <thead class='bg-indigo-100'>
        <tr><th class='p-3'>Name</th><th class='p-3'>Department</th><th class='p-3'>Status</th></tr>
      </thead>
      <tbody>{rows}</tbody>
    </table>
    """
            return render_template_string(base_template, title="Onboarding", content=content)
@app.route('/modules')
def modules():
    role = "Admin"

    # Define categorized training modules with their URLs
    module_data = {
        "Python Development": [
            {"name": "Python Basics", "duration": "2 Weeks", "level": "Beginner", "status": "Completed",
             "url": "https://www.w3schools.com/python/python_intro.asp"},
            {"name": "OOPs in Python", "duration": "1 Week", "level": "Intermediate", "status": "In Progress",
             "url": "https://realpython.com/python3-object-oriented-programming/"},
            {"name": "Flask Web Development", "duration": "2 Weeks", "level": "Intermediate", "status": "Not Started",
             "url": "https://flask.palletsprojects.com/en/2.3.x/tutorial/"},
            {"name": "Automation with Python", "duration": "1 Week", "level": "Advanced", "status": "Not Started",
             "url": "https://automatetheboringstuff.com/"},
        ],
        "Data Science & AI": [
            {"name": "Data Analysis with Pandas", "duration": "2 Weeks", "level": "Intermediate", "status": "In Progress",
             "url": "https://pandas.pydata.org/docs/getting_started/index.html"},
            {"name": "Machine Learning Fundamentals", "duration": "3 Weeks", "level": "Intermediate", "status": "Not Started",
             "url": "https://scikit-learn.org/stable/tutorial/index.html"},
            {"name": "Deep Learning with TensorFlow", "duration": "3 Weeks", "level": "Advanced", "status": "Not Started",
             "url": "https://www.tensorflow.org/tutorials"},
            {"name": "AI for Everyone", "duration": "1 Week", "level": "Beginner", "status": "Completed",
             "url": "https://www.coursera.org/learn/ai-for-everyone"},
        ],
        "Web & Cloud": [
            {"name": "HTML, CSS, JS Essentials", "duration": "2 Weeks", "level": "Beginner", "status": "Completed",
             "url": "https://www.w3schools.com/"},
            {"name": "React Basics", "duration": "2 Weeks", "level": "Intermediate", "status": "Not Started",
             "url": "https://reactjs.org/tutorial/tutorial.html"},
            {"name": "Backend with Node.js", "duration": "3 Weeks", "level": "Intermediate", "status": "Not Started",
             "url": "https://nodejs.dev/learn"},
            {"name": "Cloud Basics (AWS & Azure)", "duration": "2 Weeks", "level": "Intermediate", "status": "Not Started",
             "url": "https://aws.amazon.com/training/intro_series/"},
        ],
        "Career & Soft Skills": [
            {"name": "Resume Building", "duration": "3 Days", "level": "Beginner", "status": "Completed",
             "url": "https://www.thebalancecareers.com/resume-writing-4161921"},
            {"name": "Interview Preparation", "duration": "1 Week", "level": "Intermediate", "status": "In Progress",
             "url": "https://www.interviewbit.com/practice/"},
            {"name": "Communication Skills", "duration": "1 Week", "level": "Beginner", "status": "Completed",
             "url": "https://www.coursera.org/learn/wharton-communication-skills"},
            {"name": "Teamwork & Leadership", "duration": "1 Week", "level": "Intermediate", "status": "Not Started",
             "url": "https://www.coursera.org/learn/leading-teams"},
        ]
    }

    # Generate HTML
    content = """
    <h2 class='text-3xl font-semibold text-indigo-900 mb-4'>ðŸ“š Training Modules Overview</h2>
    <p class='text-gray-700 mb-6'>Explore your learning roadmap with categorized modules to build both technical and soft skills.</p>
    """

    for category, modules in module_data.items():
        content += f"<div class='mb-8'><h3 class='text-2xl font-semibold text-indigo-800 mb-3'>{category}</h3>"
        content += "<table style='width:100%; border-collapse:collapse; border-radius:8px; overflow:hidden;'>"
        content += "<tr style='background:#e8eaf6;'><th>Module Name</th><th>Duration</th><th>Level</th><th>Status</th></tr>"

        for m in modules:
            # Badge colors for status
            if m['status'] == "Completed":
                color = "#66bb6a"
            elif m['status'] == "In Progress":
                color = "#ffb300"
            else:
                color = "#9e9e9e"

            # Make module name a clickable link
            content += f"""
            <tr style='border-bottom:1px solid #ddd; text-align:center;'>
              <td style='padding:10px;'><a href='{m['url']}' target='_blank' class='text-indigo-700 hover:underline'>{m['name']}</a></td>
              <td style='padding:10px;'>{m['duration']}</td>
              <td style='padding:10px;'>{m['level']}</td>
              <td style='padding:10px;'>
                <span style='background:{color}; color:white; padding:5px 10px; border-radius:8px; font-size:13px;'>{m['status']}</span>
              </td>
            </tr>
            """

        content += "</table></div>"

    content += """
    <div class='mt-6 p-4 bg-indigo-50 rounded-xl border border-indigo-100'>
      <h3 class='text-xl font-semibold text-indigo-800 mb-2'>âœ¨ Pro Tip</h3>
      <p class='text-gray-700'>Complete at least one module from each category to unlock the <b>"All-Rounder Badge"</b> in your intern profile.</p>
    </div>
    """

    return render_template_string(base_template, title="Modules", content=content)


@app.route('/career-guide', methods=['GET', 'POST'])
def career_guide():
    # Options for form inputs
    skill_options = ["Python", "Machine Learning", "Web Development", "Data Analysis", "AI", "Cloud Computing"]
    interest_options = ["Research", "Software Development", "Data Science", "AI/ML", "Business Analysis", "Cybersecurity"]
    env_options = ["Remote", "Startup", "Corporate", "Research Lab", "Freelance"]
    personality_options = ["Analytical", "Creative", "Leader", "Problem Solver", "Team Player"]

    def smooth_probabilities(probs, gpa, experience):
        smoothed = []
        for p in probs:
            if p >= 0.9:
                smoothed.append(round(random.uniform(0.82, 0.97), 3))
            elif p >= 0.6:
                smoothed.append(round(random.uniform(0.65, 0.8), 3))
            elif p >= 0.3:
                smoothed.append(round(random.uniform(0.45, 0.65), 3))
            else:
                smoothed.append(round(random.uniform(0.15, 0.4), 3))

        # Adjust based on GPA and experience
        boost = 1 + (float(gpa) - 7.0) / 30  # small boost if GPA > 7
        if experience == "Yes":
            boost += 0.05  # extra 5% if interned before

        smoothed = [p * boost for p in smoothed]
        total = sum(smoothed)
        if total > 0:
            smoothed = [p / total for p in smoothed]
        return smoothed

    # Dynamic messages (same as before)
    def generate_intern_message(cls, skills, prof, env, personality):
        reasons, next_steps = [], []
        if cls == "Python Developer":
            if "Python" in skills:
                reasons.append("Strong foundation in Python")
            next_steps.append("Work on automation or web apps")
        elif cls == "Data Science Intern":
            if "Data Analysis" in skills:
                reasons.append("Good analytical mindset")
            next_steps.append("Try small data visualization projects")
        elif cls == "AI/ML Intern":
            if "AI" in skills or "Machine Learning" in skills:
                reasons.append("Interest aligns with AI & ML domain")
            next_steps.append("Experiment with ML models on Kaggle")
        elif cls == "Web Developer":
            reasons.append("Experience in web design and logic building")
            next_steps.append("Build portfolio websites")
        elif cls == "Cloud Engineer":
            reasons.append("Interest in scalable apps and deployment")
            next_steps.append("Learn AWS or Azure basics")
        return {"reason": ". ".join(reasons), "next_step": ". ".join(next_steps)}

    def generate_career_message(cls, skills, prof, env, personality):
        reasons, next_steps = [], []
        if cls == "Data Scientist":
            reasons.append("Strong data understanding and logic")
            next_steps.append("Work on an end-to-end ML project")
        elif cls == "Web Developer":
            reasons.append("Good sense of structure and logic")
            next_steps.append("Contribute to open-source projects")
        elif cls == "AI Specialist":
            reasons.append("You have AI/ML strengths")
            next_steps.append("Explore model optimization techniques")
        elif cls == "Software Engineer":
            reasons.append("Your skills suit scalable backend or full-stack dev")
            next_steps.append("Build a CRUD web app using APIs")
        elif cls == "Business Analyst":
            reasons.append("Data-driven decision-making approach")
            next_steps.append("Build dashboards in PowerBI or Tableau")
        return {"reason": ". ".join(reasons), "next_step": ". ".join(next_steps)}

    if request.method == 'POST':
        skills = request.form.getlist('skills')
        interests = request.form['interests']
        prof = int(request.form['proficiency'])
        env = request.form['environment']
        personality = request.form['personality']
        gpa = float(request.form['gpa'])
        experience = request.form['experience']

        text = " ".join(skills) + " " + interests + " " + str(prof) + " " + env + " " + personality
        X = vectorizer.transform([text])

        internship_probs = smooth_probabilities(internship_model.predict_proba(X)[0], gpa, experience)
        career_probs = smooth_probabilities(career_model.predict_proba(X)[0], gpa, experience)

        internship_classes = internship_model.classes_
        career_classes = career_model.classes_

        top_internships = sorted(zip(internship_classes, internship_probs), key=lambda x: x[1], reverse=True)[:3]
        top_careers = sorted(zip(career_classes, career_probs), key=lambda x: x[1], reverse=True)[:3]

        result = f"""
        <h2 class='text-3xl font-semibold text-indigo-900 mb-6'>ðŸŽ¯ Your Personalized Recommendations</h2>
        <p class='text-gray-700 mb-5'>ðŸ“˜ <b>GPA:</b> {gpa} | ðŸ’¼ <b>Past Internship:</b> {experience}</p>
        <div class='grid md:grid-cols-2 gap-6'>
        """

        # Internships
        result += "<div><h3 class='text-2xl font-semibold text-blue-700 mb-3'>Top Internship Matches</h3>"
        for i, (cls, prob) in enumerate(top_internships, 1):
            msg = generate_intern_message(cls, skills, prof, env, personality)
            result += f"""
            <div class='bg-blue-50 border-l-4 border-blue-500 rounded-lg p-4 mb-4'>
                <div class='flex justify-between items-center'>
                    <span class='font-bold text-blue-800'>#{i} {cls}</span>
                    <span class='text-blue-700 font-semibold'>{prob*100:.1f}% match</span>
                </div>
                <p class='text-gray-700 mt-2'>{msg['reason']}</p>
                <p class='text-gray-600 mt-1'>{msg['next_step']}</p>
            </div>
            """
        result += "</div>"

        # Careers
        result += "<div><h3 class='text-2xl font-semibold text-green-700 mb-3'>Best Career Paths</h3>"
        for i, (cls, prob) in enumerate(top_careers, 1):
            msg = generate_career_message(cls, skills, prof, env, personality)
            result += f"""
            <div class='bg-green-50 border-l-4 border-green-500 rounded-lg p-4 mb-4'>
                <div class='flex justify-between items-center'>
                    <span class='font-bold text-green-800'>#{i} {cls}</span>
                    <span class='text-green-700 font-semibold'>{prob*100:.1f}% match</span>
                </div>
                <p class='text-gray-700 mt-2'>{msg['reason']}</p>
                <p class='text-gray-600 mt-1'>{msg['next_step']}</p>
            </div>
            """
        result += "</div></div>"

               # === Add Download Report Button ===
        result += """
        <div class='text-center mt-8'>
            <form action="/download-report" method="POST" target="_blank">
                <input type="hidden" name="gpa" value="{gpa}">
                <input type="hidden" name="experience" value="{experience}">
                <input type="hidden" name="skills" value="{skills}">
                <input type="hidden" name="interests" value="{interests}">
                <button type="submit"
                    class="bg-indigo-600 hover:bg-indigo-700 text-white font-semibold px-6 py-2 rounded-lg shadow-md transition">
                    â¬‡ï¸ Download Career Report (PDF)
                </button>
            </form>
        </div>
        """.format(gpa=gpa, experience=experience, skills=skills, interests=interests)

        return render_template_string(base_template, title="Career Guide", content=result)

    # ===== Form with GPA + Experience =====
    form_html = f"""
    <h2 class='text-3xl font-semibold text-indigo-900 mb-6'>ðŸ§­ AI-Powered Career Guidance</h2>
    <form method='post' class='space-y-5'>

      <div>
        <label class='block font-semibold mb-1'>Select Your Skills</label>
        <div class='grid md:grid-cols-3 gap-2'>
          {''.join(f"<label class='flex items-center space-x-2'><input type='checkbox' name='skills' value='{s}' class='accent-indigo-600'><span>{s}</span></label>" for s in skill_options)}
        </div>
      </div>

      <div>
        <label class='block font-semibold mb-1'>Your Area of Interest</label>
        <select name='interests' class='border rounded-lg w-full p-2'>
          {''.join(f"<option>{i}</option>" for i in interest_options)}
        </select>
      </div>

      <div>
        <label class='block font-semibold mb-1'>Rate Your Skill Proficiency</label>
        <input type='range' name='proficiency' min='1' max='5' step='1' value='3' class='w-full accent-indigo-600' id='profRange'>
        <div class='flex justify-between text-xs text-gray-500 mt-1'>
          <span>Beginner</span><span>Intermediate</span><span>Expert</span>
        </div>
        <p class='text-sm text-gray-600 mt-1'>Level: <span id='profValue'>3</span></p>
      </div>

      <div>
        <label class='block font-semibold mb-1'>GPA (on 10 scale)</label>
        <input type='number' step='0.1' min='0' max='10' name='gpa' value='8.0' class='border rounded-lg w-full p-2' required>
      </div>

      <div>
        <label class='block font-semibold mb-1'>Past Internship Experience</label>
        <select name='experience' class='border rounded-lg w-full p-2'>
          <option>Yes</option>
          <option>No</option>
        </select>
      </div>

      <div>
        <label class='block font-semibold mb-1'>Preferred Work Environment</label>
        <select name='environment' class='border rounded-lg w-full p-2'>
          {''.join(f"<option>{e}</option>" for e in env_options)}
        </select>
      </div>

      <div>
        <label class='block font-semibold mb-1'>Which describes you best?</label>
        <select name='personality' class='border rounded-lg w-full p-2'>
          {''.join(f"<option>{p}</option>" for p in personality_options)}
        </select>
      </div>

      <input type='submit' value='Get Recommendations' class='bg-indigo-600 text-white px-6 py-2 rounded-lg hover:bg-indigo-700 cursor-pointer'>
    </form>

    <script>
      const range = document.getElementById('profRange');
      const output = document.getElementById('profValue');
      range.oninput = function() {{ output.innerText = this.value; }}
    </script>
    """
    return render_template_string(base_template, title="Career Guide", content=form_html)





@app.route('/contact')
def contact():
    content = """
    <h2 class='text-3xl font-semibold text-indigo-900 mb-6'>ðŸ“ž Contact Us</h2>
    <p class='text-lg text-gray-700'>Email: <b>support@interncareerguide.com</b></p>
    <p class='text-lg text-gray-700'>Helpline: <b>+91-8714460273</b></p>
    """
    return render_template_string(base_template, title="Contact Us", content=content)

@app.route('/download-report', methods=['POST'])
def download_report():
    gpa = request.form['gpa']
    experience = request.form['experience']
    skills = request.form['skills']
    interests = request.form['interests']

    buffer = BytesIO()
    pdf = canvas.Canvas(buffer, pagesize=A4)
    pdf.setTitle("Career Guide Report")

    pdf.setFont("Helvetica-Bold", 18)
    pdf.drawString(200, 800, "Career Guidance Report")

    pdf.setFont("Helvetica", 12)
    pdf.drawString(50, 760, f"GPA: {gpa}")
    pdf.drawString(50, 740, f"Past Internship: {experience}")
    pdf.drawString(50, 720, f"Skills: {skills}")
    pdf.drawString(50, 700, f"Interest Area: {interests}")

    pdf.drawString(50, 660, "Thank you for using the AI Career Guide Portal!")
    pdf.save()

    pdf_data = buffer.getvalue()
    buffer.close()

    response = make_response(pdf_data)
    response.headers['Content-Type'] = 'application/pdf'
    response.headers['Content-Disposition'] = 'attachment; filename=Career_Report.pdf'
    return response


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(debug=os.environ.get("FLASK_DEBUG") == "1", host="0.0.0.0", port=port)




