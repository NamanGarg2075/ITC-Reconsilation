from flask import Flask, render_template, request, redirect, url_for, flash , session
from reconcilation.asp2b import asp2b
from reconcilation.asp2a import asp2a
from  AvsB.main import main
from  salary.main import prog
import secrets


app = Flask(__name__)
app.secret_key = secrets.token_hex(24)  # Required for flash messages

# Password for the protected page
PROTECTED_PAGE_PASSWORD = '0000'

@app.route("/")
def Home():
    return render_template("index.html" ,color='sky' ,navbar_title='ITC Reconciliation' , hero_desc='Upload government records and user data for ITC reconciliation. Match and validate records with ease and accuracy.', feature1_heading='Secure Uploads', feature1_desc='Your data is encrypted and securely processed with utmost privacy.',feature2_heading='Fast Processing', feature2_desc='Get your results in seconds with our optimized backend operations.',feature3_heading='Flexible Options', feature3_desc='Choose the processing option that best suits your needs.')

@app.route("/2av2b")
def avb():
    return render_template("2av2b.html" ,color='yellow' ,navbar_title='2A vs 2B' , hero_desc='Quickly analyze, upload, and compare your 2A and 2B GST files with precision. Streamline compliance and make informed decisions with ease.', feature1_heading='Secure Uploads', feature1_desc='Your data is encrypted and securely processed with utmost privacy.',feature2_heading='Fast Processing', feature2_desc='Get your results in seconds with our optimized backend operations.',feature3_heading='Flexible Options', feature3_desc='Choose the processing option that best suits your needs.')

@app.route('/salary', methods=['GET', 'POST'])
def salary():
    # Check if the user is already authenticated
    if session.get('authenticated'):
        return render_template("salary.html" ,color='purple' ,navbar_title='Salary' , hero_desc='Access and manage detailed salary breakdowns effortlessly. Secure, accurate, and tailored for your needs.', feature1_heading='Secure Uploads', feature1_desc='Your data is encrypted and securely processed with utmost privacy.',feature2_heading='Fast Processing', feature2_desc='Get your results in seconds with our optimized backend operations.',feature3_heading='Accurate Results', feature3_desc='Achieve flawless results instantly, with zero wait time.')

    if request.method == 'POST':
        password = request.form.get('password')
        if password == PROTECTED_PAGE_PASSWORD:
            session['authenticated'] = True  # Save authentication in session
            return redirect(url_for('salary'))  # Redirect to the salary page
        else:
            return render_template('components/forms/password_prompt.html', error="Incorrect password!")

    return render_template('components/forms/password_prompt.html')
    

@app.route("/process", methods=["POST"])
def process():
    try:
        action = request.form.get("option")  # Use .get() to avoid KeyError if 'option' is missing

        if action == "2B":
            return asp2b(app)
        elif action == "2A":
            return asp2a(app)
        else:
            flash("Invalid action selected. Please choose either 2A or 2B.", "error")
            return redirect(url_for("Home"))
    except Exception as e:
        flash(f"An error occurred: {str(e)}", "error")
        return redirect(url_for("Home"))
    
@app.route("/2av2b", methods=["POST"])
def avsb():
    try:
       return main(app)
    except Exception as e:
        flash(f"An error occurred: {str(e)}", "error")
        return redirect(url_for("avb"))
    
@app.route("/salaryProcess", methods=["POST"])
def salaryProcess():
    try:
       return prog(app)
    except Exception as e:
        flash(f"An error occurred: {str(e)}", "error")
        return redirect(url_for("salary"))
    
@app.route('/logout')
def logout():
    session.clear()  # Clear the session
    return redirect(url_for('Home'))  # Redirect to the password-protected page
    
if __name__ == "__main__":
    app.run(debug=True)