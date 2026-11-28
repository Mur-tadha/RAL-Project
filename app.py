from flask import Flask, request, jsonify, render_template
from werkzeug.utils import secure_filename
import os
import try6

app = Flask(__name__)

UPLOAD_FOLDER = "uploads"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER

@app.route("/")
def home():
    return render_template("index.html")

@app.post("/api/score")
def api_score():
    try:
        if "pdf" not in request.files:
            return jsonify(error="No PDF uploaded"), 400

        pdf_file = request.files["pdf"]
        if not pdf_file.filename.strip():
            return jsonify(error="No PDF selected"), 400

        filename = secure_filename(pdf_file.filename)
        save_path = os.path.join(app.config["UPLOAD_FOLDER"], filename)
        pdf_file.save(save_path)

        if hasattr(try6, "set_uploaded_filename"):
            try6.set_uploaded_filename(filename)
        else:
            setattr(try6, "uploaded_filename", filename)

        open_time_trips = int(request.form["open_time_trips"])
        grab_trips      = int(request.form["grab_trips"])
        AM_PM_ER        = request.form["AM_PM_ER"].upper()
        block_length    = int(request.form["block_length"])
        seniority       = int(request.form["seniority"])
        fa_sen          = int(request.form["fa_sen"])

        if AM_PM_ER not in ("AM", "PM", "ER"):
            return jsonify(error="AM_PM_ER must be AM, PM, or ER"), 400

        if hasattr(try6, "set_user_input"):
            try6.set_user_input(open_time_trips, grab_trips, AM_PM_ER, block_length, seniority, fa_sen)
        else:
            if not hasattr(try6, "u") or not isinstance(getattr(try6, "u", None), try6.UserInput):
                try6.u = try6.UserInput()
            try6.u.user_input(open_time_trips, grab_trips, AM_PM_ER, block_length, seniority, fa_sen)

        score_val = None
        if hasattr(try6, "run_all"):
            score_val = try6.run_all()

        payload = {
            "message": f"✅ File '{filename}' processed successfully!",
            "trip_type": AM_PM_ER
        }

        if score_val is not None:
            payload["score"] = score_val

        return jsonify(payload)

    except Exception as e:
        return jsonify(error=f"Something went wrong: {e}"), 500

if __name__ == "__main__":
    app.run(debug=True)