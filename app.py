from flask import Flask, render_template, request, send_file, after_this_request
from pptx import Presentation
import os
import tempfile

app = Flask(__name__)

def extract_text_no_spaces_from_many(pptx_paths):
    all_text = ""

    for path in pptx_paths:
        prs = Presentation(path)

        for slide in prs.slides:
            for shape in slide.shapes:
                if hasattr(shape, "text"):
                    all_text += shape.text

    # remove ALL whitespace
    all_text = "".join(all_text.split())

    # create output path in system temp directory
    out_path = os.path.join(tempfile.gettempdir(), "output.txt")

    with open(out_path, "w", encoding="utf-8") as f:
        f.write(all_text)

    return out_path


@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        uploaded_files = request.files.getlist("files")

        pptx_paths = []

        for i, file in enumerate(uploaded_files):
            # save into system temp directory
            temp_path = os.path.join(tempfile.gettempdir(), f"upload_{i}.pptx")
            file.save(temp_path)
            pptx_paths.append(temp_path)

        out_path = extract_text_no_spaces_from_many(pptx_paths)

        @after_this_request
        def cleanup(response):
            # delete uploaded pptx files
            for p in pptx_paths:
                if os.path.exists(p):
                    os.remove(p)

            # delete output file AFTER response is sent
            if os.path.exists(out_path):
                try:
                    os.remove(out_path)
                except:
                    pass

            return response

        return send_file(out_path, as_attachment=True)

    return render_template("index.html")


if __name__ == "__main__":
    app.run(debug=True)
