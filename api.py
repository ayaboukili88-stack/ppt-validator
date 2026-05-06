from flask import Flask, request, jsonify
from pptx import Presentation

app = Flask(__name__)

def validate_ppt(file):
    prs = Presentation(file)
    errors = []

    for i, slide in enumerate(prs.slides):
        for shape in slide.shapes:
            if shape.has_text_frame:
                text = shape.text.strip()

                if text == "":
                    errors.append(f"Slide {i+1}: Empty field")

                if "..." in text or "........" in text:
                    errors.append(f"Slide {i+1}: Placeholder not filled")

    return errors

@app.route('/validate', methods=['POST'])
def validate():
    file = request.files['file']
    errors = validate_ppt(file)

    return jsonify({
        "status": "ok",
        "errors": errors
    })

if __name__ == "__main__":
    app.run()
