import os
import json
import tempfile
from datetime import datetime
from collections import OrderedDict

from flask import Flask, request, redirect, url_for, Response
# from werkzeug.utils import secure_filename
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy.dialects.postgresql import JSON
from docx import Document
from docx.text.paragraph import Paragraph
from docx.table import Table
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P

#i used this to handle the EMF img into PNG
from PIL import Image as PILImage
PIL_AVAILABLE = True


app = Flask(__name__)

# PostgreSQL configuration
app.config['SQLALCHEMY_DATABASE_URI'] = 'postgresql://postgres:1111@localhost:5432/questions_db'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False

db = SQLAlchemy(app)

#storing PATH img and word file 
UPLOAD_FOLDER = 'uploads'
IMAGE_FOLDER = 'static/extracted_images'

app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['IMAGE_FOLDER'] = IMAGE_FOLDER
 
#model question table
class Question(db.Model):
    __tablename__ = 'questions'

    id = db.Column(db.Integer, primary_key=True)
    question = db.Column(db.Text, nullable=False)
    options = db.Column(JSON, nullable=False)
    correct_answer = db.Column(db.String(10), nullable=False)
    explanation = db.Column(db.Text)
    type = db.Column(db.String(50))
    board = db.Column(db.String(50))
    subject = db.Column(db.String(100))
    module = db.Column(db.String(200))
    chapter = db.Column(db.String(200))
    topic = db.Column(db.String(200))
    primary_concept = db.Column(db.String(200))
    secondary_concept = db.Column(db.String(200))
    marks = db.Column(db.Integer)
    negative_marks = db.Column(db.Integer)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    def to_dict(self):
        return {
            'id': self.id,
            'question': self.question,
            'options': self.options,
            'correct_answer': self.correct_answer,
            'explanation': self.explanation,
            'type': self.type,
            'board': self.board,
            'subject': self.subject,
            'module': self.module,
            'chapter': self.chapter,
            'topic': self.topic,
            'primary_concept': self.primary_concept,
            'secondary_concept': self.secondary_concept,
            'marks': self.marks,
            'negative_marks': self.negative_marks,
            'created_at': self.created_at.isoformat(),
            'updated_at': self.updated_at.isoformat()
        }

#added layer to filter only .docx!
ALLOWED_EXTENSIONS = {'docx'}


def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

#PILOW package for emf to png
def convert_emf_to_png(emf_blob, output_path):
    if PIL_AVAILABLE:
        tmp = tempfile.NamedTemporaryFile(suffix='.emf', delete=False)
        tmp.write(emf_blob)
        tmp.close()
        try:
            with PILImage.open(tmp.name) as img:
                img.convert('RGB').save(output_path, 'PNG')
            return True
        except:
            pass
        finally:
            os.unlink(tmp.name)
    return False

#to seprate 
def extract_blocks(docx_path):#1
    doc = Document(docx_path)
    counter = 1
    blocks = []

    def save_run_images(run):
        nonlocal counter
        parts = []
        pics = run.element.xpath('.//pic:pic')
        if pics:
            for pic in pics:
                blip = pic.xpath('.//a:blip')[0] 
                rid = blip.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
                img_part = doc.part.related_parts[rid]
                ctype = img_part.content_type
                ext = 'png' if 'emf' in ctype else ctype.split('/')[-1]
                filename = f'image{counter}.{ext}'
                path = os.path.join(app.root_path, IMAGE_FOLDER, filename)
                if 'emf' in ctype:
                    convert_emf_to_png(img_part.blob, path)
                else:
                    with open(path, 'wb') as f:
                        f.write(img_part.blob)
                parts.append(f'[IMAGE_URL:{url_for("static", filename="extracted_images/"+filename)}]')
                counter += 1
        else:
            parts.append(run.text)
        return ''.join(parts)

    for child in doc._body._element.iterchildren():
        #for para
        if isinstance(child, CT_P):
            text = ''.join(save_run_images(run) for run in Paragraph(child, doc).runs).strip()
            if text:
                blocks.append(text)
        #for table
        elif isinstance(child, CT_Tbl):
            rows = []
            for row in Table(child, doc).rows:
                cells = []
                for cell in row.cells:
                    txt = ' '.join(
                        ''.join(save_run_images(run) for run in para.runs).strip()
                        for para in cell.paragraphs
                    )
                    cells.append(txt)
                rows.append('\t'.join(cells))
            blocks.append('\n'.join(rows))

    return blocks


def parse_questions(blocks):
    questions = []
    current = OrderedDict()
    opts = []
    key_order = [
        'question','options','correct_answer','explanation','type','board',
        'subject','module','chapter','topic','primary_concept','secondary_concept','marks','negative_marks'
    ]
    cap = None

    for b in blocks:
        s = b.strip()
        if not s:
            continue
        if s.startswith('(%Question%)'):
            if current:
                current['options'] = opts
                ordered = OrderedDict((k, current[k]) for k in key_order if k in current)
                questions.append(ordered)
                current, opts = OrderedDict(), []
            current['question'] = s.replace('(%Question%)','',1).strip(); cap='question'
        elif s.startswith('(%Option%)'):
            opts.append(s.replace('(%Option%)','',1).strip()); cap='option'
        elif s.startswith('(%Correct Answer%)'):
            current['correct_answer'] = s.replace('(%Correct Answer%)','',1).strip(); cap='correct_answer'
        elif s.startswith('(%Explanation%)'):
            current['explanation'] = s.replace('(%Explanation%)','',1).strip(); cap='explanation'
        else:
            # catch other tags
            for tag,key in [
                ('(%Type%)','type'),('(%Board%)','board'),('(%Subject%)','subject'),
                ('(%Module%)','module'),('(%Chapter%)','chapter'),('(%Topic%)','topic'),
                ('(%Primary Concept%)','primary_concept'),('(%Secondary Concept%)','secondary_concept'),
                ('(%Marks%)','marks'),('(%Negative Marks%)','negative_marks')
            ]:
                if s.startswith(tag):
                    val=s.replace(tag,'',1).strip()
                    current[key]=int(val) if key in ['marks','negative_marks'] and val.isdigit() else val
                    cap=key
                    break
            else:
                # continuation lines
                if cap=='explanation': current['explanation']+= '\n'+s
                elif cap=='question': current['question']+= '\n'+s
                elif cap=='option' and opts: opts[-1]+= '\n'+s

    if current:
        current['options']=opts
        ordered=OrderedDict((k,current[k]) for k in key_order if k in current)
        questions.append(ordered)

    return questions


def save_to_db(qs):
    db.create_all()
    saved=0
    for q in qs:
        obj=Question(**q)
        db.session.add(obj); saved+=1
    db.session.commit()
    return saved


@app.route('/', methods=['GET','POST'])
def upload():
    if request.method=='POST':
        f=request.files.get('wordfile')
        if f and allowed_file(f.filename):
            fp=os.path.join(UPLOAD_FOLDER, f.filename)
            f.save(fp)
            blocks=extract_blocks(fp)#1
            qs=parse_questions(blocks)
            count=save_to_db(qs)
            return Response(json.dumps({'saved':count,'questions':qs},indent=2),mimetype='application/json')
        return 'Upload a .docx file',400
    return '''
    <!doctype html><title>Upload</title>
    <h2>Upload .docx File</h2>
    <form method=post enctype=multipart/form-data>
      <input type=file name=wordfile accept=".docx">
      <input type=submit value=Upload>
    </form>'''

@app.route('/questions')
def list_questions():
    qs=Question.query.all()
    return Response(json.dumps([q.to_dict() for q in qs],indent=2),mimetype='application/json')


if __name__=='__main__':
    app.run(debug=True)
