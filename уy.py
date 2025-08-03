from flask import Flask, render_template, request, send_file  # Изменено send_file
from datetime import datetime
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
import io
from werkzeug.utils import secure_filename
from urllib.parse import quote

app = Flask(__name__)

# Список женских окончаний фамилий
FEMALE_SURNAME_ENDINGS = ('ова', 'ева', 'ина', 'ая', 'яя', 'цкая', 'ская', 'кая')

def create_contract_doc(data):
    doc = Document()
    
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Times New Roman'
    font.size = Pt(12)
    
    title = doc.add_paragraph('ДОГОВОР', style='Heading 1')
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    doc.add_paragraph(f"№ {data['contract_number']}")
    today = datetime.now()
    doc.add_paragraph(f"г. {data['city']} «{today.day}» {today.strftime('%B').lower()} {today.year} г.")
    doc.add_paragraph()
    
    # Улучшенное определение пола по фамилии
    client_lastname = data['client_name'].split()[0]
    executor_lastname = data['executor_name'].split()[0]
    
    client_suffix = "ая" if client_lastname.endswith(FEMALE_SURNAME_ENDINGS) else "ый"
    executor_suffix = "ая" if executor_lastname.endswith(FEMALE_SURNAME_ENDINGS) else "ый"
    
    doc.add_paragraph(f"{data['client_name']}, именуем{client_suffix} в дальнейшем «Заказчик», с одной стороны,")
    doc.add_paragraph(f"и {data['executor_name']}, именуем{executor_suffix} в дальнейшем «Исполнитель», с другой стороны,")
    doc.add_paragraph("заключили настоящий договор о нижеследующем:")
    doc.add_paragraph()
    
    doc.add_paragraph("1. ПРЕДМЕТ ДОГОВОРА", style='Heading 2')
    doc.add_paragraph(f"1.1. Исполнитель обязуется оказать услуги: «{data['service_description']}»,")
    doc.add_paragraph("а Заказчик обязуется оплатить указанные услуги.")
    doc.add_paragraph()
    
    doc.add_paragraph("2. СТОИМОСТЬ УСЛУГ", style='Heading 2')
    doc.add_paragraph(f"2.1. Стоимость услуг составляет {data['price']} ({data['price_words']}) тенге.")
    doc.add_paragraph()
    
    doc.add_paragraph("3. СРОКИ ИСПОЛНЕНИЯ", style='Heading 2')
    doc.add_paragraph(f"3.1. Услуги должны быть оказаны до «{data['deadline']}» г.")
    doc.add_paragraph()
    
    doc.add_paragraph("4. ПОДПИСИ СТОРОН", style='Heading 2')
    doc.add_paragraph(f"Заказчик: __________________ / {data['client_name']} /")
    doc.add_paragraph(f"Исполнитель: __________________ / {data['executor_name']} /")
    
    return doc

@app.route('/', methods=['GET', 'POST'])
def index():
    if request.method == 'POST':
        try:
            required_fields = ['contract_number', 'city', 'client_name', 
                             'executor_name', 'service_description',
                             'price', 'price_words', 'deadline']
            
            for field in required_fields:
                if field not in request.form or not request.form[field].strip():
                    return f"Ошибка: поле '{field}' не заполнено!", 400

            doc = create_contract_doc(request.form)
            
            file_stream = io.BytesIO()
            doc.save(file_stream)
            file_stream.seek(0)
            
            # Безопасное формирование имени файла
            filename = f"Договор_{request.form['contract_number']}.docx"
            safe_filename = secure_filename(filename)
            encoded_filename = quote(safe_filename)
            
            # Используем send_file с правильными параметрами
            return send_file(
                file_stream,
                as_attachment=True,
                download_name=safe_filename,
                mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
            )
            
        except Exception as e:
            return f"Ошибка при создании документа: {str(e)}", 500

    return render_template('index.html')

if __name__ == '__main__':
    app.run(debug=True, port=5001)