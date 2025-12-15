from django.shortcuts import render, redirect
from django.http import HttpResponse
from django.core.files.storage import default_storage
from django.core.files.base import ContentFile
from django.contrib import messages
import os
import tempfile
from .forms import DocumentForm
from pdf2docx import Converter as PDF2DOCXConverter
from docx2pdf import convert as docx2pdf_convert
from PyPDF2 import PdfReader
from docx import Document as DocxDocument
from reportlab.pdfgen import canvas
import win32com.client as win32
from openpyxl import load_workbook
from pptx import Presentation
from odf import text as odf_text
from odf.opendocument import load as odf_load
from odf import teletype
from pypdf import PdfWriter, PdfReader as PypdfReader
from PIL import Image
from pdf2image import convert_from_path
import zipfile

def home(request):
    return render(request, 'converter/home.html')

def image_convert(request):
    if request.method == 'POST':
        form = DocumentForm(request.POST, request.FILES)
        if form.is_valid():
            uploaded_file = request.FILES['document']
            output_format = form.cleaned_data['output_format']
            compress = form.cleaned_data.get('compress', False)
            
            # Save uploaded file temporarily
            temp_input = tempfile.NamedTemporaryFile(delete=False, suffix=os.path.splitext(uploaded_file.name)[1])
            for chunk in uploaded_file.chunks():
                temp_input.write(chunk)
            temp_input.close()
            
            input_path = temp_input.name
            input_ext = os.path.splitext(uploaded_file.name)[1].lower()
            
            # Determine output path
            if output_format == 'pdf':
                temp_output = tempfile.NamedTemporaryFile(delete=False, suffix='.pdf')
            else:
                # For images, create a zip file
                temp_output = tempfile.NamedTemporaryFile(delete=False, suffix='.zip')
            output_path = temp_output.name
            temp_output.close()
            
            try:
                if input_ext in ['.jpg', '.jpeg', '.png', '.bmp', '.tiff', '.gif']:
                    if output_format == 'pdf':
                        # Convert images to PDF
                        images = [Image.open(input_path)]
                        images[0].save(output_path, save_all=True, append_images=images[1:], format='PDF')
                    else:
                        raise ValueError(f"Conversion from {input_ext.upper()} to {output_format.upper()} is not supported")
                elif input_ext == '.pdf':
                    if output_format in ['jpg', 'png']:
                        # Convert PDF to images
                        images = convert_from_path(input_path)
                        if len(images) == 1:
                            # Single page, save as single image
                            output_path = output_path.replace('.zip', f'.{output_format}')
                            images[0].save(output_path, output_format.upper())
                        else:
                            # Multiple pages, create zip
                            with zipfile.ZipFile(output_path, 'w') as zipf:
                                for i, image in enumerate(images):
                                    img_path = f'page_{i+1}.{output_format}'
                                    temp_img = tempfile.NamedTemporaryFile(delete=False, suffix=f'.{output_format}')
                                    image.save(temp_img.name, output_format.upper())
                                    zipf.write(temp_img.name, img_path)
                                    os.unlink(temp_img.name)
                    else:
                        raise ValueError(f"Conversion from PDF to {output_format.upper()} is not supported")
                else:
                    raise ValueError(f"Unsupported input format: {input_ext}")
                
                # Read the output file and return as response
                with open(output_path, 'rb') as f:
                    if output_format == 'pdf':
                        response = HttpResponse(f.read(), content_type='application/pdf')
                        response['Content-Disposition'] = f'attachment; filename="converted.pdf"'
                    else:
                        if len(images) == 1:
                            response = HttpResponse(f.read(), content_type=f'image/{output_format}')
                            response['Content-Disposition'] = f'attachment; filename="converted.{output_format}"'
                        else:
                            response = HttpResponse(f.read(), content_type='application/zip')
                            response['Content-Disposition'] = f'attachment; filename="converted_images.zip"'
                    return response
            
            except ValueError as e:
                messages.error(request, str(e))
                return redirect('image_convert')
            except Exception as e:
                messages.error(request, f"An error occurred during conversion: {str(e)}")
                return redirect('image_convert')
            
            finally:
                # Clean up temp files
                os.unlink(input_path)
                if os.path.exists(output_path):
                    os.unlink(output_path)
    
    else:
        form = DocumentForm()
    
    return render(request, 'converter/image_convert.html', {'form': form})

def convert_document(request):
    if request.method == 'POST':
        form = DocumentForm(request.POST, request.FILES)
        if form.is_valid():
            uploaded_file = request.FILES['document']
            output_format = form.cleaned_data['output_format']
            compress = form.cleaned_data.get('compress', False)
            
            # Save uploaded file temporarily
            temp_input = tempfile.NamedTemporaryFile(delete=False, suffix=os.path.splitext(uploaded_file.name)[1])
            for chunk in uploaded_file.chunks():
                temp_input.write(chunk)
            temp_input.close()
            
            input_path = temp_input.name
            input_ext = os.path.splitext(uploaded_file.name)[1].lower()
            
            # Determine output path
            temp_output = tempfile.NamedTemporaryFile(delete=False, suffix=f'.{output_format}')
            output_path = temp_output.name
            temp_output.close()
            
            try:
                if input_ext == '.' + output_format:
                    # Same format, just copy
                    with open(input_path, 'rb') as f:
                        with open(output_path, 'wb') as out:
                            out.write(f.read())
                elif input_ext == '.pdf':
                    if output_format == 'docx':
                        cv = PDF2DOCXConverter(input_path)
                        cv.convert(output_path, start=0, end=None)
                        cv.close()
                    elif output_format == 'txt':
                        reader = PdfReader(input_path)
                        text = ''
                        for page in reader.pages:
                            text += page.extract_text() + '\n'
                        with open(output_path, 'w') as f:
                            f.write(text)
                    else:
                        raise ValueError("Unsupported conversion")
                elif input_ext == '.docx':
                    if output_format == 'pdf':
                        docx2pdf_convert(input_path, output_path)
                    elif output_format == 'txt':
                        doc = DocxDocument(input_path)
                        text = ''
                        for para in doc.paragraphs:
                            text += para.text + '\n'
                        with open(output_path, 'w') as f:
                            f.write(text)
                    else:
                        raise ValueError("Unsupported conversion")
                elif input_ext == '.doc':
                    if output_format == 'pdf':
                        word = win32.Dispatch('Word.Application')
                        word.Visible = False
                        doc = word.Documents.Open(input_path)
                        doc.SaveAs(output_path, FileFormat=17)  # 17 is PDF
                        doc.Close()
                        word.Quit()
                    elif output_format == 'txt':
                        word = win32.Dispatch('Word.Application')
                        word.Visible = False
                        doc = word.Documents.Open(input_path)
                        text = doc.Content.Text
                        with open(output_path, 'w', encoding='utf-8') as f:
                            f.write(text)
                        doc.Close()
                        word.Quit()
                    else:
                        raise ValueError("Unsupported conversion")
                elif input_ext == '.xlsx':
                    if output_format == 'pdf':
                        excel = win32.Dispatch('Excel.Application')
                        excel.Visible = False
                        wb = excel.Workbooks.Open(input_path)
                        wb.ExportAsFixedFormat(0, output_path)  # 0 is PDF
                        wb.Close()
                        excel.Quit()
                    elif output_format == 'txt':
                        wb = load_workbook(input_path)
                        ws = wb.active
                        text = ''
                        for row in ws.iter_rows(values_only=True):
                            text += '\t'.join(str(cell) if cell is not None else '' for cell in row) + '\n'
                        with open(output_path, 'w', encoding='utf-8') as f:
                            f.write(text)
                    else:
                        raise ValueError("Unsupported conversion")
                elif input_ext == '.txt':
                    if output_format == 'pdf':
                        c = canvas.Canvas(output_path)
                        with open(input_path, 'r', encoding='utf-8') as f:
                            text = f.read()
                        # Simple text to PDF
                        lines = text.split('\n')
                        y = 750
                        for line in lines:
                            c.drawString(100, y, line)
                            y -= 15
                            if y < 50:
                                c.showPage()
                                y = 750
                        c.save()
                    elif output_format == 'docx':
                        doc = DocxDocument()
                        with open(input_path, 'r', encoding='utf-8') as f:
                            text = f.read()
                        doc.add_paragraph(text)
                        doc.save(output_path)
                    else:
                        raise ValueError("Unsupported conversion")
                elif input_ext == '.pptx':
                    if output_format == 'pdf':
                        powerpoint = win32.Dispatch('PowerPoint.Application')
                        powerpoint.Visible = False
                        presentation = powerpoint.Presentations.Open(input_path)
                        presentation.ExportAsFixedFormat(output_path, 2, 1)  # 2 is PDF, 1 is all slides
                        presentation.Close()
                        powerpoint.Quit()
                    elif output_format == 'txt':
                        prs = Presentation(input_path)
                        text = ''
                        for slide in prs.slides:
                            for shape in slide.shapes:
                                if hasattr(shape, "text"):
                                    text += shape.text + '\n'
                        with open(output_path, 'w', encoding='utf-8') as f:
                            f.write(text)
                    else:
                        raise ValueError("Unsupported conversion")
                elif input_ext == '.rtf':
                    if output_format == 'pdf':
                        word = win32.Dispatch('Word.Application')
                        word.Visible = False
                        doc = word.Documents.Open(input_path)
                        doc.SaveAs(output_path, FileFormat=17)  # 17 is PDF
                        doc.Close()
                        word.Quit()
                    elif output_format == 'txt':
                        word = win32.Dispatch('Word.Application')
                        word.Visible = False
                        doc = word.Documents.Open(input_path)
                        text = doc.Content.Text
                        with open(output_path, 'w', encoding='utf-8') as f:
                            f.write(text)
                        doc.Close()
                        word.Quit()
                    else:
                        raise ValueError("Unsupported conversion")
                elif input_ext == '.odt':
                    if output_format == 'pdf':
                        # For ODT to PDF, this is complex. For now, raise error or try to convert to DOCX first
                        raise ValueError("ODT to PDF not implemented")
                    elif output_format == 'txt':
                        doc = odf_load(input_path)
                        texts = doc.getElementsByType(odf_text.P)
                        text = ''
                        for p in texts:
                            text += teletype.extractText(p) + '\n'
                        with open(output_path, 'w', encoding='utf-8') as f:
                            f.write(text)
                    else:
                        raise ValueError("Unsupported conversion")
                elif input_ext == '.csv':
                    if output_format == 'pdf':
                        # Simple CSV to PDF
                        import csv
                        c = canvas.Canvas(output_path)
                        with open(input_path, 'r', encoding='utf-8') as f:
                            reader = csv.reader(f)
                            y = 750
                            for row in reader:
                                line = ', '.join(row)
                                c.drawString(100, y, line)
                                y -= 15
                                if y < 50:
                                    c.showPage()
                                    y = 750
                        c.save()
                    elif output_format == 'txt':
                        # CSV is already text
                        with open(input_path, 'r', encoding='utf-8') as f:
                            text = f.read()
                        with open(output_path, 'w', encoding='utf-8') as f:
                            f.write(text)
                    else:
                        raise ValueError("Unsupported conversion")
                else:
                    raise ValueError("Unsupported input format")
                
                # Compress PDF if requested
                if output_format == 'pdf' and compress:
                    compressed_path = output_path + '_compressed'
                    reader = PypdfReader(output_path)
                    writer = PdfWriter()
                    for page in reader.pages:
                        writer.add_page(page)
                    # Compress by reducing image quality and removing unused objects
                    writer.compress = True
                    with open(compressed_path, 'wb') as f:
                        writer.write(f)
                    os.replace(compressed_path, output_path)
                
                # Read the output file and return as response
                with open(output_path, 'rb') as f:
                    response = HttpResponse(f.read(), content_type='application/octet-stream')
                    response['Content-Disposition'] = f'attachment; filename="converted.{output_format}"'
                    return response
            
            except ValueError as e:
                messages.error(request, str(e))
                return redirect('convert')
            except Exception as e:
                messages.error(request, f"An error occurred during conversion: {str(e)}")
                return redirect('convert')
            
            finally:
                # Clean up temp files
                os.unlink(input_path)
                if os.path.exists(output_path):
                    os.unlink(output_path)
    
    else:
        form = DocumentForm()
    
    return render(request, 'converter/convert.html', {'form': form})
