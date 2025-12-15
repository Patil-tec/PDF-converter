from django import forms

class DocumentForm(forms.Form):
    document = forms.FileField(label='Select document')
    output_format = forms.ChoiceField(choices=[
        ('pdf', 'PDF'),
        ('docx', 'DOCX'),
        ('doc', 'DOC'),
        ('xlsx', 'XLSX'),
        ('pptx', 'PPTX'),
        ('txt', 'TXT'),
        ('rtf', 'RTF'),
        ('odt', 'ODT'),
        ('csv', 'CSV'),
    ], label='Output format')
    compress = forms.BooleanField(required=False, label='Compress output (reduces file size for PDFs)')