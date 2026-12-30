from pathlib import Path
from uuid import UUID, uuid4

from django import forms
from django.core import signing
from django.core.exceptions import ValidationError

from .services.excel_prices import MAX_FILE_BYTES


class ExcelUploadForm(forms.Form):
    submission_token = forms.CharField(widget=forms.HiddenInput)
    file = forms.FileField(
        label='Excel workbook', max_length=255,
        help_text='A .xlsx file up to 5 MiB. Required headers: Product Code, Product Name, Price.',
        widget=forms.FileInput(attrs={'accept': '.xlsx'}),
    )

    def __init__(self, *args, user, **kwargs):
        super().__init__(*args, **kwargs)
        self.user = user
        if not self.is_bound:
            self.initial['submission_token'] = signing.dumps(
                {'user': user.pk, 'request_id': str(uuid4())}, salt='excel-prices',
            )

    def clean_submission_token(self):
        try:
            payload = signing.loads(self.cleaned_data['submission_token'], salt='excel-prices', max_age=3600)
            if payload['user'] != self.user.pk:
                raise ValueError
            return UUID(payload['request_id'])
        except (signing.BadSignature, KeyError, ValueError, TypeError):
            raise ValidationError('Upload session expired or is invalid. Open a new upload page.')

    def clean_file(self):
        upload = self.cleaned_data['file']
        if Path(upload.name).suffix.lower() != '.xlsx':
            raise ValidationError('Only .xlsx files are supported.')
        if upload.size > MAX_FILE_BYTES:
            raise ValidationError('File exceeds the 5 MiB upload limit.')
        return upload
