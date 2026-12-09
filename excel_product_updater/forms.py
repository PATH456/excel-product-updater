from django import forms
from django.core.validators import FileExtensionValidator


class ExcelUploadForm(forms.Form):
    excel_file = forms.FileField(
        label="Tệp Excel",
        help_text="Chọn một tệp .xlsx có các cột Mã hàng, Tên hàng và Giá bán.",
        widget=forms.FileInput(attrs={"accept": ".xlsx"}),
        validators=[FileExtensionValidator(
            allowed_extensions=["xlsx"],
            message="Chỉ chấp nhận tệp Excel có đuôi .xlsx.",
        )],
        error_messages={
            "required": "Vui lòng chọn tệp Excel để tải lên.",
            "empty": "Tệp đã chọn không có nội dung. Vui lòng chọn tệp khác.",
            "invalid": "Không thể nhận tệp. Vui lòng chọn lại tệp Excel.",
        },
    )
