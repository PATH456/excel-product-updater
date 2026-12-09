from django.contrib import admin
from django.shortcuts import render
from django.urls import path
from django.utils import translation
from django.views.decorators.http import require_http_methods

from .forms import ExcelUploadForm
from .models import PriceUpdate


@admin.register(PriceUpdate)
class PriceUpdateAdmin(admin.ModelAdmin):
    def has_module_permission(self, request):
        # Everyone admitted by Django Admin can see this tool.
        return True

    def get_model_perms(self, request):
        # This entry opens a page; it has no records to add, edit, or delete.
        return {"view": True}

    def get_urls(self):
        # Keep Django's changelist URL name so the dashboard and sidebar link here.
        # No object editing or deletion routes are exposed for this navigation model.
        return [
            path(
                "",
                self.admin_site.admin_view(
                    require_http_methods(["GET", "HEAD", "POST"])(self.index)
                ),
                name="excel_product_updater_priceupdate_changelist",
            ),
        ]

    def index(self, request):
        request.current_app = self.admin_site.name
        with translation.override("vi"):
            form = ExcelUploadForm(
                request.POST if request.method == "POST" else None,
                request.FILES if request.method == "POST" else None,
            )
            uploaded_name = None
            if request.method == "POST" and form.is_valid():
                uploaded_name = form.cleaned_data["excel_file"].name
            context = {
                **self.admin_site.each_context(request),
                "title": "Cập nhật giá từ file Excel",
                "opts": self.model._meta,
                "form": form,
                "uploaded_name": uploaded_name,
            }
            return render(
                request, "excel_product_updater/admin/index.html", context
            )
