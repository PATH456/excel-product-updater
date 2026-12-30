from django.contrib import admin
from django.core.exceptions import PermissionDenied
from django.core.paginator import Paginator
from django.http import HttpResponseRedirect
from django.shortcuts import get_object_or_404
from django.template.response import TemplateResponse
from django.urls import path, reverse
from django.utils.decorators import method_decorator
from django.views.decorators.http import require_http_methods

from .forms import ExcelUploadForm
from .models import PriceImport, PriceImportHistory, Product, UploadPrices
from .services.excel_prices import import_prices, recover_interrupted_imports

admin.site.site_header = 'Excel product price updater'
admin.site.site_title = 'Product price administration'


@admin.register(Product)
class ProductAdmin(admin.ModelAdmin):
    list_display = ['code', 'name', 'price', 'updated_at']
    search_fields = ['code', 'name']
    readonly_fields = ['created_at', 'updated_at']
    exclude = ['normalized_code']

    def get_urls(self):
        return [
            path('upload-prices/', self.admin_site.admin_view(self.upload_prices), name='price_upload'),
            path('price-history/', self.admin_site.admin_view(self.price_history), name='price_history'),
            path('price-history/<uuid:run_id>/', self.admin_site.admin_view(self.price_results), name='price_results'),
        ] + super().get_urls()

    def require_import_permission(self, request):
        if not self.has_change_permission(request):
            raise PermissionDenied

    def context(self, request, **kwargs):
        return {**self.admin_site.each_context(request), 'opts': self.model._meta, **kwargs}

    @method_decorator(require_http_methods(['GET', 'HEAD', 'POST']))
    def upload_prices(self, request):
        self.require_import_permission(request)
        form = ExcelUploadForm(request.POST or None, request.FILES or None, user=request.user)
        if request.method == 'POST' and form.is_valid():
            run = import_prices(form.cleaned_data['file'], request.user, form.cleaned_data['submission_token'])
            return HttpResponseRedirect(reverse('admin:price_results', args=[run.pk]))
        return TemplateResponse(request, 'excel_product_updater/admin/upload.html', self.context(
            request, title='Upload product prices', form=form, opts=UploadPrices._meta,
        ))

    @method_decorator(require_http_methods(['GET', 'HEAD']))
    def price_history(self, request):
        self.require_import_permission(request)
        recover_interrupted_imports()
        return TemplateResponse(request, 'excel_product_updater/admin/history.html', self.context(
            request, title='Price import history', opts=PriceImportHistory._meta,
            page=Paginator(PriceImport.objects.all(), 30).get_page(request.GET.get('page')),
        ))

    @method_decorator(require_http_methods(['GET', 'HEAD']))
    def price_results(self, request, run_id):
        self.require_import_permission(request)
        recover_interrupted_imports()
        run = get_object_or_404(PriceImport, pk=run_id)
        return TemplateResponse(request, 'excel_product_updater/admin/results.html', self.context(
            request, title='Price import results', run=run, opts=PriceImportHistory._meta,
            page=Paginator(run.results.all(), 50).get_page(request.GET.get('page')),
        ))


class PriceWorkflowAdmin(admin.ModelAdmin):
    """Show workflow links using product-change permission and no CRUD routes."""

    def has_view_permission(self, request, obj=None):
        return request.user.has_perm('excel_product_updater.change_product')

    def get_model_perms(self, request):
        return {'view': self.has_view_permission(request)}

    def has_add_permission(self, request):
        return False

    def has_change_permission(self, request, obj=None):
        return False

    def has_delete_permission(self, request, obj=None):
        return False

    def get_urls(self):
        opts = self.model._meta
        return [path(
            '', self.admin_site.admin_view(self.index),
            name=f'{opts.app_label}_{opts.model_name}_changelist',
        )]


@admin.register(UploadPrices)
class UploadPricesAdmin(PriceWorkflowAdmin):
    def index(self, request):
        return self.admin_site.get_model_admin(Product).upload_prices(request)


@admin.register(PriceImportHistory)
class PriceImportHistoryAdmin(PriceWorkflowAdmin):
    def index(self, request):
        return self.admin_site.get_model_admin(Product).price_history(request)
