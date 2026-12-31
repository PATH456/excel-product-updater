import uuid
from decimal import Decimal

from django.conf import settings
from django.core.exceptions import ValidationError
from django.core.validators import MinValueValidator
from django.db import models

from .codes import normalize_code


class Product(models.Model):
    """Store the original code alongside a unique key used for matching uploads."""

    code = models.CharField(max_length=100, help_text="Unique after ignoring case, whitespace and ASCII hyphens.")
    normalized_code = models.CharField(max_length=200, unique=True, editable=False)
    name = models.CharField(max_length=200)
    price = models.DecimalField(max_digits=12, decimal_places=2, validators=[MinValueValidator(Decimal('0'))])
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ['code']
        constraints = [models.CheckConstraint(condition=models.Q(price__gte=0), name='product_price_nonnegative')]

    def clean(self):
        super().clean()
        self.normalized_code = normalize_code(self.code)
        if not self.normalized_code:
            raise ValidationError({'code': 'Product code must contain more than whitespace and hyphens.'})
        if Product.objects.exclude(pk=self.pk).filter(normalized_code=self.normalized_code).exists():
            raise ValidationError({'code': 'A product with this normalized code already exists.'})

    def save(self, *args, **kwargs):
        # Direct saves may bypass form validation, so also refresh the matching key here.
        self.normalized_code = normalize_code(self.code)
        if not self.normalized_code:
            raise ValidationError('Product code must not be empty after normalization.')
        # A partial code update must save its matching key in the same write.
        if kwargs.get('update_fields') is not None and 'code' in kwargs['update_fields']:
            kwargs['update_fields'] = set(kwargs['update_fields']) | {'normalized_code'}
        super().save(*args, **kwargs)

    def __str__(self):
        return f'{self.code} — {self.name}'


class PriceImport(models.Model):
    """Track one upload, its processing state, and a summary of the saved results."""

    id = models.UUIDField(primary_key=True, default=uuid.uuid4, editable=False)
    created_by = models.ForeignKey(settings.AUTH_USER_MODEL, null=True, on_delete=models.SET_NULL)
    staff_name = models.CharField(max_length=150)
    filename = models.CharField(max_length=255)
    worksheet = models.CharField(max_length=100, blank=True)
    created_at = models.DateTimeField(auto_now_add=True)
    finished_at = models.DateTimeField(null=True)
    status = models.CharField(max_length=10, default='pending', choices=[
        ('pending', 'Processing'), ('completed', 'Completed'), ('failed', 'Failed'),
    ])
    counts = models.JSONField(default=dict)
    error = models.TextField(blank=True)

    class Meta:
        ordering = ['-created_at', '-id']
        verbose_name = 'price import'

    @property
    def outcome_counts(self):
        return [(label, self.counts.get(key, 0))
                for key, label in PriceImportResult._meta.get_field('outcome').choices]

    def __str__(self):
        return f'{self.filename} ({self.get_status_display()})'


class PriceImportResult(models.Model):
    """Save one code group's outcome and original details for later review."""

    run = models.ForeignKey(PriceImport, on_delete=models.CASCADE, related_name='results')
    product = models.ForeignKey(Product, null=True, on_delete=models.SET_NULL)
    # Keep these details even if the linked product is renamed or deleted.
    product_name = models.TextField(blank=True)
    product_code = models.TextField(blank=True)
    normalized_code = models.TextField(blank=True)
    source_rows = models.JSONField(default=list)
    old_price = models.DecimalField(max_digits=12, decimal_places=2, null=True)
    new_price = models.DecimalField(max_digits=12, decimal_places=2, null=True)
    outcome = models.CharField(max_length=10, choices=[
        ('updated', 'Updated'), ('unchanged', 'Unchanged'),
        ('review', 'Needs review'), ('skipped', 'Skipped'),
    ])
    explanation = models.TextField()

    class Meta:
        ordering = ['id']


class UploadPrices(Product):
    """Provide an Admin entry for the upload workflow without another table."""

    class Meta:
        proxy = True
        default_permissions = ()
        verbose_name = 'Upload prices from Excel'
        verbose_name_plural = 'Upload prices from Excel'


class PriceImportHistory(PriceImport):
    """Provide an Admin entry for the existing read-only history workflow."""

    class Meta:
        proxy = True
        default_permissions = ()
        verbose_name = 'Price import history'
        verbose_name_plural = 'Price import history'
