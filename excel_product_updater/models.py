from django.db import models


class PriceUpdate(models.Model):
    """Provide an Admin navigation entry without a database table."""

    class Meta:
        managed = False
        default_permissions = ()
        verbose_name = "Cập nhật giá từ file Excel"
        verbose_name_plural = "Cập nhật giá từ file Excel"
