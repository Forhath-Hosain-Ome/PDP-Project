from django.db import models

class Product(models.Model):
    name = models.CharField(max_length=200)
    tagline = models.CharField(max_length=300, blank=True, null=True)
    price = models.DecimalField(max_digits=10, decimal_places=2)
    description = models.TextField(blank=True, null=True)
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    def __str__(self):
        return self.name

    class Meta:
        ordering = ['-created_at']


class ProductImage(models.Model):
    product = models.ForeignKey(Product, on_delete=models.CASCADE, related_name='images')
    image = models.ImageField(upload_to='products/')
    alt_text = models.CharField(max_length=200, blank=True, null=True)
    display_order = models.IntegerField(default=0)

    def __str__(self):
        return f"{self.product.name} - Image {self.display_order}"

    class Meta:
        ordering = ['display_order']


class ProductFeature(models.Model):
    product = models.ForeignKey(Product, on_delete=models.CASCADE, related_name='features')
    feature_text = models.CharField(max_length=300)
    display_order = models.IntegerField(default=0)

    def __str__(self):
        return f"{self.product.name} - {self.feature_text[:50]}"

    class Meta:
        ordering = ['display_order']


class TechnicalSpecification(models.Model):
    product = models.ForeignKey(Product, on_delete=models.CASCADE, related_name='specifications')
    spec_name = models.CharField(max_length=100)
    spec_value = models.CharField(max_length=200)
    display_order = models.IntegerField(default=0)

    def __str__(self):
        return f"{self.product.name} - {self.spec_name}"

    class Meta:
        ordering = ['display_order']
