from django.contrib import admin
from .models import Product, ProductImage, ProductFeature, TechnicalSpecification


class ProductImageInline(admin.TabularInline):
    model = ProductImage
    extra = 1


class ProductFeatureInline(admin.TabularInline):
    model = ProductFeature
    extra = 1


class TechnicalSpecificationInline(admin.TabularInline):
    model = TechnicalSpecification
    extra = 1


@admin.register(Product)
class ProductAdmin(admin.ModelAdmin):
    list_display = ['name', 'price', 'created_at']
    inlines = [ProductImageInline, ProductFeatureInline, TechnicalSpecificationInline]


@admin.register(ProductImage)
class ProductImageAdmin(admin.ModelAdmin):
    list_display = ['product', 'display_order', 'alt_text']


@admin.register(ProductFeature)
class ProductFeatureAdmin(admin.ModelAdmin):
    list_display = ['product', 'feature_text', 'display_order']


@admin.register(TechnicalSpecification)
class TechnicalSpecificationAdmin(admin.ModelAdmin):
    list_display = ['product', 'spec_name', 'spec_value', 'display_order']
