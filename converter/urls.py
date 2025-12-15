from django.urls import path
from . import views

urlpatterns = [
    path('', views.home, name='home'),
    path('convert/', views.convert_document, name='convert'),
    path('image-convert/', views.image_convert, name='image_convert'),
]