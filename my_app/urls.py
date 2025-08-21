from django.urls import path
from . import views

urlpatterns = [
    path('', views.download_doc_page, name='download_doc_page'),  # Homepage now opens form
    path('data-entry/', views.data_entry_form, name='data_entry_form'),
    path('generate-doc/', views.generate_doc, name='generate_doc'),
    

]



