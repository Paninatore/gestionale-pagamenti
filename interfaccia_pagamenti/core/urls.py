from django.urls import path
from . import views
from . import utils
from core.views import SocietaListView, SocietaCreateView, SocietaUpdateView, SocietaDeleteView, export_storico_pagamenti_excel, ripristina_selezionati_pagamenti
from core.utils import export_dipendenti_da_pagare_xlsx, importa_dipendenti_excel


urlpatterns = [
    path('', views.pagamenti_home, name='pagamenti_home'),
    path('dipendenti/', views.dipendenti_list, name='dipendenti_list'),
    path('dipendenti/importa/', importa_dipendenti_excel, name='importa_dipendenti_excel'),
    path('dipendenti/<int:pk>/', views.dipendente_detail, name='dipendente_detail'),
    path('dipendenti/lista-pagamenti/<int:pk>/', views.dipendenti_lista_pagamenti, name='dipendenti_lista_pagamenti'),
    path('dipendenti/elimina-massa/', views.dipendenti_elimina_massa, name='dipendenti_elimina_massa'),
    path("dipendenti/crea/", utils.dipendente_create, name="dipendente_create"),
    path("dipendenti/<int:pk>/update/", utils.dipendente_update, name="dipendente_update"),
    path("dipendenti/<int:pk>/delete/", utils.dipendente_delete, name="dipendente_delete"),

    path('societa/', SocietaListView.as_view(), name='societa_list'),
    path('societa/aggiungi/', SocietaCreateView.as_view(), name='societa_create'),
    path('societa/<int:pk>/modifica/', SocietaUpdateView.as_view(), name='societa_update'),
    path('societa/<int:pk>/elimina/', SocietaDeleteView.as_view(), name='societa_delete'),



    path('dipendenti-da-pagare/', views.dipendenti_da_pagare, name='dipendenti_da_pagare'),
    path('dipendenti-da-pagare/aggiorna/', views.aggiorna_pagamenti, name='aggiorna_pagamenti'),
    path('dipendenti-da-pagare/elimina/<int:pagamento_id>/', views.aggiorna_pagamenti, name='aggiorna_pagamenti'),
    path('dipendenti-da-pagare/export-sepa/', utils.export_sepa_xml, name='export_sepa_xml'),
    path('export-dipendenti-xlsx/', export_dipendenti_da_pagare_xlsx, name='export_dipendenti_xlsx'),
    path('dipendenti-da-pagare/segna-pagato/<int:pagamento_id>/', views.segna_pagato, name='segna_pagato'),
    path("dipendenti-da-pagare/segna-da-non-pagare/", views.segna_selezionati_da_non_pagare, name="segna_selezionati_da_non_pagare"),
    path("dipendenti-da-pagare/segna-da-pagare/", views.segna_selezionati_da_pagare, name="segna_selezionati_da_pagare"),
    path('dipendenti-da-pagare/segna-selezionati-pagati/', views.segna_selezionati_pagati, name='segna_selezionati_pagati'),
    path('dipendenti-da-pagare/modifica-nota/', views.modifica_nota_dap, name='modifica_nota_dap'),
    path('importa-pagamento-pdf/', views.importa_pagamento_pdf_view, name='importa_pagamento_pdf'),





    
    path('importa-buste-paga/', views.importa_buste_paga, name='importa_buste_paga'),
    path('importa-buste-paga-per-societa/', views.importa_buste_paga_per_societa, name='importa_buste_paga_per_societa'),
    path('aggiungi-manualmente/', views.aggiungi_manualmente_da_pagare, name='aggiungi_manualmente_da_pagare'),
    
    
    path('storico-pagamenti/', views.storico_pagamenti, name='storico_pagamenti'),
    path('storico-pagamenti/aggiorna/', views.aggiorna_pagamenti, name='aggiorna_pagamenti'),
    path('storico-pagamenti/importa-excel/', views.importa_pagamenti_excel_view, name='importa_pagamenti_excel'),
    path("storico-pagamenti/esporta/", export_storico_pagamenti_excel, name="export_storico_pagamenti_excel"),
    path('storico-pagamenti/modifica-nota/', views.modifica_nota_sp, name='modifica_nota_sp'),
    path('storico/ripristina/<int:storico_id>/', views.ripristina_pagamento, name='ripristina_pagamento'),
    path('storico/ripristina-selezionati/', views.ripristina_selezionati_pagamenti, name='ripristina_selezionati_pagamenti'),






    path('dipendenti/<int:dipendente_pk>/iban-storico/', views.storico_iban, name='storico_iban'),
    path('iban/<int:pk>/attiva/', views.attiva_iban, name='attiva_iban'),
    path('iban/<int:pk>/disattiva/', views.disattiva_iban, name='disattiva_iban'),

    


]