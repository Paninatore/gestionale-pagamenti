from django.contrib import admin
from .models import Dipendente, DipendentiDaPagare, StoricoPagamento, IBAN

@admin.register(Dipendente)
class DipendenteAdmin(admin.ModelAdmin):
    list_display = ('nome', 'cognome', 'codice_fiscale', 'iban_attivo')
    search_fields = ('nome', 'cognome', 'codice_fiscale')

@admin.register(DipendentiDaPagare)
class DipendentiDaPagareAdmin(admin.ModelAdmin):
    list_display = ('dipendente', 'mese', 'anno', 'importo_da_pagare', 'importo_pagato', 'pagato', 'data_inizio_debito', 'data_fine_debito')
    list_filter = ('mese', 'anno', 'pagato')
    search_fields = ('dipendente__nome', 'dipendente__cognome', 'dipendente__codice_fiscale')

@admin.register(StoricoPagamento)
class StoricoPagamentoAdmin(admin.ModelAdmin):
    list_display = ('dipendente', 'mese', 'anno', 'importo_pagato', 'data_pagamento')
    list_filter = ('mese', 'anno')
    search_fields = ('dipendente__nome', 'dipendente__cognome', 'dipendente__codice_fiscale')

@admin.register(IBAN)
class IBANAdmin(admin.ModelAdmin):
    list_display = ('iban', 'dipendente', 'data_validita_inizio', 'data_validita_fine', 'is_attivo')
    search_fields = ('iban', 'dipendente__nome', 'dipendente__cognome', 'dipendente__codice_fiscale')
    list_filter = ('data_validita_inizio', 'data_validita_fine')