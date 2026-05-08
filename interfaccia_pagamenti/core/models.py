from django.db import models
from django.db.models.signals import post_save, post_delete
from django.dispatch import receiver
from simple_history.models import HistoricalRecords
from django.core.validators import RegexValidator
from datetime import date
from decimal import Decimal

class TipoPagamento(models.Model):
    codice = models.CharField(max_length=20, unique=True)
    nome = models.CharField(max_length=50)

    def __str__(self):
        return self.nome

class TipoContratto(models.Model):
    nome = models.CharField(max_length=50, unique=True)

    def __str__(self):
        return self.nome

class StatoDipendente(models.TextChoices):
    ATTIVO = 'attivo', 'Attivo'
    IN_ATTESA = 'in_attesa', 'In attesa'
    NON_ATTIVO = 'non_attivo', 'Non attivo'


class Societa(models.Model):
    nome = models.CharField(max_length=150)
    partita_iva = models.CharField(max_length=11, null=True, blank=True)
    indirizzo = models.CharField(max_length=255, null=True, blank=True)
    telefono = models.CharField(max_length=15, null=True, blank=True)

    def __str__(self):
        return self.nome


class Dipendente(models.Model):
    nome = models.CharField(max_length=100)
    cognome = models.CharField(max_length=100)
    eta = models.PositiveSmallIntegerField(null=True, blank=True)
    email = models.EmailField(max_length=254, null=True, blank=True)
    telefono = models.CharField(max_length=15, null=True, blank=True)
    stato = models.CharField(max_length=20, choices=StatoDipendente.choices, default=StatoDipendente.ATTIVO)
    codice_fiscale = models.CharField(max_length=16, unique=True, validators=[RegexValidator(r'^[A-Z0-9]{16}$', message="Codice fiscale non valido")])
    iban_attivo = models.ForeignKey('IBAN', on_delete=models.SET_NULL, null=True, blank=True, related_name='+')
    p_iva = models.CharField(max_length=11, null=True, blank=True, validators=[RegexValidator(r'^\d{11}$', message="P. IVA deve avere 11 cifre")])
    sede = models.CharField(max_length=100, null=True, blank=True)
    tipo_contratto = models.ForeignKey(TipoContratto, null=True, blank=True, on_delete=models.SET_NULL, related_name='dipendenti')
    area = models.CharField(max_length=100, null=True, blank=True)
    mansione = models.CharField(max_length=200, null=True, blank=True)
    note = models.TextField(null=True, blank=True)
    history = HistoricalRecords()

    def __str__(self):
        return f"{self.nome} {self.cognome}"
    
    @property
    def iban_attivo_corrente(self):
        return self.iban.filter(data_validita_fine__isnull=True).first()

class BustaPagaPDF(models.Model):
    dipendente = models.ForeignKey(Dipendente, on_delete=models.CASCADE)
    societa = models.ForeignKey(Societa, on_delete=models.CASCADE, null=True, blank=True)
    mese = models.PositiveSmallIntegerField()
    anno = models.PositiveSmallIntegerField()
    file_pdf = models.FileField(upload_to='buste_paga/')
    data_caricamento = models.DateTimeField(auto_now_add=True)

    class Meta:
        unique_together = ("dipendente", "societa", "mese", "anno")

    def __str__(self):
        return f"{self.dipendente} - {self.societa} - {self.mese}/{self.anno}"

class IBAN(models.Model):
    dipendente = models.ForeignKey(Dipendente, on_delete=models.CASCADE, related_name='iban')
    iban = models.CharField(max_length=34)
    data_validita_inizio = models.DateField()
    data_validita_fine = models.DateField(null=True, blank=True)  # null = attivo
    history = HistoricalRecords()

    def __str__(self):
        return f"{self.iban} ({self.dipendente})"

    @property
    def is_attivo(self):
        return self.data_validita_fine is None

    def attiva(self):
        self.data_validita_fine = None
        self.save()

    def disattiva(self):
        self.data_validita_fine = date.today()
        self.save()

    def save(self, *args, **kwargs):
        if self.is_attivo or self.data_validita_fine is None:
            # Disattiva tutti gli altri IBAN attivi per questo dipendente
            IBAN.objects.filter(dipendente=self.dipendente, data_validita_fine__isnull=True).exclude(pk=self.pk).update(data_validita_fine=date.today())
            self.data_validita_fine = None  # assicura che sia attivo
        super().save(*args, **kwargs)

@receiver([post_save, post_delete], sender=IBAN)
def aggiorna_iban_attivo(sender, instance, **kwargs):
    dip = instance.dipendente
    iban_attivo = dip.iban.filter(data_validita_fine__isnull=True).order_by('-data_validita_inizio').first()
    if dip.iban_attivo != iban_attivo:
        dip.iban_attivo = iban_attivo
        dip.save()



class DipendentiDaPagare(models.Model):
    dipendente = models.ForeignKey(Dipendente, on_delete=models.CASCADE, null=True, blank=True)
    societa = models.ForeignKey(Societa, on_delete=models.SET_NULL, null=True, blank=True) 
    iban = models.ForeignKey(IBAN, on_delete=models.SET_NULL, null=True, blank=True)
    busta_paga_pdf = models.ForeignKey(BustaPagaPDF, on_delete=models.SET_NULL, null=True, blank=True, related_name="dipendenti_da_pagare",)
    mese = models.PositiveSmallIntegerField(null=True, blank=True)  # 1-12
    anno = models.PositiveSmallIntegerField(null=True, blank=True)
    tipo_pagamento = models.ForeignKey(TipoPagamento, on_delete=models.PROTECT, null=True, blank=True)
    importo_da_pagare = models.DecimalField(max_digits=10, decimal_places=2, null=True, blank=True)
    importo_pagato = models.DecimalField(max_digits=10, decimal_places=2, default=0, null=True, blank=True)
    pagato = models.BooleanField(default=False, null=True, blank=True)
    da_non_pagare = models.BooleanField(default=False, null=True, blank=True)
    data_inizio_debito = models.DateField(null=True, blank=True)
    data_fine_debito = models.DateField(null=True, blank=True)
    note_da_pagare = models.TextField(blank=True, null=True)
    history = HistoricalRecords()

    def __str__(self):
        return f"{self.dipendente} - {self.mese}/{self.anno} - Pagato: {self.pagato}"

    @property
    def importo_residuo(self):
        # Calcola quanto resta da pagare (non negativo)
        if self.importo_da_pagare is None:
            return Decimal('0.00')
        pagato = self.importo_pagato or Decimal('0.00')
        residuo = self.importo_da_pagare - pagato
        return residuo if residuo > Decimal('0.00') else Decimal('0.00')

    @property
    def stato_pagamento(self):
        # Restituisce lo stato del pagamento come stringa
        if getattr(self, 'da_non_pagare', False):
            return "Da non pagare"
        if self.importo_pagato is None or self.importo_pagato == Decimal('0.00'):
            return "Da pagare"
        elif self.importo_da_pagare is None:
            return "Da pagare"
        elif self.importo_pagato < self.importo_da_pagare:
            return "Parzialmente pagato"
        else:
            return "Pagato"

    def save(self, *args, **kwargs):
        # Imposta il tipo pagamento di default se non presente
        if self.tipo_pagamento is None:
            try:
                self.tipo_pagamento = TipoPagamento.objects.get(codice="ORD")
            except TipoPagamento.DoesNotExist:
                pass  # fallback: lascia vuoto se non esiste

        # Logica pagato
        if self.importo_pagato is not None and self.importo_da_pagare is not None and self.importo_pagato >= self.importo_da_pagare:
            self.pagato = True
        else:
            self.pagato = False

        super().save(*args, **kwargs)
    
    class Meta:
        constraints = [
            models.UniqueConstraint(
                fields=['dipendente', 'societa', 'mese', 'anno', 'tipo_pagamento'],
                name='unique_da_pagare_per_dipendente_mese_tipo'
            )
        ]


class StoricoPagamento(models.Model):
    dipendente = models.ForeignKey(Dipendente, on_delete=models.CASCADE, null=True, blank=True)
    societa = models.ForeignKey(Societa, on_delete=models.SET_NULL, null=True, blank=True)
    tipo_pagamento = models.ForeignKey(TipoPagamento, on_delete=models.PROTECT, null=True, blank=True)
    busta_paga_pdf = models.ForeignKey(BustaPagaPDF, on_delete=models.SET_NULL, null=True, blank=True)
    mese = models.PositiveSmallIntegerField(null=True, blank=True)  # 1-12
    anno = models.PositiveSmallIntegerField(null=True, blank=True)
    importo_pagato = models.DecimalField(max_digits=10, decimal_places=2, null=True, blank=True)
    data_pagamento = models.DateField(null=True, blank=True)
    note_storico_pagamenti = models.TextField(blank=True, null=True)
    history = HistoricalRecords()

    def __str__(self):
        return f"{self.dipendente} - {self.mese}/{self.anno} - Pagato: {self.importo_pagato}"

    class Meta:
        constraints = [
            models.UniqueConstraint(
                fields=['dipendente', 'societa', 'mese', 'anno', 'tipo_pagamento'],
                name='unique_pagamento_per_dipendente_mese_tipo'
            )
        ]    