from django import forms
from datetime import date
from django.core.exceptions import ValidationError
from core.models import Dipendente, DipendentiDaPagare, IBAN, Societa
import re


class DipendenteForm(forms.ModelForm):
    iban_nuovo = forms.CharField(
        max_length=27, 
        required=False, 
        label="IBAN",
        widget=forms.TextInput(attrs={
            'class': 'w-full p-2 border border-gray-300 dark:border-gray-600 rounded bg-white dark:bg-gray-700 text-gray-800 dark:text-white'
        }),
        help_text="Inserisci un IBAN nuovo se vuoi aggiungerlo"
    )

    class Meta:
        model = Dipendente
        # Escludiamo iban_attivo perché gestito da IBAN esterni
        fields = [
            'cognome',
            'nome',
            'stato',
            'eta',
            'codice_fiscale',
            'telefono',
            'iban_nuovo',  
            'p_iva',
            'email',
            'sede',
            'tipo_contratto',
            'area',
            'mansione',
            'note',
        ]

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        # Aggiungiamo classi css uniformi anche agli altri campi
        for field_name, field in self.fields.items():
            if not field.widget.attrs.get('class'):
                field.widget.attrs.update({
                    'class': 'w-full p-2 border border-gray-300 dark:border-gray-600 rounded bg-white dark:bg-gray-700 text-gray-800 dark:text-white'
                })


    def clean_p_iva(self):
        p_iva = self.cleaned_data.get('p_iva')
        if p_iva:
            # es. semplice check formato: 11 cifre numeriche (esempio)
            if not re.fullmatch(r'\d{11}', p_iva):
                raise ValidationError("La partita IVA deve contenere esattamente 11 cifre numeriche.")
        return p_iva


    def save(self, commit=True):
        dipendente = super().save(commit=commit)
        iban_val = self.cleaned_data.get('iban_nuovo')
        if iban_val:
            # Creiamo un IBAN nuovo collegato a questo dipendente, con data_validita_inizio oggi e attivo
            IBAN.objects.create(
                dipendente=dipendente,
                iban=iban_val,
                data_validita_inizio=date.today(),
                data_validita_fine=None
            )
        return dipendente


class DipendentiDaPagareForm(forms.ModelForm):
    class Meta:
        model = DipendentiDaPagare
        fields = '__all__'  # o lista esplicita

    def __init__(self, *args, **kwargs):
        dipendente = kwargs.pop('dipendente', None)  # prendi il dipendente
        super().__init__(*args, **kwargs)

        # Aggiorna la classe CSS come vuoi (opzionale)
        for field in self.fields.values():
            field.widget.attrs.update({
                'class': 'w-full p-2 border border-gray-300 dark:border-gray-600 rounded bg-white dark:bg-gray-700 text-gray-800 dark:text-gray-100'
            })

        # Filtra il queryset del campo iban se abbiamo il dipendente
        if dipendente:
            self.fields['iban'].queryset = IBAN.objects.filter(dipendente=dipendente, data_validita_fine__isnull=True)
        else:
            self.fields['iban'].queryset = IBAN.objects.none()


class SocietaForm(forms.ModelForm):
    class Meta:
        model = Societa
        fields = ['nome', 'partita_iva', 'indirizzo', 'telefono']
        widgets = {
            'nome': forms.TextInput(attrs={'class': 'form-input'}),
            'partita_iva': forms.TextInput(attrs={'class': 'form-input'}),
            'indirizzo': forms.TextInput(attrs={'class': 'form-input'}),
            'telefono': forms.TextInput(attrs={'class': 'form-input'}),
        }



