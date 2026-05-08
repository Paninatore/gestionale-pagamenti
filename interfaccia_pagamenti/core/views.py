from django.shortcuts import render, redirect, get_object_or_404
from django.urls import reverse_lazy, reverse
from django.contrib.auth.decorators import login_required
from django.views.decorators.http import require_POST
from django.contrib.auth.mixins import LoginRequiredMixin
from django.contrib import messages
from urllib.parse import urljoin
from collections import defaultdict

from django.db.models import Q, F, Sum, DecimalField
from django.db import models, transaction
from django.db.models.signals import post_save, post_delete
from django.dispatch import receiver
from django.views.generic import ListView, CreateView, UpdateView, DeleteView
from django.core.paginator import Paginator
from django.core.files import File
from django.core.files.base import ContentFile
from django.utils.timezone import now
from django.utils.http import urlencode
from django.http import HttpResponse


from datetime import date, datetime
from decimal import Decimal, InvalidOperation
import calendar
import os
import tempfile
import PyPDF2
import json



from .models import Dipendente, DipendentiDaPagare, StoricoPagamento, IBAN, Societa, StatoDipendente, BustaPagaPDF, TipoPagamento, TipoContratto
from .forms import DipendenteForm, SocietaForm
from .utils import estrai_dati_da_pdf
from .utils import scomponi_pdf_per_codice_fiscale, importa_pagamenti_excel, esporta_storico_pagamenti_excel, importa_pagamento_da_pdf,importa_pagamenti_multipli_da_pdf

from dateutil.relativedelta import relativedelta

from urllib.parse import urlencode




MESI = [
    (1, "Gennaio"),
    (2, "Febbraio"),
    (3, "Marzo"),
    (4, "Aprile"),
    (5, "Maggio"),
    (6, "Giugno"),
    (7, "Luglio"),
    (8, "Agosto"),
    (9, "Settembre"),
    (10, "Ottobre"),
    (11, "Novembre"),
    (12, "Dicembre"),
]



@login_required
def pagamenti_home(request):
    return render(request, 'CORE/pagamenti_home.html', {'user': request.user})


@login_required
def dipendenti_list(request):
    query = request.GET.get("q", "")
    piva_iban_filter = request.GET.get("piva_iban", "").lower()
    stato_filter = request.GET.get("stato", "")
    tipo_contratto_filter = request.GET.get("tipo_contratto", "")

    dipendenti = Dipendente.objects.all()

    if query:
        parole = query.split()
        for parola in parole:
            dipendenti = dipendenti.filter(
                Q(nome__icontains=parola) |
                Q(cognome__icontains=parola) |
                Q(codice_fiscale__icontains=parola)
            )

    if tipo_contratto_filter:
        if tipo_contratto_filter == "senza":
            dipendenti = dipendenti.filter(tipo_contratto__isnull=True)
        else:
            try:
                tipo_contratto_id = int(tipo_contratto_filter)
                dipendenti = dipendenti.filter(tipo_contratto__id=tipo_contratto_id)
            except ValueError:
                pass  # Se il valore non è numerico, ignora il filtro

    if stato_filter:
        dipendenti = dipendenti.filter(stato=stato_filter)

    if piva_iban_filter == "iban":
        dipendenti = dipendenti.filter(
            iban_attivo__isnull=False
        ).filter(
            Q(p_iva__isnull=True) | Q(p_iva__exact="")
        )
    elif piva_iban_filter == "piva":
        dipendenti = dipendenti.filter(
            p_iva__isnull=False
        ).exclude(p_iva__exact="")

    open_create_modal = False
    form_create = DipendenteForm()

    if request.method == "POST":
        azione = request.POST.get('azione')
        if azione == 'crea':
            form_create = DipendenteForm(request.POST)
            if form_create.is_valid():
                form_create.save()
                messages.success(request, "Dipendente aggiunto con successo.")
                return redirect("dipendenti_list")
            else:
                messages.error(request, "Errore nel form, correggi i campi evidenziati.")
                open_create_modal = True

    dipendenti = dipendenti.order_by('nome', 'cognome')
    paginator = Paginator(dipendenti, 20)
    page_number = request.GET.get("page")
    page_obj = paginator.get_page(page_number)

    modifica_forms = {dip.pk: DipendenteForm(instance=dip) for dip in page_obj.object_list}

    count_attivi = Dipendente.objects.filter(stato='attivo').count()
    count_non_attivo = Dipendente.objects.filter(stato='non_attivo').count()
    count_attesa = Dipendente.objects.filter(stato='in_attesa').count()

    tipi_contratto = TipoContratto.objects.all().order_by('nome')

    context = {
        "dipendenti": page_obj.object_list,
        "page_obj": page_obj,
        "query": query,
        "tipo_contratto_filter": tipo_contratto_filter,
        "tipi_contratto": tipi_contratto,
        "piva_iban_filter": piva_iban_filter,
        "stato_choices": StatoDipendente.choices,
        "form_create": form_create,
        "modifica_forms": modifica_forms,
        "open_create_modal": open_create_modal,
        'count_attivi': count_attivi,
        'count_non_attivo': count_non_attivo,
        'count_attesa': count_attesa,
    }
    return render(request, "CORE/dipendenti_list.html", context)

    
@login_required
def dipendenti_lista_pagamenti(request, pk):
    dipendente = get_object_or_404(Dipendente, pk=pk)

    pagamenti_da_pagare_qs = DipendentiDaPagare.objects.filter(dipendente=dipendente, da_non_pagare=False).order_by('anno', 'mese')
    pagamenti_da_non_pagare_qs = DipendentiDaPagare.objects.filter(dipendente=dipendente, da_non_pagare=True).order_by('anno', 'mese')
    pagamenti_effettuati_qs = StoricoPagamento.objects.filter(dipendente=dipendente).order_by('anno', 'mese')

    # Paginazione "da pagare"
    page_number_da_pagare = request.GET.get('page_da_pagare', 1)
    paginator_da_pagare = Paginator(pagamenti_da_pagare_qs, 10)
    page_obj_da_pagare = paginator_da_pagare.get_page(page_number_da_pagare)

    # Paginazione "da non pagare"
    page_number_non_pagare = request.GET.get('page_non_pagare', 1)
    paginator_non_pagare = Paginator(pagamenti_da_non_pagare_qs, 10)
    page_obj_non_pagare = paginator_non_pagare.get_page(page_number_non_pagare)

    # Paginazione "effettuati"
    page_number_effettuati = request.GET.get('page_effettuati', 1)
    paginator_effettuati = Paginator(pagamenti_effettuati_qs, 10)
    page_obj_effettuati = paginator_effettuati.get_page(page_number_effettuati)

    # Calcoli totali
    totale_da_pagare = sum(p.importo_residuo for p in pagamenti_da_pagare_qs)
    totale_da_non_pagare = sum(p.importo_da_pagare for p in pagamenti_da_non_pagare_qs)
    totale_generale = totale_da_pagare + totale_da_non_pagare

    context = {
        'dipendente': dipendente,
        'pagamenti_da_pagare': page_obj_da_pagare,
        'pagamenti_da_non_pagare': page_obj_non_pagare,
        'pagamenti_effettuati': page_obj_effettuati,
        'totale_da_pagare': totale_da_pagare,
        'totale_da_non_pagare': totale_da_non_pagare,
        'totale_generale': totale_generale,
    }

    return render(request, 'core/dipendenti_lista_pagamenti.html', context)


class SocietaListView(LoginRequiredMixin, ListView):
    model = Societa
    template_name = 'core/societa_list.html'
    context_object_name = 'societa_list'


class SocietaCreateView(LoginRequiredMixin, CreateView):
    model = Societa
    form_class = SocietaForm
    template_name = 'core/societa_form.html'
    success_url = reverse_lazy('societa_list')


class SocietaUpdateView(LoginRequiredMixin, UpdateView):
    model = Societa
    form_class = SocietaForm
    template_name = 'core/societa_form.html'
    success_url = reverse_lazy('societa_list')


class SocietaDeleteView(LoginRequiredMixin, DeleteView):
    model = Societa
    template_name = 'core/societa_confirm_delete.html'
    success_url = reverse_lazy('societa_list')










@login_required
def attiva_iban(request, pk):
    iban = get_object_or_404(IBAN, pk=pk)
    iban.attiva()
    return redirect('storico_iban', dipendente_pk=iban.dipendente.pk)

@login_required
def disattiva_iban(request, pk):
    iban = get_object_or_404(IBAN, pk=pk)
    iban.disattiva()
    return redirect('storico_iban', dipendente_pk=iban.dipendente.pk)


@login_required
def storico_iban(request, dipendente_pk):
    dipendente = get_object_or_404(Dipendente, pk=dipendente_pk)
    iban_list = dipendente.iban.order_by('-data_validita_inizio')
    return render(request, 'CORE/storico_iban.html', {
        'dipendente': dipendente,
        'iban_list': iban_list,
    })





@login_required
def dipendenti_da_pagare(request):
    BASE_URL_PDF = "http://127.0.0.1//media/"

    query = request.GET.get("q", "")
    mesi = request.GET.getlist("mese")   # es. ['1','2','3']
    anni = request.GET.getlist("anno")   # es. ['2023','2023','2024']
    stato = request.GET.get("stato")
    societa_id = request.GET.get("societa")
    tipo_contratto = request.GET.get("tipo_contratto")
    tipo_pagamento_id = request.GET.get("tipo_pagamento")
    piva_iban_filter = request.GET.get("piva_iban", "").lower()
    order_by = request.GET.get("order_by", "dipendente_nome_asc")

    pagamenti_qs = DipendentiDaPagare.objects.select_related('dipendente', 'societa', 'tipo_pagamento').all()
    tipi_pagamento = TipoPagamento.objects.all().order_by('nome')

    if tipo_contratto:
        if tipo_contratto == "senza":
            pagamenti_qs = pagamenti_qs.filter(dipendente__tipo_contratto__isnull=True)
        else:
            pagamenti_qs = pagamenti_qs.filter(dipendente__tipo_contratto__nome=tipo_contratto)

    if tipo_pagamento_id:
        try:
            tipo_pagamento_id = int(tipo_pagamento_id)
            pagamenti_qs = pagamenti_qs.filter(tipo_pagamento_id=tipo_pagamento_id)
        except ValueError:
            tipo_pagamento_id = None

    if piva_iban_filter == "iban":
        pagamenti_qs = pagamenti_qs.filter(dipendente__iban_attivo__isnull=False)
    elif piva_iban_filter == "piva":
        pagamenti_qs = pagamenti_qs.filter(dipendente__p_iva__isnull=False).exclude(dipendente__p_iva__exact="")
    elif piva_iban_filter == "entrambi":
        pagamenti_qs = pagamenti_qs.filter(
            dipendente__iban_attivo__isnull=False,
            dipendente__p_iva__isnull=False
        ).exclude(dipendente__p_iva__exact="")

    if query:
        terms = query.strip().split()

        if len(terms) >= 2:
            # Prova a fare match preciso tra nome e cognome
            for i in range(1, len(terms)):
                possibile_nome = " ".join(terms[:i])
                possibile_cognome = " ".join(terms[i:])
                match_preciso = pagamenti_qs.filter(
                    dipendente__nome__iexact=possibile_nome,
                    dipendente__cognome__iexact=possibile_cognome
                )
                if match_preciso.exists():
                    pagamenti_qs = match_preciso
                    break
            else:
                # Se nessun match preciso, fallback a ricerca flessibile
                query_filter = Q()
                for term in terms:
                    query_filter |= (
                        Q(dipendente__nome__icontains=term) |
                        Q(dipendente__cognome__icontains=term) |
                        Q(dipendente__codice_fiscale__icontains=term)
                    )
                pagamenti_qs = pagamenti_qs.filter(query_filter)
        else:
            # Solo 1 parola → ricerca flessibile
            term = terms[0]
            pagamenti_qs = pagamenti_qs.filter(
                Q(dipendente__nome__icontains=term) |
                Q(dipendente__cognome__icontains=term) |
                Q(dipendente__codice_fiscale__icontains=term)
            )

    if mesi and anni and len(mesi) == len(anni):
        query_mesi_anni = Q()
        for m, a in zip(mesi, anni):
            try:
                m_int = int(m)
                a_int = int(a)
                query_mesi_anni |= Q(mese=m_int, anno=a_int)
            except ValueError:
                pass
        pagamenti_qs = pagamenti_qs.filter(query_mesi_anni)
    else:
        mesi_int = [int(m) for m in mesi if m.isdigit()]
        anni_int = [int(a) for a in anni if a.isdigit()]

        if mesi_int:
            pagamenti_qs = pagamenti_qs.filter(mese__in=mesi_int)
        if anni_int:
            pagamenti_qs = pagamenti_qs.filter(anno__in=anni_int)

    if stato == "non_pagato":
        pagamenti_qs = pagamenti_qs.filter(importo_pagato=0)
    elif stato == "parzialmente_pagato":
        pagamenti_qs = pagamenti_qs.filter(
            importo_pagato__gt=0,
            importo_pagato__lt=F('importo_da_pagare')
        )
    elif stato == "da_pagare":
        pagamenti_qs = pagamenti_qs.filter(
            importo_pagato__lt=F('importo_da_pagare'),
            da_non_pagare=False
        )
    elif stato == "da_non_pagare":
        pagamenti_qs = pagamenti_qs.filter(da_non_pagare=True)
    elif stato == "pagato":
        pagamenti_qs = pagamenti_qs.filter(importo_pagato__gte=F('importo_da_pagare'))
    else:
        pagamenti_qs = pagamenti_qs.exclude(importo_pagato__gte=F('importo_da_pagare'))

    societa_selezionate = request.GET.getlist("societa")

    
    societa_ids = []
    # Gestisce sia ?societa=1&societa=2 che ?societa=1,2,3
    if "societa" in request.GET:
        societa_param = request.GET.getlist("societa")
        societa_raw = []
        for value in societa_param:
            societa_raw += value.split(",")  # Divide se è una stringa "1,2,3"

        for s in societa_raw:
            s = s.strip()
            if s:
                try:
                    societa_ids.append(int(s))
                except ValueError:
                    pass

    if societa_ids:
        pagamenti_qs = pagamenti_qs.filter(societa_id__in=societa_ids)
    

    # Ordinamento server-side
    if order_by == "dipendente_nome_asc":
        pagamenti_qs = pagamenti_qs.order_by('dipendente__nome', 'dipendente__cognome')
    elif order_by == "dipendente_nome_desc":
        pagamenti_qs = pagamenti_qs.order_by('-dipendente__nome', '-dipendente__cognome')
    elif order_by == "societa_asc":
        pagamenti_qs = pagamenti_qs.order_by('societa__nome')
    elif order_by == "societa_desc":
        pagamenti_qs = pagamenti_qs.order_by('-societa__nome')
    elif order_by == "importo_asc":
        pagamenti_qs = pagamenti_qs.order_by('importo_da_pagare')
    elif order_by == "importo_desc":
        pagamenti_qs = pagamenti_qs.order_by('-importo_da_pagare')
    elif order_by == "residuo_asc":
        pagamenti_qs = pagamenti_qs.annotate(
            residuo=F('importo_da_pagare') - F('importo_pagato')
        ).order_by('residuo')
    elif order_by == "residuo_desc":
        pagamenti_qs = pagamenti_qs.annotate(
            residuo=F('importo_da_pagare') - F('importo_pagato')
        ).order_by('-residuo')
    else:
        pagamenti_qs = pagamenti_qs.order_by('dipendente__nome', 'dipendente__cognome')

    # Calcoli dei totali
    totale_complessivo = 0
    totale_da_pagare = 0
    totale_da_non_pagare = 0

    for p in pagamenti_qs:
        residuo = (p.importo_da_pagare or 0) - (p.importo_pagato or 0)
        totale_complessivo += residuo
        if p.da_non_pagare:
            totale_da_non_pagare += residuo
        else:
            totale_da_pagare += residuo
    
    totali_per_societa_qs = (
        DipendentiDaPagare.objects
        .filter(Q(importo_pagato__lt=F("importo_da_pagare")) | Q(da_non_pagare=True))
        .values('societa_id', 'societa__nome')
        .annotate(
            totale=Sum(F('importo_da_pagare') - F('importo_pagato'), output_field=DecimalField())
        )
        .order_by('societa__nome')
    )

    totali_per_societa = [
        {
            'id': s['societa_id'],
            'nome': s['societa__nome'],
            'totale': float(s['totale']) if s['totale'] else 0
        }
        for s in totali_per_societa_qs
]

    # Paginazione
    paginator = Paginator(pagamenti_qs, 20)
    page_number = request.GET.get("page")
    page_obj = paginator.get_page(page_number)

    # Busta paga associata
    for pagamento in page_obj:
        busta_paga = BustaPagaPDF.objects.filter(
            dipendente=pagamento.dipendente,
            societa=pagamento.societa,
            mese=pagamento.mese,
            anno=pagamento.anno
        ).first()

        if busta_paga and busta_paga.file_pdf:
            pagamento.busta_paga_singola = urljoin(BASE_URL_PDF, busta_paga.file_pdf.name)
        else:
            pagamento.busta_paga_singola = None

    # Mesi/anni disponibili con pagamenti non completati (compresi "da non pagare")
    mesi_arretrati_qs = DipendentiDaPagare.objects.filter(
        Q(importo_pagato__lt=F("importo_da_pagare")) | Q(da_non_pagare=True)
    ).values_list("mese", "anno").distinct().order_by("-anno", "-mese")

    mesi_arretrati = list(mesi_arretrati_qs)

    anni_disponibili = (
        DipendentiDaPagare.objects
        .values_list("anno", flat=True)
        .distinct()
        .order_by("-anno")
    )

    nomi_mesi = MESI
    societa_list = Societa.objects.all()
    stato_choices = StatoDipendente.choices

    filters = {
        'q': query,
        'mese': mesi,
        'anno': anni,
        'stato': stato,
        'societa': ','.join(str(s) for s in societa_ids) if societa_ids else None,
        'tipo_contratto': tipo_contratto,
        'tipo_pagamento': tipo_pagamento_id,
        'piva_iban_filter': piva_iban_filter,
        'order_by': order_by,
    }

    filters = {k: v for k, v in filters.items() if v}  # elimina valori vuoti

    filters_query = urlencode(filters, doseq=True)

    return render(request, "core/dipendenti_da_pagare.html", {
        "pagamenti": page_obj,
        "totale_complessivo": totale_complessivo,
        "totale_da_pagare": totale_da_pagare,
        "totale_da_non_pagare": totale_da_non_pagare,
        "query": query,
        "anni_disponibili": anni_disponibili,
        "mesi": nomi_mesi,
        "stato_corrente": stato,
        "stato_choices": stato_choices,
        "page_obj": page_obj,
        "societa_list": societa_list,
        "tipo_contratto": tipo_contratto,
        "tipo_pagamento": tipo_pagamento_id,
        "tipi_pagamento": tipi_pagamento,
        "piva_iban_filter": piva_iban_filter,
        "filters_query": filters_query,
        "order_by": order_by,
        "mesi_arretrati": mesi_arretrati,
        "mesi_arretrati_json": json.dumps(mesi_arretrati),
        "totali_per_societa_json": json.dumps(totali_per_societa),
        "societa_selezionate": societa_selezionate,
    })

@require_POST
@login_required
def segna_selezionati_da_non_pagare(request):
    ids = request.POST.getlist("pagamento_ids")
    # Prendi i parametri GET dal form (o dall'URL) per mantenere i filtri
    query_params = {
        'q': request.POST.get('q') or request.GET.get('q', ''),
        'mese': request.POST.get('mese') or request.GET.get('mese', ''),
        'anno': request.POST.get('anno') or request.GET.get('anno', ''),
        'societa': request.POST.get('societa') or request.GET.get('societa', ''),
        'stato': request.POST.get('stato') or request.GET.get('stato', ''),
        'piva_iban': request.POST.get('piva_iban') or request.GET.get('piva_iban', ''),
        'tipo_contratto': request.POST.get('tipo_contratto') or request.GET.get('tipo_contratto', ''),
        'tipo_pagamento': request.POST.get('tipo_pagamento') or request.GET.get('tipo_pagamento', ''),
        'page': request.POST.get('page') or request.GET.get('page', '1'),
    }

    if ids:
        DipendentiDaPagare.objects.filter(id__in=ids).update(da_non_pagare=True)
        messages.success(request, f"{len(ids)} pagamento(i) segnato(i) come 'Da non pagare'.")
    else:
        messages.warning(request, "Nessun pagamento selezionato.")

    base_url = reverse("dipendenti_da_pagare")
    url = f"{base_url}?{urlencode(query_params)}"
    return redirect(url)




@require_POST
@login_required
def segna_selezionati_da_pagare(request):
    ids = request.POST.getlist("pagamento_ids")

    query_params = {
        'q': request.POST.get('q') or request.GET.get('q', ''),
        'mese': request.POST.get('mese') or request.GET.get('mese', ''),
        'anno': request.POST.get('anno') or request.GET.get('anno', ''),
        'societa': request.POST.get('societa') or request.GET.get('societa', ''),
        'stato': request.POST.get('stato') or request.GET.get('stato', ''),
        'piva_iban': request.POST.get('piva_iban') or request.GET.get('piva_iban', ''),
        'tipo_contratto': request.POST.get('tipo_contratto') or request.GET.get('tipo_contratto', ''),
        'tipo_pagamento': request.POST.get('tipo_pagamento') or request.GET.get('tipo_pagamento', ''),
        'page': request.POST.get('page') or request.GET.get('page', '1'),
    }

    if ids:
        DipendentiDaPagare.objects.filter(pk__in=ids).update(da_non_pagare=False)
        messages.success(request, f"{len(ids)} pagamento(i) segnato(i) come 'Da pagare'.")
    else:
        messages.warning(request, "Nessun pagamento selezionato.")
    
    base_url = reverse("dipendenti_da_pagare")
    url = f"{base_url}?{urlencode(query_params)}"
    return redirect(url)


@login_required
@require_POST
def segna_pagato(request, pagamento_id):
    pagamento = get_object_or_404(DipendentiDaPagare, pk=pagamento_id)

    with transaction.atomic():
        pagamento.importo_pagato = pagamento.importo_da_pagare
        pagamento.pagato = True
        pagamento.save()  # Il signal fa tutto
        pagamento.delete()  # Dopo il save (signal)

    messages.success(request, f"Pagamento di {pagamento.dipendente.nome} {pagamento.dipendente.cognome} segnato come pagato.")

    query_params = {
        'q': request.POST.get('q') or request.GET.get('q', ''),
        'mese': request.POST.get('mese') or request.GET.get('mese', ''),
        'anno': request.POST.get('anno') or request.GET.get('anno', ''),
        'societa': request.POST.get('societa') or request.GET.get('societa', ''),
        'stato': request.POST.get('stato') or request.GET.get('stato', ''),
        'piva_iban': request.POST.get('piva_iban') or request.GET.get('piva_iban', ''),
        'tipo_contratto': request.POST.get('tipo_contratto') or request.GET.get('tipo_contratto', ''),
        'tipo_pagamento': request.POST.get('tipo_pagamento') or request.GET.get('tipo_pagamento', ''),
        'page': request.POST.get('page') or request.GET.get('page', '1'),
    }
    base_url = reverse('dipendenti_da_pagare')
    url = f"{base_url}?{urlencode(query_params)}"
    return redirect(url)



@login_required
@require_POST
def segna_selezionati_pagati(request):
    pagamento_ids = request.POST.getlist('pagamento_ids')

    query_params = {
        'q': request.POST.get('q') or request.GET.get('q', ''),
        'mese': request.POST.get('mese') or request.GET.get('mese', ''),
        'anno': request.POST.get('anno') or request.GET.get('anno', ''),
        'societa': request.POST.get('societa') or request.GET.get('societa', ''),
        'stato': request.POST.get('stato') or request.GET.get('stato', ''),
        'piva_iban': request.POST.get('piva_iban') or request.GET.get('piva_iban', ''),
        'tipo_contratto': request.POST.get('tipo_contratto') or request.GET.get('tipo_contratto', ''),
        'tipo_pagamento': request.POST.get('tipo_pagamento') or request.GET.get('tipo_pagamento', ''),
        'page': request.POST.get('page') or request.GET.get('page', '1'),
    }

    if pagamento_ids:
        pagamenti = DipendentiDaPagare.objects.filter(pk__in=pagamento_ids)
        with transaction.atomic():
            for pagamento in pagamenti:
                pagamento.importo_pagato = pagamento.importo_da_pagare
                pagamento.pagato = True
                pagamento.save()  # Il signal fa tutto
                pagamento.delete()
        messages.success(request, f"{pagamenti.count()} pagamenti segnati come pagati.")
    else:
        messages.warning(request, "Nessun pagamento selezionato.")

    base_url = reverse("dipendenti_da_pagare")
    url = f"{base_url}?{urlencode(query_params)}"
    return redirect(url)




@require_POST
@login_required
def aggiorna_pagamenti(request):
    pagamento_ids = request.POST.getlist('pagamento_ids')
    importo_keys = [key for key in request.POST.keys() if key.startswith('importo_pagato_')]
    importo_pks = [key.replace('importo_pagato_', '') for key in importo_keys]

    pagamenti = DipendentiDaPagare.objects.filter(pk__in=importo_pks)

    azione = request.POST.get("azione")

    query_params = {
        'q': request.POST.get('q') or request.GET.get('q', ''),
        'mese': request.POST.get('mese') or request.GET.get('mese', ''),
        'anno': request.POST.get('anno') or request.GET.get('anno', ''),
        'societa': request.POST.get('societa') or request.GET.get('societa', ''),
        'stato': request.POST.get('stato') or request.GET.get('stato', ''),
        'piva_iban': request.POST.get('piva_iban') or request.GET.get('piva_iban', ''),
        'tipo_contratto': request.POST.get('tipo_contratto') or request.GET.get('tipo_contratto', ''),
        'tipo_pagamento': request.POST.get('tipo_pagamento') or request.GET.get('tipo_pagamento', ''),
        'page': request.POST.get('page') or request.GET.get('page', '1'),
    }

    with transaction.atomic():
        if azione == "elimina":
            pagamenti_da_eliminare = DipendentiDaPagare.objects.filter(pk__in=pagamento_ids)
            for pagamento in pagamenti_da_eliminare:
                busta_paga = BustaPagaPDF.objects.filter(
                    dipendente=pagamento.dipendente,
                    societa=pagamento.societa,
                    mese=pagamento.mese,
                    anno=pagamento.anno
                ).first()

                if busta_paga:
                    if busta_paga.file_pdf and os.path.isfile(busta_paga.file_pdf.path):
                        os.remove(busta_paga.file_pdf.path)
                    busta_paga.delete()

                pagamento.delete()

            messages.success(request, "Pagamenti selezionati e PDF associati eliminati correttamente.")
        else:
            for pagamento in pagamenti:
                pk_str = str(pagamento.pk)
                importo_key = f'importo_pagato_{pk_str}'
                try:
                    nuovo_importo = float(request.POST.get(importo_key, pagamento.importo_pagato))
                except (ValueError, TypeError):
                    nuovo_importo = pagamento.importo_pagato

                pagamento.importo_pagato = nuovo_importo

                if pk_str in pagamento_ids:
                    busta_paga = BustaPagaPDF.objects.filter(
                        dipendente=pagamento.dipendente,
                        societa=pagamento.societa,
                        mese=pagamento.mese,
                        anno=pagamento.anno
                    ).first()

                    StoricoPagamento.objects.create(
                        dipendente=pagamento.dipendente,
                        mese=pagamento.mese,
                        anno=pagamento.anno,
                        importo=pagamento.importo_da_pagare,
                        importo_pagato=pagamento.importo_pagato,
                        busta_paga_pdf=busta_paga,
                    )
                    pagamento.delete()
                else:
                    pagamento.save()
            messages.success(request, "Pagamenti aggiornati correttamente.")

    base_url = reverse("dipendenti_da_pagare")
    url = f"{base_url}?{urlencode(query_params)}"
    return redirect(url)



@login_required
@require_POST
def importa_pagamento_pdf_view(request):
    files_pdf = request.FILES.getlist('file_pdf')  # getlist per upload multiplo
    if not files_pdf:
        messages.error(request, "Nessun file PDF selezionato.")
        return redirect('dipendenti_da_pagare')

    risultati = importa_pagamenti_multipli_da_pdf(files_pdf)

    # Mostra messaggi per ogni risultato
    for res in risultati:
        if res['success']:
            messages.success(request, f"{res['file']}: {res['message']}")
        else:
            messages.error(request, f"{res['file']}: {res['message']}")

    return redirect('dipendenti_da_pagare')





from django.contrib.auth.decorators import login_required
from django.db.models import Q, Sum
from django.core.paginator import Paginator
from django.shortcuts import render
from django.utils.dateparse import parse_date
from django.urls import reverse
from urllib.parse import urlencode, urljoin

from .models import StoricoPagamento, Societa, TipoPagamento


@login_required
def storico_pagamenti(request):
    BASE_URL_PDF = "http://127.0.0.1/media/"

    query = request.GET.get('q', '').strip()
    mese = request.GET.get('mese')
    anno = request.GET.get('anno')
    societa_id = request.GET.get('societa')
    tipo_pagamento_id = request.GET.get("tipo_pagamento")
    tipo_contratto = request.GET.get("tipo_contratto")
    data_da = request.GET.get('data_da')
    data_a = request.GET.get('data_a')

    # ➕ Costruzione query string per mantenere i filtri attivi durante la paginazione
    filters = {k: v for k, v in request.GET.items() if k != 'page'}
    filters_query = urlencode(filters)

    pagamenti = StoricoPagamento.objects.select_related('dipendente', 'societa').all()

    # 🔍 Filtro ricerca libera
    if query:
        parole = query.strip().split()
        for parola in parole:
            pagamenti = pagamenti.filter(
                Q(dipendente__nome__icontains=parola) |
                Q(dipendente__cognome__icontains=parola) |
                Q(dipendente__codice_fiscale__icontains=parola)
            )

    # 📅 Filtro mese
    if mese:
        try:
            mese_int = int(mese)
            pagamenti = pagamenti.filter(mese=mese_int)
        except ValueError:
            pass

    # 📅 Filtro anno
    if anno:
        try:
            anno_int = int(anno)
            pagamenti = pagamenti.filter(anno=anno_int)
        except ValueError:
            pass

    # 🏢 Filtro società
    if societa_id:
        try:
            societa_id_int = int(societa_id)
            pagamenti = pagamenti.filter(societa__id=societa_id_int)
        except ValueError:
            pass

    # 🏢 Filtro tipo contratto
    if tipo_contratto:
        if tipo_contratto == "senza":
            pagamenti = pagamenti.filter(dipendente__tipo_contratto__isnull=True)
        else:
            pagamenti = pagamenti.filter(dipendente__tipo_contratto__nome=tipo_contratto)

    # 💰 Filtro tipo pagamento
    if tipo_pagamento_id:
        pagamenti = pagamenti.filter(tipo_pagamento_id=tipo_pagamento_id)

    # 📅 Filtro range date pagamento (data_da e data_a)
    if data_da:
        data_da_parsed = parse_date(data_da)
        if data_da_parsed:
            pagamenti = pagamenti.filter(data_pagamento__gte=data_da_parsed)
    if data_a:
        data_a_parsed = parse_date(data_a)
        if data_a_parsed:
            pagamenti = pagamenti.filter(data_pagamento__lte=data_a_parsed)

    # 🔢 Calcolo totale dinamico DOPO i filtri
    totale_pagato = pagamenti.aggregate(Sum('importo_pagato'))['importo_pagato__sum'] or 0

    # 📋 Ordinamento
    pagamenti = pagamenti.order_by('-anno', '-mese', '-data_pagamento')

    # 📄 Paginazione
    paginator = Paginator(pagamenti, 20)
    page_number = request.GET.get("page")
    page_obj = paginator.get_page(page_number)

    # 📎 Costruzione URL per le buste paga
    for pagamento in page_obj:
        if pagamento.busta_paga_pdf and pagamento.busta_paga_pdf.file_pdf:
            pagamento.busta_paga_singola = urljoin(BASE_URL_PDF, pagamento.busta_paga_pdf.file_pdf.name)
        else:
            pagamento.busta_paga_singola = None

    # 📆 Filtri selezione
    mesi = [
        (1, "Gennaio"), (2, "Febbraio"), (3, "Marzo"), (4, "Aprile"),
        (5, "Maggio"), (6, "Giugno"), (7, "Luglio"), (8, "Agosto"),
        (9, "Settembre"), (10, "Ottobre"), (11, "Novembre"), (12, "Dicembre")
    ]
    anni_disponibili = StoricoPagamento.objects.values_list('anno', flat=True).distinct().order_by('-anno')
    societa = Societa.objects.all()
    tipi_pagamento = TipoPagamento.objects.all()

    # 📦 Context per template
    context = {
        'pagamenti': page_obj,
        'query': query,
        'page_obj': page_obj,
        'filters_query': filters_query,  # ✅ Per mantenere filtri durante paginazione
        'mesi': mesi,
        'anni_disponibili': anni_disponibili,
        'societa': societa,
        'tipi_pagamento': tipi_pagamento,
        'tipo_pagamento': tipo_pagamento_id,
        'tipo_contratto': tipo_contratto,
        'totale_pagato': totale_pagato,
        'data_da': data_da,
        'data_a': data_a,
    }

    return render(request, 'CORE/storico_pagamenti.html', context)




@login_required
@receiver(post_save, sender=DipendentiDaPagare)
def crea_aggiorna_storico_pagamento(sender, instance, **kwargs):
    if instance.pagato:
        # Controlla se esiste già un pagamento identico
        esiste = StoricoPagamento.objects.filter(
            dipendente=instance.dipendente,
            societa=instance.societa,
            mese=instance.mese,
            anno=instance.anno,
            tipo_pagamento=instance.tipo_pagamento
        ).exists()

        if esiste:
            print(f"⚠️ ATTENZIONE: Esiste già un pagamento per {instance.dipendente} - {instance.mese}/{instance.anno} ({instance.tipo_pagamento})")
            return  # esce senza creare

        # Se non esiste, crea nuovo StoricoPagamento
        obj = StoricoPagamento.objects.create(
            dipendente=instance.dipendente,
            societa=instance.societa,
            mese=instance.mese,
            anno=instance.anno,
            tipo_pagamento=instance.tipo_pagamento,
            importo_pagato=instance.importo_pagato,
            data_pagamento=now().date(),
            busta_paga_pdf=instance.busta_paga_pdf,
            note_storico_pagamenti=instance.note_da_pagare or '',
        )

        print(f"✅ Nuovo StoricoPagamento creato: id={obj.id}, dipendente={obj.dipendente}, tipo={obj.tipo_pagamento}")

    else:
        # Elimina solo se presente per la stessa combinazione
        StoricoPagamento.objects.filter(
            dipendente=instance.dipendente,
            societa=instance.societa,
            mese=instance.mese,
            anno=instance.anno,
            tipo_pagamento=instance.tipo_pagamento
        ).delete()
        print(f"🗑️ Pagamento rimosso per {instance.dipendente} - {instance.mese}/{instance.anno} ({instance.tipo_pagamento})")


def ripristina_pagamenti_by_ids(storico_ids):
    pagamenti_storico = StoricoPagamento.objects.filter(pk__in=storico_ids)
    count = pagamenti_storico.count()

    with transaction.atomic():
        for storico in pagamenti_storico:
            DipendentiDaPagare.objects.update_or_create(
                dipendente=storico.dipendente,
                societa=storico.societa,
                mese=storico.mese,
                anno=storico.anno,
                tipo_pagamento=storico.tipo_pagamento,
                defaults={
                    'busta_paga_pdf': storico.busta_paga_pdf,
                    'importo_da_pagare': storico.importo_pagato or Decimal('0.00'),
                    'importo_pagato': Decimal('0.00'),
                    'pagato': False,
                    'da_non_pagare': False,
                    'note_da_pagare': storico.note_storico_pagamenti or '',
                }
            )
            storico.delete()
    return count

@login_required
@require_POST
def ripristina_pagamento(request, storico_id):
    count = ripristina_pagamenti_by_ids([storico_id])
    messages.success(request, "Pagamento ripristinato correttamente.")
    # Redirect dove vuoi, es. lista storico
    return redirect(reverse('dipendenti_da_pagare'))


@login_required
@require_POST
def ripristina_selezionati_pagamenti(request):
    storico_ids = request.POST.getlist('storico_pagamento_ids')

    # parametri filtro per redirect
    query_params = {
        'q': request.POST.get('q') or request.GET.get('q', ''),
        'mese': request.POST.get('mese') or request.GET.get('mese', ''),
        'anno': request.POST.get('anno') or request.GET.get('anno', ''),
        'societa': request.POST.get('societa') or request.GET.get('societa', ''),
        'stato': request.POST.get('stato') or request.GET.get('stato', ''),
        'piva_iban': request.POST.get('piva_iban') or request.GET.get('piva_iban', ''),
        'tipo_contratto': request.POST.get('tipo_contratto') or request.GET.get('tipo_contratto', ''),
        'tipo_pagamento': request.POST.get('tipo_pagamento') or request.GET.get('tipo_pagamento', ''),
        'page': request.POST.get('page') or request.GET.get('page', '1'),
    }

    if storico_ids:
        count = ripristina_pagamenti_by_ids(storico_ids)
        messages.success(request, f"{count} pagamento(i) ripristinato(i) nella lista 'Da pagare'.")
    else:
        messages.warning(request, "Nessun pagamento selezionato.")

    base_url = reverse("dipendenti_da_pagare")
    url = f"{base_url}?{urlencode(query_params)}"
    return redirect(url)




@login_required
def export_storico_pagamenti_excel(request):
    query = request.GET.get('q', '').strip()
    mese = request.GET.get('mese')
    anno = request.GET.get('anno')
    societa = request.GET.get('societa')
    tipo_pagamento = request.GET.get('tipo_pagamento')

    pagamenti = StoricoPagamento.objects.select_related("dipendente", "societa", "tipo_pagamento").all()

    if query:
        pagamenti = pagamenti.filter(
            Q(dipendente__nome__icontains=query) |
            Q(dipendente__cognome__icontains=query)
        )

    if mese:
        pagamenti = pagamenti.filter(mese=int(mese))
    if anno:
        pagamenti = pagamenti.filter(anno=int(anno))
    if societa:
        pagamenti = pagamenti.filter(societa_id=int(societa))

    file_excel_io = esporta_storico_pagamenti_excel(pagamenti)  # BytesIO

    now = datetime.now().strftime("%d-%m-%Y_%H:%M")
    filename = f"storico_pagamenti_{now}.xlsx"

    response = HttpResponse(
        file_excel_io.getvalue(),  # <-- qui prendi i bytes dal BytesIO
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )
    response['Content-Disposition'] = f'attachment; filename="{filename}"'
    return response







@login_required
def importa_buste_paga_per_societa(request):
    if request.method == 'POST' and request.FILES.get('pdf_file'):
        uploaded_pdf = request.FILES['pdf_file']

        with tempfile.TemporaryDirectory() as temp_dir:
            # Salvo temporaneamente il PDF multipagina
            temp_pdf_path = os.path.join(temp_dir, 'buste_paga_multipagina.pdf')
            with open(temp_pdf_path, 'wb') as f:
                for chunk in uploaded_pdf.chunks():
                    f.write(chunk)

            # Scompongo il PDF in singoli PDF per codice fiscale
            scomponi_pdf_per_codice_fiscale(temp_pdf_path, temp_dir)

            for filename in os.listdir(temp_dir):
                if filename.endswith('.pdf'):
                    file_path = os.path.join(temp_dir, filename)
                    print(f"File creato: {filename}")
                    reader = PyPDF2.PdfReader(file_path)
                    print(f"Pagine nel PDF: {len(reader.pages)}")

            successi = 0
            errori = 0
            scartati = []

            # Ciclo sui singoli PDF estratti
            for filename in os.listdir(temp_dir):
                if not filename.endswith('.pdf'):
                    continue

                # Salta il PDF multipagina originale
                if filename == 'buste_paga_multipagina.pdf':
                    continue

                singolo_pdf_path = os.path.join(temp_dir, filename)

                cf, netto, mese, anno, societa = estrai_dati_da_pdf(singolo_pdf_path)

                if not all([cf, netto, mese, anno, societa]):
                    errori += 1
                    scartati.append(filename)
                    continue

                cf = cf.strip().upper()

                try:
                    dipendente = Dipendente.objects.get(codice_fiscale=cf)
                except Dipendente.DoesNotExist:
                    errori += 1
                    scartati.append(filename)
                    continue

                try:
                    netto = Decimal(str(netto).replace(',', '.'))
                except (InvalidOperation, ValueError):
                    errori += 1
                    scartati.append(filename)
                    continue

                try:
                    societa_obj = Societa.objects.get(nome__iexact=societa)
                except Societa.DoesNotExist:
                    errori += 1
                    scartati.append(filename)
                    continue

                # Controllo duplicati
                if DipendentiDaPagare.objects.filter(
                    dipendente=dipendente, societa=societa_obj, mese=mese, anno=anno
                ).exists():
                    errori += 1
                    scartati.append(filename)
                    continue

                societa_nome_pulito = societa.replace(" ", "_").upper()

                filename_unique = f"{cf}_{int(mese):02d}{anno}_{societa_nome_pulito}.pdf"

                # Apro il PDF singolo come file Django per salvarlo in FileField
                
                with open(singolo_pdf_path, 'rb') as pdf_file:
                    django_file = File(pdf_file, name=filename_unique)

                    busta_paga, created = BustaPagaPDF.objects.get_or_create(
                        dipendente=dipendente,
                        societa=societa_obj,
                        mese=mese,
                        anno=anno,
                        defaults={'file_pdf': django_file}
                    )

                    if not created:
                        # Se il file è cambiato, aggiorna il file_pdf (opzionale)
                        if busta_paga.file_pdf.name != django_file.name:
                            busta_paga.file_pdf = django_file
                            busta_paga.save()

                DipendentiDaPagare.objects.create(
                    dipendente=dipendente,
                    societa=societa_obj,
                    mese=mese,
                    anno=anno,
                    importo_da_pagare=netto,
                    importo_pagato=0,
                    pagato=False,
                    busta_paga_pdf=busta_paga,
                    data_inizio_debito=date(anno, mese, 1)
                )

                successi += 1

            messages.success(
                request,
                f"✅ {successi} buste importate correttamente. ❌ {errori} file scartati."
            )
            if scartati:
                messages.warning(
                    request,
                    f"I seguenti file sono stati scartati: {', '.join(scartati)}"
                )

        return redirect('importa_buste_paga_per_societa')

    return render(request, 'core/importa_buste_paga_per_societa.html')





@login_required
def importa_buste_paga(request):
    if request.method == "POST" and request.FILES.getlist("pdf_files"):

        for uploaded_file in request.FILES.getlist("pdf_files"):
            cf, netto, mese, anno, societa = estrai_dati_da_pdf(uploaded_file)
            uploaded_file.seek(0)

            if not all([cf, netto, mese, anno, societa]):
                messages.error(request, f"Dati mancanti o incompleti nel file '{uploaded_file.name}'.")
                continue

            cf = cf.strip().upper()

            try:
                dipendente = Dipendente.objects.get(codice_fiscale=cf)
            except Dipendente.DoesNotExist:
                messages.error(request, f"Nessun dipendente trovato con codice fiscale '{cf}'.")
                continue

            try:
                netto = Decimal(str(netto).replace(',', '.'))
            except (InvalidOperation, ValueError):
                messages.error(request, f"Importo netto non valido '{netto}' nel file '{uploaded_file.name}'.")
                continue

            try:
                societa_obj = Societa.objects.get(nome__iexact=societa)
            except Societa.DoesNotExist:
                messages.error(request, f"Società '{societa}' non trovata nel database.")
                continue

            # Controlla se esiste già un pagamento per questo dipendente/società/mese/anno
            if DipendentiDaPagare.objects.filter(
                dipendente=dipendente, societa=societa_obj, mese=mese, anno=anno
            ).exists():
                messages.warning(
                    request,
                    f"Pagamento già presente per {dipendente} presso {societa_obj} al {mese}/{anno}."
                )
                continue

            societa_nome_pulito = societa.replace(" ", "_").upper()

            filename_unique = f"{cf}_{int(mese):02d}{anno}_{societa_nome_pulito}.pdf"

            file_content = uploaded_file.read()
            django_file = ContentFile(file_content, name=filename_unique)
            
            # Usa get_or_create per evitare duplicati di BustaPagaPDF

            busta_paga, created = BustaPagaPDF.objects.get_or_create(
                dipendente=dipendente,
                societa=societa_obj,
                mese=mese,
                anno=anno,
                defaults={'file_pdf': django_file}
            )

            if not created:
                if busta_paga.file_pdf:
                    busta_paga.file_pdf.delete(save=False)
                # Se il file è cambiato, aggiornalo
                busta_paga.file_pdf.save(filename_unique, django_file, save=True)

            else:
                pass


            # Crea il record DipendentiDaPagare collegato alla busta paga
            DipendentiDaPagare.objects.create(
                dipendente=dipendente,
                societa=societa_obj,
                mese=mese,
                anno=anno,
                importo_da_pagare=netto,
                importo_pagato=0,
                pagato=False,
                busta_paga_pdf=busta_paga,
                data_inizio_debito=date(anno, mese, 1)
            )

            messages.success(
                request,
                f"Credito creato per {dipendente} presso {societa_obj} - {mese}/{anno} - {netto} €"
            )

        return redirect("importa_buste_paga")

    societa_list = Societa.objects.all()
    tipi_pagamento = TipoPagamento.objects.all()
    


    return render(request, "CORE/importa_buste_paga.html", {
        "societa_list": societa_list,
         "tipi_pagamento": tipi_pagamento,
    })

@login_required
def aggiungi_manualmente_da_pagare(request):

    societa_list = Societa.objects.all().order_by('nome')
    tipi_pagamento = TipoPagamento.objects.all().order_by('nome')

    if request.method == "POST":
        codice_fiscale = request.POST.get("codice_fiscale", "").strip()
        mese = request.POST.get("mese")
        anno = request.POST.get("anno")
        importo = request.POST.get("importo")
        societa_id = request.POST.get("societa")
        mesi_ricorrenza = request.POST.get("mesi_ricorrenza", "1")
        tipo_pagamento_id = request.POST.get("tipo_pagamento")
        note = request.POST.get("note", "").strip()

        try:
            dipendente = Dipendente.objects.get(codice_fiscale__iexact=codice_fiscale)
        except Dipendente.DoesNotExist:
            messages.error(request, "Attenzione: Nessun dipendente trovato con questo codice fiscale.")
            return render(request, "CORE/dipendenti_da_pagarea.html", {
                "societa_list": societa_list,
                "tipi_pagamento": tipi_pagamento,
            })

        societa = None
        if societa_id:
            try:
                societa = Societa.objects.get(pk=societa_id)
            except Societa.DoesNotExist:
                messages.error(request, "Società selezionata non valida.")
                return render(request, "CORE/dipendenti_da_pagare.html", {
                    "societa_list": societa_list,
                    "tipi_pagamento": tipi_pagamento,
                })

        try:
            mese = int(mese)
            anno = int(anno)
            importo = Decimal(importo)
            mesi_ricorrenza = int(mesi_ricorrenza)
            if mesi_ricorrenza < 1:
                mesi_ricorrenza = 1
        except (ValueError, InvalidOperation):
            messages.error(request, "Errore: mese, anno, importo o mesi ricorrenza non validi.")
            return render(request, "CORE/dipendenti_da_pagare.html", {
                "societa_list": societa_list,
                "tipi_pagamento": tipi_pagamento,
            })

        tipo_pagamento = None
        if tipo_pagamento_id:
            try:
                tipo_pagamento = TipoPagamento.objects.get(pk=tipo_pagamento_id)
            except TipoPagamento.DoesNotExist:
                messages.error(request, "Tipo pagamento selezionato non valido.")
                return render(request, "CORE/dipendenti_da_pagare.html", {
                    "societa_list": societa_list,
                    "tipi_pagamento": tipi_pagamento,
                })
        else:
            try:
                tipo_pagamento = TipoPagamento.objects.get(codice='ORD')
            except TipoPagamento.DoesNotExist:
                tipo_pagamento = None

        data_inizio = date(anno, mese, 1)

        successi = 0
        duplicati = 0

        for i in range(mesi_ricorrenza):
            data_corrente = data_inizio + relativedelta(months=i)
            mese_corrente = data_corrente.month
            anno_corrente = data_corrente.year

            nuova_voce, created = DipendentiDaPagare.objects.get_or_create(
                dipendente=dipendente,
                mese=mese_corrente,
                anno=anno_corrente,
                societa=societa,
                tipo_pagamento=tipo_pagamento,
                defaults={
                    'importo_da_pagare': importo,
                    'importo_pagato': Decimal('0.00'),
                    'pagato': False,
                    'data_inizio_debito': data_corrente,
                    'note_da_pagare': note,
                }
            )

            if created:
                successi += 1
                messages.success(request, f"Credito di {dipendente} per {societa} creato con successo. - {mese_corrente}/{anno_corrente} - {importo} €")
            else:
                duplicati += 1
                messages.warning(request, f"Pagamento già presente da {societa} per {dipendente} al {mese_corrente}/{anno_corrente}")

        return redirect("dipendenti_da_pagare")

    # Se non è POST, meglio reindirizzare o renderizzare la pagina con context
    return redirect("dipendenti_da_pagare")









def dipendente_detail(request, pk):
    dipendente = get_object_or_404(Dipendente, pk=pk)

    if request.method == 'POST':
        form = DipendenteForm(request.POST, instance=dipendente)
        if form.is_valid():
            form.save()
            return redirect('dipendenti_list')  # Redirect alla lista dipendenti dopo il salvataggio
    else:
        form = DipendenteForm(instance=dipendente)

    return render(request, 'core/dipendente_detail.html', {
        'form': form,
        'dipendente': dipendente
    })

    
@login_required
def dipendenti_elimina_massa(request):
    if request.method == 'POST':
        ids = request.POST.getlist('dipendenti_ids')  # questo deve corrispondere al name nel form
        if not ids:
            messages.warning(request, "Nessun dipendente selezionato.")
            return redirect('dipendenti_list')

        Dipendente.objects.filter(id__in=ids).delete()
        messages.success(request, f"Eliminati {len(ids)} dipendenti.")
        return redirect('dipendenti_list')

    return redirect('core/dipendenti_list')

@login_required
@require_POST
def importa_pagamenti_excel_view(request):
    file_excel = request.FILES.get('file_excel')
    if not file_excel:
        messages.error(request, "Nessun file Excel caricato.")
        return redirect('storico_pagamenti')

    try:
        report = importa_pagamenti_excel(file_excel)  # Passa SOLO il file, non l'intero request

        # Somma importati (storico + da pagare)
        importati = report.get('inseriti_sp', 0) + report.get('inseriti_dap', 0)
        if importati > 0:
            messages.success(request, f"Importati {importati} pagamenti correttamente.")

        # Segnala dipendenti non trovati
        if report.get('non_trovati'):
            non_trovati = ', '.join(report['non_trovati'])
            messages.warning(request, f"Dipendenti non trovati in anagrafica: {non_trovati}.")

        # Segnala errori
        if report.get('errori'):
            errors = '; '.join(report['errori'])
            messages.error(request, f"Errori riscontrati durante l'importazione: {errors}")

    except Exception as e:
        messages.error(request, f"Errore durante l'importazione: {str(e)}")

    return redirect('storico_pagamenti')



@require_POST
@login_required
def modifica_nota_dap(request):
    id_ = request.POST.get("id")
    nota = request.POST.get("nota", "").strip()
    obj = get_object_or_404(DipendentiDaPagare, id=id_)
    obj.note_da_pagare = nota
    obj.save()
    return redirect(request.META.get("HTTP_REFERER", "dipendenti_da_pagare"))

@require_POST
@login_required
def modifica_nota_sp(request):
    id_ = request.POST.get("id")
    nota = request.POST.get("nota", "").strip()
    obj = get_object_or_404(StoricoPagamento, id=id_)
    obj.note_storico_pagamenti = nota
    obj.save()
    return redirect(request.META.get("HTTP_REFERER", "storico_pagamenti"))