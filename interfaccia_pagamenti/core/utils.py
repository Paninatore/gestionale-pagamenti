from django.shortcuts import render, get_object_or_404, redirect
from django.db.models import Q, F, Value
from django.db.models.functions import Concat
from django.db import transaction
from .models import Dipendente, DipendentiDaPagare, StatoDipendente, IBAN, StoricoPagamento, Societa, TipoContratto, TipoPagamento
from .forms import DipendenteForm
from django.views.decorators.http import require_POST
from django.contrib.auth.decorators import login_required
from django.conf import settings
from io import BytesIO
import datetime
import pdfplumber
import re
import os
from PyPDF2 import PdfReader
import PyPDF2
import fitz
import difflib
from difflib import SequenceMatcher
import openpyxl
import xml.etree.ElementTree as ET
from django.http import HttpResponse
from datetime import datetime, date
from django.contrib import messages
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Border, Side
from openpyxl.utils import get_column_letter
from decimal import Decimal, InvalidOperation


MESI = {
    "gennaio": 1, "febbraio": 2, "marzo": 3, "aprile": 4, "maggio": 5, "giugno": 6,
    "luglio": 7, "agosto": 8, "settembre": 9, "ottobre": 10, "novembre": 11, "dicembre": 12
}

LISTA_SOCIETA = [
    "cofase", "ares", "edilmio", "ares", "psb", "psb srl", "psb c", "rentalise", "jirama", "cogiga", "finlise", "coform", "rise"
]

###############################################################################################################
###############################################################################################################
############################## SCOMPOSIZIONE PDF CONTENENTI PIU' BUSTE PAGA ###################################
###############################################################################################################
###############################################################################################################


def scomponi_pdf_per_codice_fiscale(pdf_path, output_folder, log_callback=print):
    cf_valido = re.compile(r'^[A-Z]{6}\d{2}[A-EHLMPR-T]\d{2}[A-Z]\d{3}[A-Z]$')

    with open(pdf_path, "rb") as file:
        reader = PyPDF2.PdfReader(file)

        writer_corrente = None
        cf_corrente = None

        def salva_pdf(cf, writer):
            if cf and writer and len(writer.pages) > 0:
                output_pdf_path = os.path.join(output_folder, f"{cf}.pdf")
                with open(output_pdf_path, "wb") as out:
                    writer.write(out)
                log_callback(f"Creato file per {cf}: {output_pdf_path}")

        for i, page in enumerate(reader.pages, start=1):
            text = page.extract_text() or ""
            text_upper = text.upper()

            # Cerca CF nella pagina
            possibili_cfs = re.findall(r'\b[A-Z0-9]{16}\b', text_upper)
            found_cfs = [x for x in possibili_cfs if cf_valido.match(x)]

            if not found_cfs:
                # Nessun CF valido in questa pagina, non aggiungere a nessun writer
                log_callback(f"Pagina {i} senza CF valido, saltata.")
                continue

            nuovo_cf = found_cfs[0]

            if nuovo_cf != cf_corrente:
                # Salva PDF precedente prima di aprirne uno nuovo
                salva_pdf(cf_corrente, writer_corrente)
                cf_corrente = nuovo_cf
                writer_corrente = PyPDF2.PdfWriter()

            writer_corrente.add_page(page)

        # Salva l'ultimo PDF rimasto aperto
        salva_pdf(cf_corrente, writer_corrente)

    return True




#########################################################################################
#########################################################################################
##################### ESTRAZIONE DATI DA PDF CEDOLINO ###################################
#########################################################################################
#########################################################################################


def estrai_testo_da_pdf(file_pdf):
    testo = ""
    with pdfplumber.open(file_pdf) as pdf:
        for pagina in pdf.pages:
            testo += pagina.extract_text() + "\n"
    return testo

def trova_codice_fiscale(testo):
    pattern_cf = r'\b([A-Z0-9]{16})\b'
    risultati = re.findall(pattern_cf, testo.upper())
    return risultati[0] if risultati else None

def trova_importo_netto(testo):
    righe = testo.splitlines()

    # === PRIMA STRATEGIA: match fuzzy su "netto" (tua logica originale) ===
    for riga in righe:
        parole = riga.split()
        for i in range(len(parole) - 1):
            finestra = ''.join(parole[i:i+3]).lower()
            if difflib.SequenceMatcher(None, finestra, "netto").ratio() > 0.75:
                match = re.search(r'(\d{1,3}(?:[\.,]\d{3})*[\.,]\d{2})', riga)
                if match:
                    raw = match.group(1).replace('.', '').replace(',', '.')
                    return float(raw)

    # === SECONDA STRATEGIA: numero con simbolo € ===
    pattern_euro_post = re.compile(r'(\d{1,3}(?:[\.,]\d{3})*[\.,]\d{2})\s*€')
    match = pattern_euro_post.search(testo)
    if match:
        raw = match.group(1).replace('.', '').replace(',', '.')
        return float(raw)

    # === TERZA STRATEGIA: "netto corrisposto" seguito da valore sulla riga dopo ===
    for idx, riga in enumerate(righe):
        riga_bassa = riga.lower()
        if "netto corrisposto" in riga_bassa or ("netto" in riga_bassa and "corrisposto" in riga_bassa):
            if idx + 1 < len(righe):
                riga_successiva = righe[idx + 1]
                matches = re.findall(r'(\d{1,3}(?:[\.,]\d{3})*[\.,]\d{2})', riga_successiva)
                if matches:
                    numeri = [float(m.replace('.', '').replace(',', '.')) for m in matches]
                    return max(numeri)

    return None

def trova_periodo_di_riferimento(testo):
    testo_lower = testo.lower()
    for nome_mese, numero_mese in MESI.items():
        pattern = rf"{nome_mese}\s+(\d{{4}})"  # es. "maggio 2024"
        match = re.search(pattern, testo_lower)
        if match:
            anno = int(match.group(1))
            return numero_mese, anno
    return None, None


def trova_societa(testo, lista_societa):
    righe = testo.lower().splitlines()
    migliori_match = []

    for societa in lista_societa:
        societa_lower = societa.lower()
        for riga in righe:
            ratio = difflib.SequenceMatcher(None, societa_lower, riga.strip().lower()).ratio()
            if societa_lower in riga:
                return societa  # match diretto, perfetto
            elif ratio > 0.7:
                migliori_match.append((ratio, societa))

    if migliori_match:
        migliori_match.sort(reverse=True)
        return migliori_match[0][1]

    return None


def estrai_dati_da_pdf(file_pdf):
    """
    Funzione principale per estrarre dati essenziali da un PDF (path o file-like).
    """
    testo = estrai_testo_da_pdf(file_pdf)
    cf = trova_codice_fiscale(testo)
    importo_netto = trova_importo_netto(testo)
    mese, anno = trova_periodo_di_riferimento(testo)
    societa = trova_societa(testo, LISTA_SOCIETA)
    return cf, importo_netto, mese, anno, societa

#########################################################################################
#########################################################################################
##################### ESTRAZIONE DA RICEVUTA DI PAGAMENTO ###############################
#########################################################################################
#########################################################################################

def importa_pagamento_da_pdf(file_pdf):
    reader = PdfReader(file_pdf)
    testo = ""
    for page in reader.pages:
        testo += page.extract_text() + "\n"

    # print("==== DEBUG: TESTO ESTRATTO DAL PDF ====")
    # print(testo)
    print("========================================")

    # --- Estrai beneficiario ---
    beneficiario = None
    for riga in testo.splitlines():
        if "beneficiario" in riga.lower():
            match = re.match(r"^(.*?)\s*beneficiario", riga, re.IGNORECASE)
            if match:
                beneficiario = match.group(1).strip()
            break
    print(f"DEBUG beneficiario trovato: {beneficiario}")
    if not beneficiario:
        return {"success": False, "error": "Beneficiario non trovato"}

    beneficiario_norm = ' '.join(beneficiario.upper().split())

    # --- Estrai mese e anno ---
    mesi_regex = r"(GENNAIO|FEBBRAIO|MARZO|APRILE|MAGGIO|GIUGNO|LUGLIO|AGOSTO|SETTEMBRE|OTTOBRE|NOVEMBRE|DICEMBRE)"
    mese_anno_match = re.search(rf"{mesi_regex}\s+(\d{{4}})", testo, re.IGNORECASE)
    if not mese_anno_match:
        return {"success": False, "error": "Mese e anno non trovati"}
    mese = mese_anno_match.group(1).upper()
    anno = int(mese_anno_match.group(2))
    mesi = {
        "GENNAIO": 1, "FEBBRAIO": 2, "MARZO": 3, "APRILE": 4,
        "MAGGIO": 5, "GIUGNO": 6, "LUGLIO": 7, "AGOSTO": 8,
        "SETTEMBRE": 9, "OTTOBRE": 10, "NOVEMBRE": 11, "DICEMBRE": 12
    }
    mese_num = mesi.get(mese)
    if not mese_num:
        return {"success": False, "error": f"Mese non riconosciuto: {mese}"}

    # --- Estrai data esito (opzionale) ---
    data_esito = None
    righe = testo.splitlines()
    for i, riga in enumerate(righe):
        if "data esito" in riga.lower():
            if i + 1 < len(righe):
                match = re.search(r"(\d{2}\.\d{2}\.\d{4})", righe[i + 1])
                if match:
                    try:
                        data_esito = datetime.strptime(match.group(1), "%d.%m.%Y").date()
                    except ValueError:
                        pass
            break

    # --- Pagamenti pendenti (match esatto) ---
    pagamenti = DipendentiDaPagare.objects.annotate(
        beneficiario_full=Concat(F('dipendente__nome'), Value(' '), F('dipendente__cognome')),
        beneficiario_full_inverso=Concat(F('dipendente__cognome'), Value(' '), F('dipendente__nome')),
    ).filter(
        Q(beneficiario_full__iexact=beneficiario_norm) |
        Q(beneficiario_full_inverso__iexact=beneficiario_norm),
        mese=mese_num,
        anno=anno,
        pagato=False
    )

    if not pagamenti.exists():
        # --- Match fuzzy ---
        def normalizza_stringa(s):
            return ' '.join(s.upper().strip().split())

        def similarita(a, b):
            return SequenceMatcher(None, a, b).ratio()

        beneficiario_clean = normalizza_stringa(beneficiario_norm)
        candidati = DipendentiDaPagare.objects.filter(
            mese=mese_num, anno=anno, pagato=False
        ).select_related("dipendente")

        pagamenti = []
        for p in candidati:
            nome1 = normalizza_stringa(f"{p.dipendente.nome} {p.dipendente.cognome}")
            nome2 = normalizza_stringa(f"{p.dipendente.cognome} {p.dipendente.nome}")
            score = max(similarita(beneficiario_clean, nome1), similarita(beneficiario_clean, nome2))
            if score >= 0.8:  # soglia modificabile
                pagamenti.append(p)

    print(f"DEBUG pagamenti trovati: {len(pagamenti)}")
    if not pagamenti:
        return {"success": False, "error": "Nessun pagamento pendente trovato per questo dipendente, mese e anno"}

    # --- Estrai importo ---
    importo = None
    for riga in righe:
        if "eur" in riga.lower() or "€" in riga:
            m = re.search(r"([\d\.]+,\d{2})", riga)
            if m:
                importo_raw = m.group(1)
                importo = float(importo_raw.replace('.', '').replace(',', '.'))
                break

    # --- Confronto per importo ---
    if importo is not None:
        pagamento = next((p for p in pagamenti if p.importo_da_pagare == importo), None)
        if pagamento:
            pagamento.importo_pagato = pagamento.importo_da_pagare
            pagamento.pagato = True
            if data_esito:
                pagamento.data_pagamento = data_esito
            pagamento.save()
            pagamento.delete()
            return {
                "success": True,
                "message": f"Pagamento di {beneficiario_norm} confermato per importo {importo}."
            }
        else:
            return {
                "success": False,
                "error": f"Nessun pagamento con importo {importo} trovato."
            }

    # --- Fallback: prendi il primo pagamento compatibile ---
    pagamento = pagamenti[0]
    pagamento.importo_pagato = pagamento.importo_da_pagare
    pagamento.pagato = True
    if data_esito:
        pagamento.data_pagamento = data_esito
    pagamento.save()
    pagamento.delete()
    return {
        "success": True,
        "message": f"Pagamento di {beneficiario_norm} confermato (importo non estratto dal PDF)."
    }



def importa_pagamenti_multipli_da_pdf(lista_file_pdf):
    risultati = []
    for file_pdf in lista_file_pdf:
        print(f"=== Elaborazione file: {getattr(file_pdf, 'name', str(file_pdf))} ===")
        risultato = importa_pagamento_da_pdf(file_pdf)
        risultati.append({
            "file": getattr(file_pdf, "name", str(file_pdf)),
            "success": risultato.get("success", False),
            "message": risultato.get("message") or risultato.get("error")
        })
    return risultati



#########################################################################################
#########################################################################################
############################## COMANDI PER DIPENDENTE ###################################
#########################################################################################
#########################################################################################

@login_required
@require_POST
def dipendente_create(request):
    form = DipendenteForm(request.POST)
    if form.is_valid():
        form.save()
    return redirect('dipendenti_list')


@login_required
@require_POST
def dipendente_update(request, pk):
    dipendente = get_object_or_404(Dipendente, pk=pk)
    if request.method == 'POST':
        form = DipendenteForm(request.POST, instance=dipendente)
        if form.is_valid():
            form.save()
            messages.success(request, "Dipendente aggiornato con successo.")
            return redirect('dipendenti_list')
        else:
            modifica_forms = {dipendente.pk: form}
            return render(request, 'core/dipendenti_list.html', {
                'dipendenti': Dipendente.objects.all(),
                'modifica_forms': modifica_forms,
                'open_edit_modal_pk': dipendente.pk,
            })
    else:
        return redirect('dipendenti_list')


@login_required
@require_POST
def dipendente_delete(request, pk):
    dipendente = get_object_or_404(Dipendente, pk=pk)
    dipendente.delete()
    return redirect('dipendenti_list')




###########################################################################
###########################################################################
############################## XML SEPA ###################################
###########################################################################
###########################################################################

@login_required
def export_sepa_xml(request):
    mese = request.GET.get('mese')
    anno = request.GET.get('anno')
    societa = request.GET.get('societa')

    dip_pagare = DipendentiDaPagare.objects.all()

    if mese:
        dip_pagare = dip_pagare.filter(mese=mese)
    if anno:
        dip_pagare = dip_pagare.filter(anno=anno)
    if societa:
        # Assumendo che il campo nel modello si chiami 'societa'
        dip_pagare = dip_pagare.filter(societa=societa)

    # Ottimizza query con select_related
    dip_pagare = dip_pagare.select_related('dipendente', 'dipendente__iban_attivo')

    # Filtra importo positivo
    dip_pagare = dip_pagare.filter(importo_da_pagare__gt=0)

    # Filtra solo dipendenti con iban_attivo non nullo
    dip_pagare = dip_pagare.filter(dipendente__iban_attivo__isnull=False)

    # Carica in lista solo quelli che hanno un IBAN valido (non vuoto)
    dip_pagare = [d for d in dip_pagare if d.dipendente.iban_attivo.iban and d.dipendente.iban_attivo.iban.strip() != ""]

    if not dip_pagare:
        messages.error(request, "Nessun pagamento valido da includere nel file SEPA.")
        return redirect('dipendenti_da_pagare')

    NS_URI = "urn:iso:std:iso:20022:tech:xsd:pain.001.001.03"
    ET.register_namespace('', NS_URI)

    def ns_tag(tag):
        return f"{{{NS_URI}}}{tag}"

    pain = ET.Element(ns_tag('Document'))
    cstmr_cdt_trf_initn = ET.SubElement(pain, ns_tag('CstmrCdtTrfInitn'))

    grp_hdr = ET.SubElement(cstmr_cdt_trf_initn, ns_tag('GrpHdr'))
    ET.SubElement(grp_hdr, ns_tag('MsgId')).text = f"PAY-{datetime.now().strftime('%Y%m%d%H%M%S')}"
    ET.SubElement(grp_hdr, ns_tag('CreDtTm')).text = datetime.now().isoformat()
    ET.SubElement(grp_hdr, ns_tag('NbOfTxs')).text = str(len(dip_pagare))

    # Somma importi con sum in Python (perché dip_pagare è lista)
    total_sum = sum(d.importo_da_pagare for d in dip_pagare)
    ET.SubElement(grp_hdr, ns_tag('CtrlSum')).text = f"{total_sum:.2f}"

    pmt_inf = ET.SubElement(cstmr_cdt_trf_initn, ns_tag('PmtInf'))
    ET.SubElement(pmt_inf, ns_tag('PmtInfId')).text = "PMTINFO1"
    ET.SubElement(pmt_inf, ns_tag('PmtMtd')).text = "TRF"

    for d in dip_pagare:
        cdt_trf_tx_inf = ET.SubElement(pmt_inf, ns_tag('CdtTrfTxInf'))

        pmt_id = ET.SubElement(cdt_trf_tx_inf, ns_tag('PmtId'))
        ET.SubElement(pmt_id, ns_tag('EndToEndId')).text = f"PAY-{d.pk}"

        amt = ET.SubElement(cdt_trf_tx_inf, ns_tag('Amt'))
        ET.SubElement(amt, ns_tag('InstdAmt'), Ccy="EUR").text = f"{d.importo_da_pagare:.2f}"

        cdtr_agt = ET.SubElement(cdt_trf_tx_inf, ns_tag('CdtrAgt'))
        fin_instn_id = ET.SubElement(cdtr_agt, ns_tag('FinInstnId'))
        ET.SubElement(fin_instn_id, ns_tag('BIC')).text = "BICDUMMY"  # Sostituisci con BIC reale

        cdtr = ET.SubElement(cdt_trf_tx_inf, ns_tag('Cdtr'))
        ET.SubElement(cdtr, ns_tag('Nm')).text = f"{d.dipendente.nome} {d.dipendente.cognome}"

        org_id = ET.SubElement(cdtr, ns_tag('OrgId'))
        othr = ET.SubElement(org_id, ns_tag('Othr'))
        ET.SubElement(othr, ns_tag('Id')).text = d.societa.nome if d.societa else "N/D"

        org_id = ET.SubElement(cdtr, ns_tag('Id'))
        org_org_id = ET.SubElement(org_id, ns_tag('OrgId'))
        org_othr = ET.SubElement(org_org_id, ns_tag('Othr'))
        ET.SubElement(org_othr, ns_tag('Id')).text = d.dipendente.p_iva or "N/D"

        cdtr_acct = ET.SubElement(cdt_trf_tx_inf, ns_tag('CdtrAcct'))
        id_ = ET.SubElement(cdtr_acct, ns_tag('Id'))
        ET.SubElement(id_, ns_tag('IBAN')).text = d.dipendente.iban_attivo.iban

        rmt_inf = ET.SubElement(cdt_trf_tx_inf, ns_tag('RmtInf'))
        ET.SubElement(rmt_inf, ns_tag('Ustrd')).text = f"Pagamento busta paga {d.mese}/{d.anno}"

    xml_str = ET.tostring(pain, encoding='utf-8', xml_declaration=True)

    filename = f"sepa_pagamenti_{datetime.now().strftime('%Y%m%d')}.xml"
    response = HttpResponse(xml_str, content_type='application/xml')
    response['Content-Disposition'] = f'attachment; filename="{filename}"'
    return response


###################################################################################################
###################################################################################################
############################## DOWNLOAD EXCEL DIPENDENTI DA PAGARE ################################
###################################################################################################
###################################################################################################


@login_required
def export_dipendenti_da_pagare_xlsx(request):
    query = request.GET.get("q", "")
    mese = request.GET.get('mese')
    anno = request.GET.get('anno')
    societa = request.GET.get('societa')
    stato = request.GET.get('stato')
    piva_iban_filter = request.GET.get("piva_iban", "").lower()
    tipo_pagamento = request.GET.get('tipo_pagamento')

    base_qs = DipendentiDaPagare.objects.select_related('dipendente', 'societa', 'tipo_pagamento').all()

    # Filtri piva_iban
    if piva_iban_filter == "iban":
        base_qs = base_qs.filter(dipendente__iban_attivo__isnull=False)
    elif piva_iban_filter == "piva":
        base_qs = base_qs.filter(dipendente__p_iva__isnull=False).exclude(dipendente__p_iva__exact="")
    elif piva_iban_filter == "entrambi":
        base_qs = base_qs.filter(
            dipendente__iban_attivo__isnull=False,
            dipendente__p_iva__isnull=False
        ).exclude(dipendente__p_iva__exact="")

    # Filtro query libera (con split parole)
    if query:
        terms = query.strip().split()
        query_filter = Q()
        for term in terms:
            query_filter |= (
                Q(dipendente__nome__icontains=term) |
                Q(dipendente__cognome__icontains=term) |
                Q(dipendente__codice_fiscale__icontains=term)
            )
        base_qs = base_qs.filter(query_filter)

    # Filtro mese, anno, società
    if mese:
        base_qs = base_qs.filter(mese=mese)
    if anno:
        base_qs = base_qs.filter(anno=anno)
    if societa:
        base_qs = base_qs.filter(societa_id=societa)

    # Filtro stato
    if stato == "non_pagato":
        base_qs = base_qs.filter(importo_pagato=0)
    elif stato == "parzialmente_pagato":
        base_qs = base_qs.filter(
            importo_pagato__gt=0,
            importo_pagato__lt=F('importo_da_pagare')
        )
    elif stato == "da_pagare":
        base_qs = base_qs.filter(
            importo_pagato__lt=F('importo_da_pagare'),
            da_non_pagare=False
        )
    elif stato == "da_non_pagare":
        base_qs = base_qs.filter(da_non_pagare=True)
    elif stato == "pagato":
        base_qs = base_qs.filter(importo_pagato__gte=F('importo_da_pagare'))
    else:
        base_qs = base_qs.exclude(importo_pagato__gte=F('importo_da_pagare'))

    # Filtro tipo_pagamento
    if tipo_pagamento:
        base_qs = base_qs.filter(tipo_pagamento_id=tipo_pagamento)

    # Ora costruisci il file excel con base_qs filtrato
    wb = Workbook()
    headers = [
        "Dipendente", "Società", "Mese", "Anno",
        "Importo da pagare (€)", "Importo pagato (€)", "Residuo (€)", "Tipo Pagamento", "Note"
    ]

    def aggiungi_foglio(nome, queryset):
        ws = wb.create_sheet(title=nome)
        ws.append(headers)
        total_residuo = 0

        for d in queryset:
            importo_da_pagare = float(d.importo_da_pagare or 0)
            importo_pagato = float(d.importo_pagato or 0)
            residuo = importo_da_pagare - importo_pagato
            tipo_pag = d.tipo_pagamento.nome if d.tipo_pagamento else "-"
            note = d.note_da_pagare or ""
            row = [
                f"{d.dipendente.nome} {d.dipendente.cognome}",
                d.societa.nome if d.societa else "-",
                d.mese,
                d.anno,
                importo_da_pagare,
                importo_pagato,
                residuo,
                tipo_pag,
                note,
            ]
            ws.append(row)
            total_residuo += residuo

        ws.append([])
        ws.append(["", "", "", "", "", "Totale Residuo (€)", total_residuo])
        last_row = ws.max_row
        ws.cell(row=last_row, column=6).font = Font(bold=True)
        ws.cell(row=last_row, column=7).font = Font(bold=True)

        border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin'),
        )
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                cell.border = border

    wb.remove(wb.active)
    aggiungi_foglio("Tutti", base_qs)
    aggiungi_foglio("Da pagare", base_qs.filter(da_non_pagare=False))
    aggiungi_foglio("Da non pagare", base_qs.filter(da_non_pagare=True))

    response = HttpResponse(
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )
    filename = f"dipendenti_da_pagare_{datetime.now().strftime('%d-%M-%Y_%H-%M')}.xlsx"
    response['Content-Disposition'] = f'attachment; filename="{filename}"'
    wb.save(response)
    return response


    
###################################################################################################
###################################################################################################
 ############################## DOWNLOAD EXCEL STORICO PAGAMENTI ###################################
###################################################################################################
###################################################################################################


def esporta_storico_pagamenti_excel(pagamenti_queryset):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Storico Pagamenti"

    intestazioni = [
        "Nome", "Cognome", "Codice Fiscale",
        "Società", "Mese", "Anno",
        "Data Pagamento", "Importo Pagato (€)", "IBAN",
        "Tipo Pagamento", "Note"
    ]
    ws.append(intestazioni)

    for pagamento in pagamenti_queryset:
        dip = pagamento.dipendente
        societa_nome = pagamento.societa.nome if pagamento.societa else ""
        iban = dip.iban_attivo.iban if dip.iban_attivo else ""
        tipo_pag = pagamento.tipo_pagamento.nome if pagamento.tipo_pagamento else ""
        note = pagamento.note_storico_pagamenti or ""
        
        ws.append([
            dip.nome,
            dip.cognome,
            dip.codice_fiscale,
            societa_nome,
            pagamento.mese,
            pagamento.anno,
            pagamento.data_pagamento.strftime('%d/%m/%Y') if pagamento.data_pagamento else "",
            float(pagamento.importo_pagato or 0),
            iban,
            tipo_pag,
            note
        ])

    # Auto-larghezza colonne
    for col in ws.columns:
        max_length = max(len(str(cell.value)) if cell.value else 0 for cell in col)
        col_letter = get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = max_length + 2

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output



###################################################################################################
###################################################################################################
############################## IMPORTAZIONI DIPENDENTI DA EXCEL ###################################
###################################################################################################
###################################################################################################

@login_required
def importa_dipendenti_excel(request):
    if request.method == 'POST' and request.FILES.get('file_excel'):
        file_excel = request.FILES['file_excel']

        try:
            wb = load_workbook(filename=file_excel, data_only=True)
            ws = wb.active

            headers = [cell.value.lower().replace(' ', '_') if cell.value else '' for cell in next(ws.iter_rows(min_row=1, max_row=1))]

            colonne_interessate = [
                'cognome', 'nome', 'stato', 'eta', 'codice_fiscale', 'telefono', 'iban', 'partita_iva',
                'email', 'sede', 'tipo_contratto_id', 'area', 'mansione', 'note', 'data_inizio_rapporto'
            ]

            mappa_colonne = {}
            for col in colonne_interessate:
                try:
                    mappa_colonne[col] = headers.index(col)
                except ValueError:
                    mappa_colonne[col] = None

            righe_importate = 0
            righe_saltate = 0
            errori = []

            def pulisci_valore(val):
                if val is None:
                    return None
                if isinstance(val, str):
                    val = val.strip()
                    if val == '':
                        return None
                return val

            def mappa_stato_excel_a_model(stato_excel):
                if not stato_excel:
                    return StatoDipendente.ATTIVO
                stato_excel = stato_excel.strip().lower()
                if stato_excel in ['attivo', 'active']:
                    return StatoDipendente.ATTIVO
                elif stato_excel in ['in attesa', 'in_attesa', 'pending']:
                    return StatoDipendente.IN_ATTESA
                elif stato_excel in ['non attivo', 'non_attivo', 'cessato', 'terminated', 'cessato/a']:
                    return StatoDipendente.NON_ATTIVO
                else:
                    return StatoDipendente.ATTIVO

            for idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
                try:
                    def valore_colonna(col_name):
                        idx_col = mappa_colonne.get(col_name)
                        if idx_col is not None and idx_col < len(row):
                            return pulisci_valore(row[idx_col])
                        return None

                    nome = valore_colonna('nome')
                    cognome = valore_colonna('cognome')
                    eta = valore_colonna('eta')
                    codice_fiscale = valore_colonna('codice_fiscale')
                    email = valore_colonna('email')
                    telefono = valore_colonna('telefono')
                    stato_raw = valore_colonna('stato')
                    p_iva = valore_colonna('partita_iva')
                    iban = valore_colonna('iban')
                    sede = valore_colonna('sede')
                    tipo_contratto_nome = valore_colonna('tipo_contratto_id')
                    area = valore_colonna('area')
                    mansione = valore_colonna('mansione')
                    note = valore_colonna('note')
                    data_validita_inizio_iban = valore_colonna('data_inizio_rapporto')

                    stato = mappa_stato_excel_a_model(stato_raw)

                    # 🔁 Associa tipo contratto tramite nome (ignora maiuscole/spazi)
                    tipo_contratto_obj = None
                    if tipo_contratto_nome:
                        tipo_contratto_nome = tipo_contratto_nome.strip().lower()
                        tipo_contratto_obj = TipoContratto.objects.filter(nome__iexact=tipo_contratto_nome).first()
                        if not tipo_contratto_obj:
                            errori.append(f"Riga {idx}: tipo contratto '{tipo_contratto_nome}' non trovato.")
                            tipo_contratto_obj = None

                    if not (nome and cognome and codice_fiscale):
                        righe_saltate += 1
                        continue

                    dip = Dipendente.objects.filter(codice_fiscale=codice_fiscale).first()
                    if dip:
                        dip.nome = nome
                        dip.cognome = cognome
                        dip.email = email
                        dip.telefono = telefono
                        dip.stato = stato
                        dip.p_iva = p_iva
                        dip.eta = eta if eta else None
                        dip.sede = sede
                        dip.tipo_contratto = tipo_contratto_obj
                        dip.area = area
                        dip.mansione = mansione
                        dip.note = note
                        dip.save()
                    else:
                        dip = Dipendente.objects.create(
                            nome=nome,
                            cognome=cognome,
                            codice_fiscale=codice_fiscale,
                            email=email,
                            telefono=telefono,
                            stato=stato,
                            p_iva=p_iva,
                            eta=eta if eta else None,
                            sede=sede,
                            tipo_contratto=tipo_contratto_obj,
                            area=area,
                            mansione=mansione,
                            note=note,
                        )

                    iban_str = str(iban).strip() if iban else ""
                    if iban_str:
                        iban_normalizzato = iban_str.replace(" ", "").upper()
                        iban_attivi = IBAN.objects.filter(dipendente=dip, data_validita_fine__isnull=True)
                        esiste_iban_uguale = any(
                            iban_normalizzato == i.iban.replace(" ", "").upper()
                            for i in iban_attivi
                        )
                        if not esiste_iban_uguale:
                            if not data_validita_inizio_iban:
                                data_validita_inizio_iban = date.today()
                            elif isinstance(data_validita_inizio_iban, str):
                                try:
                                    data_validita_inizio_iban = date.fromisoformat(data_validita_inizio_iban)
                                except Exception:
                                    data_validita_inizio_iban = date.today()
                            elif isinstance(data_validita_inizio_iban, datetime):
                                data_validita_inizio_iban = data_validita_inizio_iban.date()

                            IBAN.objects.create(
                                dipendente=dip,
                                iban=iban_str,
                                data_validita_inizio=data_validita_inizio_iban,
                                data_validita_fine=None
                            )

                    righe_importate += 1

                except Exception as e:
                    righe_saltate += 1
                    errori.append(f"Riga {idx}: {str(e)}")
                    continue

            if errori:
                log_dir = os.path.join(settings.BASE_DIR, 'logs')
                os.makedirs(log_dir, exist_ok=True)
                log_file_path = os.path.join(log_dir, 'errori_importazione.txt')
                with open(log_file_path, 'w', encoding='utf-8') as f:
                    for err in errori:
                        f.write(err + '\n')
                messages.warning(request, f"Importati {righe_importate} dipendenti. Saltate {righe_saltate} righe con errori.")
            else:
                messages.success(request, f"Tutte le {righe_importate} righe importate correttamente.")

            return redirect('dipendenti_list')

        except Exception as e:
            messages.error(request, f"Errore durante l'importazione: {str(e)}")
            return redirect('dipendenti_list')

    return render(request, 'CORE/importa_dipendenti.html')





#######################################################################################
#######################################################################################
############################## IMPORTAZIONE STORICO ###################################
#######################################################################################
#######################################################################################


def importa_pagamenti_excel(file_excel, mese_riferimento=None, anno_riferimento=None):
    MESI = {
        "GENNAIO": 1, "FEBBRAIO": 2, "MARZO": 3, "APRILE": 4, "MAGGIO": 5, "GIUGNO": 6,
        "LUGLIO": 7, "AGOSTO": 8, "SETTEMBRE": 9, "OTTOBRE": 10, "NOVEMBRE": 11, "DICEMBRE": 12
    }

    lista_societa = {
        "ARES", "COFASE", "PSB HOLDING", "COFORM", "COGIGA", "EDILMIO", "FINLISE", "JIRAMA",
        "PSB C", "PSB", "RISE", "RENTALISE", "OCCASIONALI", "P.IVA INTERNI"
    }

    lista_societa_colonne = [
    "ARES", "COFASE", "COFORM", "COGIGA", "EDILMIO", "FINLISE", "JIRAMA",
    "PSB C", "PSB", "PSB SRL", "RISE", "RENTALISE", "VIRTUS", "ARES PROGETTO GOL", "PSB PROGETTO GOL", "PSB C PROGETTO GOL" , "VARIE" , "PSB PROGETTO GOL EDUCART", "GAGLIOTTI"
]

    TIPO_PAGAMENTO_MAP = {
    'TREDICESIMA': 'TRED',
    'TFR': 'TFR',
    'QUATTORDICESIMA': 'QUATT',
    'PAGAMENTOBONUS': 'BONUS',  
    'ORDINARIO': 'ORD',
}

    INT_MAPPATURE = {
        'cognome': 'cognome',
        'nome': 'nome',
        'cognome e nome': 'cognome_e_nome',
        'importo netto': 'importo netto',
        'importo': 'importo',
        'fatture': 'totale',
        'arretrati': 'arretrati',
        'acconto': 'acconto',
        'totale': 'totale',
        'totale da non pagare': 'totale da non pagare',
        'totale già pagato': 'totale già pagato',
        'totale da pagare': 'totale da pagare',
        'data pagamento': 'data pagamento',
        'data pagamento saldo': 'data pagamento',
        'data pag.': 'data pagamento',
        'data per ricevuta/data pagamento': 'data pagamento',
        'data pagamento acconto': 'data pagamento acconto',
        'tipo pagamento': 'tipo_pagamento',
        'note': 'note',
        'iban': 'iban',
        'differenza': 'differenza'
    }

    chiavi_richieste = set(INT_MAPPATURE.values())
    chiavi_minime = {'cognome', 'nome'}

    wb = openpyxl.load_workbook(filename=file_excel, data_only=True)

    def estrai_mese_da_foglio(ws):
        for row in ws.iter_rows(min_row=1, max_row=5, min_col=1, max_col=4, values_only=True):
            for cell in row:
                if cell:
                    val = str(cell).strip().upper()
                    for mese_nome in MESI.keys():
                        if mese_nome in val:
                            return MESI[mese_nome]
        return None

    def parse_decimal(val):
        if val is None:
            return Decimal('0.00')
        if isinstance(val, (int, float, Decimal)):
            return Decimal(val)
        s = str(val).replace('.', '').replace(',', '.').strip()
        try:
            return Decimal(s)
        except InvalidOperation:
            return Decimal('0.00')

    def parse_date(val):
        if val is None:
            return None
        if isinstance(val, datetime):
            return val.date()
        str_val = str(val).strip()
        for fmt in ('%d/%m/%Y', '%d/%m/%y', '%d.%m.%Y', '%d-%m-%Y'):
            try:
                return datetime.strptime(str_val, fmt).date()
            except Exception:
                continue
        return None

    def normalizza_iban(val):
        return val.replace(' ', '').upper() if val else ''

    def contiene_link_google(val):
        if not val:
            return False
        val_str = str(val).lower()
        return "google.com" in val_str or "docs.google.com" in val_str or "drive.google.com" in val_str

    def normalizza_stringa(s):
        if not s:
            return ""
        return ' '.join(s.strip().upper().replace('-', ' ').split())

    risultati = {
        'non_trovati': [],
        'inseriti_dap': 0,
        'inseriti_sp': 0,
        'iban_aggiornati': 0,
        'errori': [],
        'foglio_processati': [],
        'pagamenti_per_foglio': {},
        'nominativi_per_foglio': {}
    }

    risultati['pagamenti_per_foglio'] = {}

    mese_corrente = mese_riferimento

    for nome_foglio in wb.sheetnames:
        nome_foglio_upper = nome_foglio.strip().upper()
        if nome_foglio_upper not in lista_societa:
            continue

        try:
            societa_obj = Societa.objects.get(nome__iexact=nome_foglio.strip())
        except Societa.DoesNotExist:
            societa_obj = None
            risultati['errori'].append(f"Foglio '{nome_foglio}': società non trovata in DB")

        ws = wb[nome_foglio]
        mese_trovato = estrai_mese_da_foglio(ws)

        if mese_trovato:
            mese_corrente = mese_trovato
            print(f"[INFO] Foglio '{nome_foglio}': mese rilevato → {mese_corrente}")
        else:
            if mese_corrente:
                print(f"[INFO] Foglio '{nome_foglio}': mese NON trovato, uso mese corrente → {mese_corrente}")
            else:
                risultati['errori'].append(
                    f"Foglio '{nome_foglio}': mese non riconosciuto e nessun mese già disponibile"
                )
                continue

        intestazioni = {}
        dati_start_row = None
        headers_raw = []
        for i, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if not any(row):
                continue
            headers_raw = [str(cell).strip().lower() if cell else '' for cell in row]
            headers_mappati = [INT_MAPPATURE.get(h, None) for h in headers_raw]
            presenti = set(h for h in headers_mappati if h in chiavi_richieste)
            if (chiavi_minime.intersection(presenti) == chiavi_minime) or ('cognome_e_nome' in presenti):
                for idx, h in enumerate(headers_mappati):
                    if h is not None:
                        intestazioni[h] = idx
                dati_start_row = i + 1
                break

        if not dati_start_row:
            if ws.max_row <= 1 or ws.max_column <= 1:
                continue
            risultati['errori'].append(f"Foglio '{nome_foglio}': riga intestazioni non trovata")
            continue

        risultati['foglio_processati'].append(nome_foglio)
        risultati.setdefault('pagamenti_per_foglio', {})[nome_foglio] = 0
        risultati['nominativi_per_foglio'].setdefault(nome_foglio, [])

        rows_iter = list(ws.iter_rows(min_row=dati_start_row, values_only=True))
        
        anno_riferimento_foglio = None

        # Cerca nelle prime 5 righe del foglio un anno (4 cifre) associato a un mese
        for i, row in enumerate(ws.iter_rows(min_row=1, max_row=5, values_only=True), start=1):
            for cell in row:
                if cell:
                    testo = str(cell).strip()
                    # Cerca anno 4 cifre
                    match_anno = re.search(r'\b(20\d{2})\b', testo)
                    if match_anno:
                        anno_riferimento_foglio = int(match_anno.group(1))
                        break
            if anno_riferimento_foglio:
                break

        # Se non trovi l'anno, prendi anno corrente
        if not anno_riferimento_foglio:
            anno_riferimento_foglio = date.today().year

        anno_effettivo = anno_riferimento or anno_riferimento_foglio


        colonne_societa_dinamiche = {}
        if nome_foglio_upper in {"P.IVA INTERNI", "OCCASIONALI"}:
            for idx, header in enumerate(headers_raw):
                nome_header = header.strip().upper()
                if nome_header in lista_societa_colonne:
                    colonne_societa_dinamiche[nome_header] = idx
                risultati['pagamenti_per_foglio'][nome_foglio] = 0

        for idx, row in enumerate(rows_iter, start=dati_start_row):
            try:
                cognome = None
                nome = None

                if 'cognome_e_nome' in intestazioni:
                    full_name = row[intestazioni['cognome_e_nome']]
                    if full_name and isinstance(full_name, str):
                        parts = full_name.strip().split()
                        if len(parts) >= 2:
                            nome = parts[-1]
                            cognome = ' '.join(parts[:-1])
                else:
                    cognome = row[intestazioni['cognome']] if 'cognome' in intestazioni else None
                    nome = row[intestazioni['nome']] if 'nome' in intestazioni else None

                    if (not cognome or not nome) and 'cognome' in intestazioni:
                        full_name = row[intestazioni['cognome']]
                        if full_name and isinstance(full_name, str):
                            parts = full_name.strip().split()
                            if len(parts) >= 2:
                                nome = parts[-1]
                                cognome = ' '.join(parts[:-1])

                if not cognome or not nome:
                    risultati['non_trovati'].append(f"Riga {idx} foglio '{nome_foglio}': nome o cognome mancanti")
                    continue

                cognome = str(cognome).strip()
                nome = str(nome).strip()

                nome_completo_excel = normalizza_stringa(f"{cognome} {nome}")

                dip = None
                # Prima prova con match esatto normalizzato su nome+cognome
                for candidato in Dipendente.objects.all():
                    nome_completo_db = normalizza_stringa(f"{candidato.cognome} {candidato.nome}")
                    if nome_completo_db == nome_completo_excel:
                        dip = candidato
                        break

                # Se non trovato, prova match con token subset (più tollerante)
                if not dip:
                    tokens_excel = set(nome_completo_excel.split())
                    for candidato in Dipendente.objects.all():
                        nome_completo_db = normalizza_stringa(f"{candidato.cognome} {candidato.nome}")
                        tokens_db = set(nome_completo_db.split())
                        if tokens_excel.issubset(tokens_db) or tokens_db.issubset(tokens_excel):
                            dip = candidato
                            break

                if not dip:
                    risultati['non_trovati'].append(f"{nome} {cognome}")
                    continue
                

                # Logica fogli speciali con colonne società dinamiche
                if nome_foglio_upper in {"P.IVA INTERNI", "OCCASIONALI"}:
                    importo_pagato = Decimal('0.00')
                    totale_da_non_pagare = Decimal('0.00')
                    totale_gia_pagato = Decimal('0.00')

                    if 'totale da non pagare' in intestazioni:
                        totale_da_non_pagare = parse_decimal(row[intestazioni['totale da non pagare']])
                    if 'totale già pagato' in intestazioni:
                        totale_gia_pagato = parse_decimal(row[intestazioni['totale già pagato']])

                    raw_data_pagamento = row[intestazioni['data pagamento']] if 'data pagamento' in intestazioni else None
                    raw_data_pagamento_acconto = row[intestazioni['data pagamento acconto']] if 'data pagamento acconto' in intestazioni else None

                    flag_link_google = contiene_link_google(raw_data_pagamento) or contiene_link_google(raw_data_pagamento_acconto)

                    data_pagamento = None
                    if not flag_link_google:
                        if 'data pagamento' in intestazioni:
                            data_pagamento = parse_date(raw_data_pagamento)
                        if not data_pagamento and 'data pagamento acconto' in intestazioni:
                            data_pagamento = parse_date(raw_data_pagamento_acconto)

                    tipo_pagamento_str = None
                    if 'tipo_pagamento' in intestazioni:
                        val = row[intestazioni['tipo_pagamento']]
                        if val:
                            tipo_pagamento_str = str(val).strip().replace(" ", "").replace("-", "").upper()
                            print(f"Tipo pagamento letto da Excel: '{tipo_pagamento_str}'")

                    tipo_pagamento_obj = None
                    if tipo_pagamento_str:
                        codice_tipo_pagamento = TIPO_PAGAMENTO_MAP.get(tipo_pagamento_str, 'ORD')
                        tipo_pagamento_obj = TipoPagamento.objects.filter(codice__iexact=codice_tipo_pagamento).first()

                    if not tipo_pagamento_obj:
                        tipo_pagamento_obj = TipoPagamento.objects.filter(codice__iexact="ORD").first()

                    anno = anno_effettivo

                    nota = row[intestazioni['note']] if 'note' in intestazioni else None
                    if flag_link_google:
                        nota = (nota + " | " if nota else "") + (
                            str(raw_data_pagamento) if contiene_link_google(raw_data_pagamento)
                            else str(raw_data_pagamento_acconto)
                        )

                    for nome_societa, idx_col in colonne_societa_dinamiche.items():
                        importo_da_pagare = parse_decimal(row[idx_col])
                        if importo_da_pagare <= 0:
                            continue

                        societa_effettiva, created = Societa.objects.get_or_create(
                            nome__iexact=nome_societa,
                            defaults={'nome': nome_societa}
                        )
                        if created:
                            risultati['log'] = risultati.get('log', []) + [f"Società '{nome_societa}' creata automaticamente."]

                        da_non_pagare_flag = totale_da_non_pagare > 0 or flag_link_google

                        if data_pagamento and not da_non_pagare_flag:
                            sp, created = StoricoPagamento.objects.get_or_create(
                                dipendente=dip,
                                mese=mese_corrente,
                                anno=anno,
                                societa=societa_effettiva,
                                tipo_pagamento=tipo_pagamento_obj,
                                defaults={
                                    'importo_pagato': importo_da_pagare,
                                    'data_pagamento': data_pagamento,
                                    'note_storico_pagamenti': nota
                                }
                            )
                            if not created:
                                sp.importo_pagato = importo_da_pagare
                                sp.data_pagamento = data_pagamento
                                sp.note_storico_pagamenti = nota
                                sp.tipo_pagamento = tipo_pagamento_obj
                                sp.save()
                            risultati['inseriti_sp'] += 1
                            risultati['pagamenti_per_foglio'][nome_foglio] += 1
                            risultati['nominativi_per_foglio'][nome_foglio].append(nome_completo_excel)
                        else:
                            dap, created = DipendentiDaPagare.objects.get_or_create(
                                dipendente=dip,
                                mese=mese_corrente,
                                anno=anno,
                                societa=societa_effettiva,
                                tipo_pagamento=tipo_pagamento_obj,
                                defaults={
                                    'importo_da_pagare': importo_da_pagare,
                                    'pagato': False,
                                    'da_non_pagare': da_non_pagare_flag,
                                    'iban': dip.iban_attivo,
                                    'note_da_pagare': nota,
                                    'importo_pagato': importo_pagato,
                                }
                            )
                            if not created:
                                dap.importo_da_pagare = importo_da_pagare
                                dap.da_non_pagare = da_non_pagare_flag
                                dap.pagato = False
                                dap.importo_pagato = importo_pagato
                                dap.note_da_pagare = nota
                                dap.tipo_pagamento = tipo_pagamento_obj
                                dap.save()
                            risultati['inseriti_dap'] += 1
                            risultati['pagamenti_per_foglio'][nome_foglio] += 1
                            risultati['nominativi_per_foglio'][nome_foglio].append(nome_completo_excel)

                else:
                    importo_da_pagare = Decimal('0.00')
                    importo_trovato = False

                    if nome_foglio_upper == "P.IVA INTERNI" and 'fatture' in intestazioni:
                        idx_col = intestazioni['fatture']
                        importo_da_pagare = parse_decimal(row[idx_col])
                        if importo_da_pagare > 0:
                            importo_trovato = True
                    else:
                        for chiave in ['totale', 'importo netto', 'importo', 'totale da pagare']:
                            if chiave in intestazioni:
                                idx_col = intestazioni[chiave]
                                raw_header = ws[dati_start_row - 1][idx_col].value
                                if chiave == 'totale' and str(raw_header).strip().lower() != 'totale':
                                    continue
                                importo_da_pagare = parse_decimal(row[idx_col])
                                if importo_da_pagare > 0:
                                    importo_trovato = True
                                break

                    if not importo_trovato:
                        risultati['errori'].append(f"Riga {idx} foglio '{nome_foglio}': importo pagabile non trovato o <= 0")
                        continue

                    importo_pagato = Decimal('0.00')
                    totale_da_non_pagare = Decimal('0.00')
                    totale_gia_pagato = Decimal('0.00')

                    if 'totale da non pagare' in intestazioni:
                        totale_da_non_pagare = parse_decimal(row[intestazioni['totale da non pagare']])
                    if 'totale già pagato' in intestazioni:
                        totale_gia_pagato = parse_decimal(row[intestazioni['totale già pagato']])

                    raw_data_pagamento = row[intestazioni['data pagamento']] if 'data pagamento' in intestazioni else None
                    raw_data_pagamento_acconto = row[intestazioni['data pagamento acconto']] if 'data pagamento acconto' in intestazioni else None

                    flag_link_google = contiene_link_google(raw_data_pagamento) or contiene_link_google(raw_data_pagamento_acconto)

                    data_pagamento = None
                    if not flag_link_google:
                        if 'data pagamento' in intestazioni:
                            data_pagamento = parse_date(raw_data_pagamento)
                        if not data_pagamento and 'data pagamento acconto' in intestazioni:
                            data_pagamento = parse_date(raw_data_pagamento_acconto)

                    tipo_pagamento_str = None
                    if 'tipo_pagamento' in intestazioni:
                        val = row[intestazioni['tipo_pagamento']]
                        if val:
                            tipo_pagamento_str = str(val).strip()

                    tipo_pagamento_obj = None
                    if tipo_pagamento_str:
                        tipo_pagamento_obj = TipoPagamento.objects.filter(nome__iexact=tipo_pagamento_str).first()
                    if not tipo_pagamento_obj:
                        tipo_pagamento_obj = TipoPagamento.objects.filter(nome__iexact="Ordinario").first()

                    anno = anno_effettivo

                    nota = row[intestazioni['note']] if 'note' in intestazioni else None
                    if flag_link_google:
                        nota = (nota + " | " if nota else "") + (
                            str(raw_data_pagamento) if contiene_link_google(raw_data_pagamento)
                            else str(raw_data_pagamento_acconto)
                        )

                    iban_str = None
                    if 'iban' in intestazioni:
                        val = row[intestazioni['iban']]
                        iban_str = str(val).strip() if val else None

                    iban_attuale = dip.iban_attivo.iban if dip.iban_attivo else None
                    iban_str_norm = normalizza_iban(iban_str)
                    iban_attuale_norm = normalizza_iban(iban_attuale)

                    if iban_str and iban_str_norm and iban_str_norm != iban_attuale_norm:
                        dip.iban.filter(data_validita_fine__isnull=True).update(data_validita_fine=date.today())
                        IBAN.objects.create(
                            dipendente=dip,
                            iban=iban_str,
                            data_validita_inizio=date.today(),
                            data_validita_fine=None
                        )
                        risultati['iban_aggiornati'] += 1

                    acconto_val = parse_decimal(row[intestazioni['acconto']]) if 'acconto' in intestazioni else Decimal('0.00')
                    totale_val = parse_decimal(row[intestazioni['totale']]) if 'totale' in intestazioni else importo_da_pagare
                    differenza_val = parse_decimal(row[intestazioni['differenza']]) if 'differenza' in intestazioni else Decimal('0.00')

                    if differenza_val > 0:
                        importo_da_pagare = totale_val
                        importo_pagato = totale_val - differenza_val
                    else:
                        importo_pagato = Decimal('0.00')

                    da_non_pagare_flag = totale_da_non_pagare > 0 or flag_link_google

                    if data_pagamento and differenza_val == 0 and not flag_link_google:
                        sp, created = StoricoPagamento.objects.get_or_create(
                            dipendente=dip,
                            mese=mese_corrente,
                            anno=anno,
                            societa=societa_obj,
                            tipo_pagamento=tipo_pagamento_obj,
                            defaults={
                                'importo_pagato': importo_da_pagare,
                                'data_pagamento': data_pagamento,
                                'note_storico_pagamenti': nota,
                                'tipo_pagamento': tipo_pagamento_obj
                            }
                        )
                        if not created:
                            sp.importo_pagato = importo_da_pagare
                            sp.data_pagamento = data_pagamento
                            sp.note_storico_pagamenti = nota
                            sp.tipo_pagamento = tipo_pagamento_obj
                            sp.save()
                        risultati['inseriti_sp'] += 1
                        risultati['pagamenti_per_foglio'][nome_foglio] += 1
                        risultati['nominativi_per_foglio'][nome_foglio].append(nome_completo_excel)
                    else:
                        dap, created = DipendentiDaPagare.objects.get_or_create(
                            dipendente=dip,
                            mese=mese_corrente,
                            anno=anno,
                            societa=societa_obj,
                            tipo_pagamento=tipo_pagamento_obj,
                            defaults={
                                'importo_da_pagare': importo_da_pagare,
                                'pagato': False,
                                'da_non_pagare': da_non_pagare_flag,
                                'iban': dip.iban_attivo,
                                'note_da_pagare': nota,
                                'importo_pagato': importo_pagato
                            }
                        )
                        if not created:
                            dap.importo_da_pagare = importo_da_pagare
                            dap.da_non_pagare = da_non_pagare_flag
                            dap.pagato = False
                            dap.importo_pagato = importo_pagato
                            dap.note_da_pagare = nota
                            dap.tipo_pagamento = tipo_pagamento_obj
                            dap.save()
                        risultati['inseriti_dap'] += 1
                        risultati['pagamenti_per_foglio'][nome_foglio] += 1
                        risultati['nominativi_per_foglio'][nome_foglio].append(nome_completo_excel)

            except Exception as e:
                risultati['errori'].append(f"Errore in riga {idx} foglio '{nome_foglio}': {str(e)}")


    nome_mese = list(MESI.keys())[mese_corrente - 1] if mese_corrente else "Mese_Sconosciuto"
    log_dir = r"C:\Users\Gia.Diperna\Desktop\Pagamenti\interfaccia_pagamenti\logs"
    if not os.path.exists(log_dir):
        os.makedirs(log_dir)

    log_filename = f"import_non_trovati_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
    log_path = os.path.join(log_dir, log_filename)

    with open(log_path, "w", encoding="utf-8") as f:
        for persona in risultati['non_trovati']:
            f.write(persona + "\n")

    risultati['log_file'] = log_path

    # --- Blocco per log nominativi per foglio ---
    nome_mese = list(MESI.keys())[mese_corrente - 1] if mese_corrente else "Mese_Sconosciuto"

    log_nominativi_filename = f"dipendenti_caricati_{nome_mese}_{datetime.now().strftime('%d-%m-%Y_%H-%M')}.txt"
    log_nominativi_path = os.path.join(log_dir, log_nominativi_filename)

    with open(log_nominativi_path, "w", encoding="utf-8") as f:
        for foglio, nominativi in risultati.get('nominativi_per_foglio', {}).items():
            f.write(f"Foglio: {foglio}\n")
            for nome in nominativi:
                f.write(f" - {nome}\n")
            f.write("\n")

    risultati['log_nominativi_file'] = log_nominativi_path
    # --- Fine blocco ---

    if risultati['errori']:
        error_log_filename = f"import_errori_{nome_mese}_{datetime.now().strftime('%d-%m-%Y_%H-%M')}.txt"
        error_log_path = os.path.join(log_dir, error_log_filename)

        with open(error_log_path, "w", encoding="utf-8") as f:
            for errore in risultati['errori']:
                f.write(errore + "\n")

        risultati['log_errori'] = error_log_path

        print(f"[ERROR] Sono stati trovati {len(risultati['errori'])} errori. Vedi: {error_log_path}")

    # Stampa riepilogo pagamenti per foglio
    print("\n[INFO] Conteggio pagamenti per foglio:")
    for foglio, count in risultati['pagamenti_per_foglio'].items():
        print(f" - {foglio}: {count}")

    return risultati

