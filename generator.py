from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime
from typing import List, Dict
from io import BytesIO

from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import cm
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_RIGHT


# ============= GÉNÉRATION EXCEL =============
def generate_excel(factures: List[Dict]) -> bytes:
    """
    Générer fichier Excel conforme au modèle comptable marocain
    
    Args:
        factures: Liste des factures extraites
    
    Returns:
        bytes: Contenu du fichier Excel
    """
    
    wb = Workbook()
    ws = wb.active
    ws.title = "Import Factures"
    
    # Définir les colonnes (18 colonnes du modèle)
    headers = [
        'Date\n(*)',
        'N° Facture',
        'Tiers\n(*)',
        'Identifiant\nFiscal',
        'ICE',
        'Désignation',
        'TTC',
        'HT',
        'TVA',
        'Mode\nRéglement',
        'Date\nRéglement',
        'Compte\nHT (*)',
        'Compte\nTVA',
        'Taux\nTVA',
        'Journal\nTrésorerie',
        'Compte débiteur',
        'Taux\nChange',
        'Code\nTVA'
    ]
    
    # Styles
    header_font = Font(name='Arial', size=11, bold=True, color='FFFFFF')
    header_fill = PatternFill(start_color='366092', end_color='366092', fill_type='solid')
    header_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    
    border_style = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # Écrire en-têtes
    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.value = header
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = border_style
    
    # Ajuster largeurs colonnes
    column_widths = {
        'A': 12,  # Date
        'B': 15,  # N° Facture
        'C': 25,  # Tiers
        'D': 12,  # IF
        'E': 16,  # ICE
        'F': 35,  # Désignation
        'G': 12,  # TTC
        'H': 12,  # HT
        'I': 12,  # TVA
        'J': 12,  # Mode Règlement
        'K': 12,  # Date Règlement
        'L': 12,  # Compte HT
        'M': 12,  # Compte TVA
        'N': 10,  # Taux TVA
        'O': 12,  # Journal
        'P': 14,  # Compte débiteur
        'Q': 10,  # Taux Change
        'R': 10   # Code TVA
    }
    
    for col_letter, width in column_widths.items():
        ws.column_dimensions[col_letter].width = width
    
    # Ajuster hauteur header
    ws.row_dimensions[1].height = 40
    
    # Écrire données factures
    for row_idx, facture in enumerate(factures, 2):
        # Date
        ws.cell(row=row_idx, column=1).value = facture.get('date', '')
        ws.cell(row=row_idx, column=1).number_format = 'DD/MM/YYYY'
        
        # N° Facture
        ws.cell(row=row_idx, column=2).value = facture.get('numero_facture', '')
        
        # Tiers
        ws.cell(row=row_idx, column=3).value = facture.get('tiers', '')
        
        # IF
        ws.cell(row=row_idx, column=4).value = facture.get('identifiant_fiscal', '')
        
        # ICE
        ws.cell(row=row_idx, column=5).value = facture.get('ice', '')
        
        # Désignation
        ws.cell(row=row_idx, column=6).value = facture.get('designation', '')
        
        # TTC
        ws.cell(row=row_idx, column=7).value = facture.get('montant_ttc', 0)
        ws.cell(row=row_idx, column=7).number_format = '#,##0.00'
        
        # HT
        ws.cell(row=row_idx, column=8).value = facture.get('montant_ht', 0)
        ws.cell(row=row_idx, column=8).number_format = '#,##0.00'
        
        # TVA
        ws.cell(row=row_idx, column=9).value = facture.get('montant_tva', 0)
        ws.cell(row=row_idx, column=9).number_format = '#,##0.00'
        
        # Mode Règlement
        ws.cell(row=row_idx, column=10).value = facture.get('mode_reglement', '')
        
        # Date Règlement
        ws.cell(row=row_idx, column=11).value = facture.get('date_reglement', '')
        ws.cell(row=row_idx, column=11).number_format = 'DD/MM/YYYY'
        
        # Compte HT
        ws.cell(row=row_idx, column=12).value = facture.get('compte_ht', '')
        
        # Compte TVA
        ws.cell(row=row_idx, column=13).value = facture.get('compte_tva', '')
        
        # Taux TVA
        ws.cell(row=row_idx, column=14).value = facture.get('taux_tva', 0)
        ws.cell(row=row_idx, column=14).number_format = '0.00"%"'
        
        # Journal
        ws.cell(row=row_idx, column=15).value = facture.get('journal_tresorerie', '')
        
        # Compte débiteur
        ws.cell(row=row_idx, column=16).value = facture.get('compte_debiteur', '4411000')
        
        # Taux Change
        ws.cell(row=row_idx, column=17).value = facture.get('taux_change', 1.0)
        ws.cell(row=row_idx, column=17).number_format = '0.0000'
        
        # Code TVA
        ws.cell(row=row_idx, column=18).value = facture.get('code_tva', '')
        
        # Bordures et alignement
        for col_idx in range(1, 19):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = border_style
            
            # Alignement
            if col_idx in [7, 8, 9, 14, 17]:  # Montants et taux
                cell.alignment = Alignment(horizontal='right')
            else:
                cell.alignment = Alignment(horizontal='left')
    
    # Figer première ligne
    ws.freeze_panes = 'A2'
    
    # Ajouter feuille statistiques
    ws_stats = wb.create_sheet("Statistiques")
    
    # Titre
    ws_stats['A1'] = "STATISTIQUES SESSION"
    ws_stats['A1'].font = Font(size=14, bold=True)
    ws_stats.merge_cells('A1:D1')
    
    # Stats
    total_factures = len(factures)
    total_ht = sum(f.get('montant_ht', 0) for f in factures)
    total_tva = sum(f.get('montant_tva', 0) for f in factures)
    total_ttc = sum(f.get('montant_ttc', 0) for f in factures)
    
    stats_data = [
        ['', '', '', ''],
        ['Nombre de factures:', total_factures, '', ''],
        ['Total HT:', total_ht, 'MAD', ''],
        ['Total TVA:', total_tva, 'MAD', ''],
        ['Total TTC:', total_ttc, 'MAD', ''],
        ['', '', '', ''],
        ['Date génération:', datetime.now().strftime('%d/%m/%Y %H:%M'), '', '']
    ]
    
    for row_idx, row_data in enumerate(stats_data, 2):
        for col_idx, value in enumerate(row_data, 1):
            cell = ws_stats.cell(row=row_idx, column=col_idx)
            cell.value = value
            if col_idx == 1:
                cell.font = Font(bold=True)
            if col_idx == 2 and isinstance(value, (int, float)):
                cell.number_format = '#,##0.00'
    
    # Largeurs colonnes stats
    ws_stats.column_dimensions['A'].width = 25
    ws_stats.column_dimensions['B'].width = 15
    ws_stats.column_dimensions['C'].width = 10
    
    # Sauvegarder dans BytesIO
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    
    return output.getvalue()


# ============= GÉNÉRATION PDF =============
def generate_pdf_report(factures: List[Dict], metadata: Dict) -> bytes:
    """
    Générer rapport PDF avec statistiques et tableau
    
    Args:
        factures: Liste des factures
        metadata: Métadonnées de session
    
    Returns:
        bytes: Contenu du fichier PDF
    """
    
    buffer = BytesIO()
    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        rightMargin=2*cm,
        leftMargin=2*cm,
        topMargin=2*cm,
        bottomMargin=2*cm
    )
    
    styles = getSampleStyleSheet()
    story = []
    
    # Style personnalisé titre
    title_style = ParagraphStyle(
        'CustomTitle',
        parent=styles['Heading1'],
        fontSize=20,
        textColor=colors.HexColor('#366092'),
        spaceAfter=30,
        alignment=TA_CENTER
    )
    
    # Style sous-titre
    subtitle_style = ParagraphStyle(
        'CustomSubtitle',
        parent=styles['Heading2'],
        fontSize=14,
        textColor=colors.HexColor('#666666'),
        spaceAfter=12
    )
    
    # Page 1: Page de garde
    story.append(Spacer(1, 3*cm))
    story.append(Paragraph("RAPPORT D'EXTRACTION", title_style))
    story.append(Paragraph("Factures Comptables", styles['Heading2']))
    story.append(Spacer(1, 2*cm))
    
    # Infos session
    session_data = [
        ['Date de génération:', datetime.now().strftime('%d/%m/%Y %H:%M:%S')],
        ['Nombre de factures:', str(metadata['total_factures'])],
        ['Période:', metadata.get('date_creation', 'N/A')]
    ]
    
    session_table = Table(session_data, colWidths=[6*cm, 8*cm])
    session_table.setStyle(TableStyle([
        ('FONT', (0, 0), (-1, -1), 'Helvetica', 11),
        ('FONT', (0, 0), (0, -1), 'Helvetica-Bold', 11),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('ROWBACKGROUNDS', (0, 0), (-1, -1), [colors.white, colors.lightgrey]),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.grey)
    ]))
    
    story.append(session_table)
    story.append(Spacer(1, 2*cm))
    
    # Statistiques financières
    story.append(Paragraph("STATISTIQUES FINANCIÈRES", subtitle_style))
    
    stats_data = [
        ['Indicateur', 'Montant (MAD)'],
        ['Total HT', f"{metadata['montant_total_ht']:,.2f}"],
        ['Total TVA', f"{metadata['montant_total_ttc'] - metadata['montant_total_ht']:,.2f}"],
        ['Total TTC', f"{metadata['montant_total_ttc']:,.2f}"]
    ]
    
    stats_table = Table(stats_data, colWidths=[8*cm, 6*cm])
    stats_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#366092')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('ALIGN', (1, 1), (1, -1), 'RIGHT'),
        ('FONT', (0, 0), (-1, 0), 'Helvetica-Bold', 12),
        ('FONT', (0, 1), (-1, -1), 'Helvetica', 11),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.lightgrey]),
        ('GRID', (0, 0), (-1, -1), 1, colors.grey)
    ]))
    
    story.append(stats_table)
    story.append(PageBreak())
    
    # Page 2: Tableau des factures
    story.append(Paragraph("DÉTAIL DES FACTURES", subtitle_style))
    story.append(Spacer(1, 0.5*cm))
    
    # Préparer données tableau
    table_data = [
        ['N°', 'Date', 'Facture', 'Fournisseur', 'HT', 'TVA', 'TTC']
    ]
    
    for idx, facture in enumerate(factures, 1):
        table_data.append([
            str(idx),
            facture.get('date', '')[:10] if facture.get('date') else 'N/A',
            facture.get('numero_facture', 'N/A')[:15],
            facture.get('tiers', 'N/A')[:20],
            f"{facture.get('montant_ht', 0):,.2f}",
            f"{facture.get('montant_tva', 0):,.2f}",
            f"{facture.get('montant_ttc', 0):,.2f}"
        ])
    
    # Créer tableau
    col_widths = [1*cm, 2.5*cm, 3*cm, 4*cm, 2.5*cm, 2.5*cm, 2.5*cm]
    invoices_table = Table(table_data, colWidths=col_widths, repeatRows=1)
    
    invoices_table.setStyle(TableStyle([
        # En-tête
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#366092')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('FONT', (0, 0), (-1, 0), 'Helvetica-Bold', 10),
        ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
        
        # Corps
        ('FONT', (0, 1), (-1, -1), 'Helvetica', 9),
        ('ALIGN', (0, 1), (0, -1), 'CENTER'),  # N°
        ('ALIGN', (1, 1), (3, -1), 'LEFT'),     # Date, Facture, Fournisseur
        ('ALIGN', (4, 1), (-1, -1), 'RIGHT'),   # Montants
        
        # Alternance couleurs
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.lightgrey]),
        
        # Bordures
        ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE')
    ]))
    
    story.append(invoices_table)
    
    # Footer
    story.append(Spacer(1, 2*cm))
    footer_style = ParagraphStyle(
        'Footer',
        parent=styles['Normal'],
        fontSize=9,
        textColor=colors.grey,
        alignment=TA_CENTER
    )
    story.append(Paragraph(
        "Rapport généré automatiquement par Extracteur IA - HBN Consulting",
        footer_style
    ))
    
    # Construire PDF
    doc.build(story)
    
    buffer.seek(0)
    return buffer.getvalue()


# ============= UTILITAIRES =============
def format_currency(amount: float, currency: str = 'MAD') -> str:
    """Formater montant en devise"""
    return f"{amount:,.2f} {currency}"


def calculate_totals(factures: List[Dict]) -> Dict:
    """Calculer totaux de session"""
    return {
        'total_ht': sum(f.get('montant_ht', 0) for f in factures),
        'total_tva': sum(f.get('montant_tva', 0) for f in factures),
        'total_ttc': sum(f.get('montant_ttc', 0) for f in factures),
        'count': len(factures)
    }
