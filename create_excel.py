import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from datetime import datetime

# Create a new workbook
wb = openpyxl.Workbook()
wb.remove(wb.active)  # Remove default sheet

# Define the 27 European languages
languages = [
    'English', 'German', 'French', 'Spanish', 'Italian', 'Portuguese',
    'Dutch', 'Polish', 'Romanian', 'Czech', 'Greek', 'Hungarian',
    'Swedish', 'Finnish', 'Danish', 'Norwegian', 'Slovak', 'Croatian',
    'Bulgarian', 'Lithuanian', 'Slovenian', 'Latvian', 'Estonian',
    'Irish', 'Maltese', 'Luxembourgish', 'Icelandic'
]

# Alert messages in different languages (matching the application)
alert_translations = {
    'English': [
        'ALERT: Check your parameters!',
        'WARNING: Engine temperature high!',
        'CRITICAL: Low fuel level detected!',
        'CAUTION: Battery voltage critical!',
        'NOTICE: Service maintenance required!',
        'DANGER: High RPM - Reduce speed!',
        'INFO: System operating normally',
        'URGENT: Immediate attention needed!',
        'ERROR: System malfunction detected!',
        'REMINDER: Regular inspection due!'
    ],
    'German': [
        'ALARM: Überprüfen Sie Ihre Parameter!',
        'WARNUNG: Motortemperatur hoch!',
        'KRITISCH: Niedriger Kraftstoffstand erkannt!',
        'VORSICHT: Batteriespannung kritisch!',
        'HINWEIS: Wartung erforderlich!',
        'GEFAHR: Hohe Drehzahl - Geschwindigkeit reduzieren!',
        'INFO: System arbeitet normal',
        'DRINGEND: Sofortige Aufmerksamkeit erforderlich!',
        'FEHLER: Systemstörung erkannt!',
        'ERINNERUNG: Regelmäßige Inspektion fällig!'
    ],
    'French': [
        'ALERTE: Vérifiez vos paramètres!',
        'AVERTISSEMENT: Température moteur élevée!',
        'CRITIQUE: Niveau de carburant faible détecté!',
        'ATTENTION: Tension de batterie critique!',
        'AVIS: Maintenance requise!',
        'DANGER: RPM élevé - Réduire la vitesse!',
        'INFO: Système fonctionne normalement',
        'URGENT: Attention immédiate nécessaire!',
        'ERREUR: Dysfonctionnement système détecté!',
        'RAPPEL: Inspection régulière due!'
    ],
    'Spanish': [
        '¡ALERTA: Verifique sus parámetros!',
        '¡ADVERTENCIA: Temperatura del motor alta!',
        '¡CRÍTICO: Nivel bajo de combustible detectado!',
        '¡PRECAUCIÓN: Voltaje de batería crítico!',
        '¡AVISO: Mantenimiento requerido!',
        '¡PELIGRO: RPM alto - ¡Reduzca la velocidad!',
        'INFO: Sistema operando normalmente',
        '¡URGENTE: ¡Atención inmediata necesaria!',
        '¡ERROR: ¡Mal funcionamiento del sistema detectado!',
        '¡RECORDATORIO: ¡Inspección regular vencida!'
    ],
    'Italian': [
        'AVVISO: Controlla i tuoi parametri!',
        'ATTENZIONE: Temperatura motore alta!',
        'CRITICO: Livello carburante basso rilevato!',
        'CAUTELA: Tensione batteria critica!',
        'NOTA: Manutenzione richiesta!',
        'PERICOLO: RPM alto - Ridurre velocità!',
        'INFO: Sistema funziona normalmente',
        'URGENTE: Attenzione immediata necessaria!',
        'ERRORE: Malfunzionamento sistema rilevato!',
        'PROMEMORIA: Ispezione regolare dovuta!'
    ],
    'Portuguese': [
        'ALERTA: Verifique seus parâmetros!',
        'AVISO: Temperatura do motor alta!',
        'CRÍTICO: Nível baixo de combustível detectado!',
        'CUIDADO: Tensão da bateria crítica!',
        'AVISO: Manutenção necessária!',
        'PERIGO: RPM alto - Reduza a velocidade!',
        'INFO: Sistema operando normalmente',
        'URGENTE: Atenção imediata necessária!',
        'ERRO: Mau funcionamento do sistema detectado!',
        'LEMBRETE: Inspeção regular devida!'
    ],
    'Dutch': [
        'WAARSCHUWING: Controleer uw parameters!',
        'WAARSCHUWING: Motortemperatuur hoog!',
        'KRITIEK: Laag brandstofniveau gedetecteerd!',
        'LET OP: Batterijspanning kritiek!',
        'KENNISGEVING: Onderhoud vereist!',
        'GEVAAR: Hoog toerental - Verlaag snelheid!',
        'INFO: Systeem werkt normaal',
        'URGENT: Onmiddellijke aandacht vereist!',
        'FOUT: Systeemstoring gedetecteerd!',
        'HERINNERING: Regelmatige inspectie verschuldigd!'
    ],
    'Polish': [
        'ALARM: Sprawdź swoje parametry!',
        'OSTRZEŻENIE: Wysoka temperatura silnika!',
        'KRYTYCZNE: Wykryto niski poziom paliwa!',
        'UWAGA: Krytyczne napięcie baterii!',
        'UWAGA: Wymagana konserwacja!',
        'NIEBEZPIECZEŃSTWO: Wysokie obroty - Zmniejsz prędkość!',
        'INFO: System działa normalnie',
        'PILNE: Wymagana natychmiastowa uwaga!',
        'BŁĄD: Wykryto usterkę systemu!',
        'PRZYPOMNIENIE: Regularna inspekcja należna!'
    ],
    'Romanian': [
        'ALERTĂ: Verificați parametrii!',
        'AVERTISMENT: Temperatura motorului ridicată!',
        'CRITIC: Nivel scăzut de combustibil detectat!',
        'ATENȚIE: Tensiune critică a bateriei!',
        'NOTĂ: Întreținere necesară!',
        'PERICOL: RPM ridicat - Reduceți viteza!',
        'INFO: Sistem funcționează normal',
        'URGENT: Atenție imediată necesară!',
        'EROARE: Defecțiune sistem detectată!',
        'MEMENTO: Inspecție regulată datorată!'
    ],
    'Czech': [
        'VÝSTRAHA: Zkontrolujte parametry!',
        'VAROVÁNÍ: Vysoká teplota motoru!',
        'KRITICKÉ: Zjištěna nízká hladina paliva!',
        'POZOR: Kritické napětí baterie!',
        'UPOZORNĚNÍ: Vyžadována údržba!',
        'NEBEZPEČÍ: Vysoké otáčky - Snižte rychlost!',
        'INFO: Systém funguje normálně',
        'NALÉHAVÉ: Nutná okamžitá pozornost!',
        'CHYBA: Zjištěna porucha systému!',
        'PŘIPOMÍNKA: Splatná pravidelná kontrola!'
    ]
}

# For remaining languages, use English as placeholder
for lang in languages:
    if lang not in alert_translations:
        alert_translations[lang] = alert_translations['English']

# Test data for MasterSheet
test_data = [
    {
        'TestID': 'TEST_001',
        'CGI_Tool_ID': 'CGI_001',
        'TestType': 'TMP',
        'Specification_ID': 'SPEC_001',
        'Text_English': 'ALERT: Check your parameters!',
        'Procedure': 'Set Speed=45, RPM=2000, Volt=12.5. Verify alert displays: "ALERT: Check your parameters!"'
    },
    {
        'TestID': 'TEST_002',
        'CGI_Tool_ID': 'CGI_002',
        'TestType': 'TEST',
        'Specification_ID': 'SPEC_002',
        'Text_English': 'WARNING: Engine temperature high!',
        'Procedure': 'Set Speed=70, RPM=2800, Volt=13.0. Verify alert displays: "WARNING: Engine temperature high!"'
    },
    {
        'TestID': 'TEST_003',
        'CGI_Tool_ID': 'CGI_003',
        'TestType': 'TMP',
        'Specification_ID': 'SPEC_003',
        'Text_English': 'CRITICAL: Low fuel level detected!',
        'Procedure': 'Set Speed=30, RPM=1500, Volt=12.0. Verify alert displays: "CRITICAL: Low fuel level detected!"'
    },
    {
        'TestID': 'TEST_004',
        'CGI_Tool_ID': 'CGI_004',
        'TestType': 'TEST',
        'Specification_ID': 'SPEC_004',
        'Text_English': 'CAUTION: Battery voltage critical!',
        'Procedure': 'Set Speed=50, RPM=2200, Volt=10.5. Verify alert displays: "CAUTION: Battery voltage critical!"'
    },
    {
        'TestID': 'TEST_005',
        'CGI_Tool_ID': 'CGI_005',
        'TestType': 'TMP',
        'Specification_ID': 'SPEC_005',
        'Text_English': 'NOTICE: Service maintenance required!',
        'Procedure': 'Set Speed=40, RPM=1800, Volt=12.5. Verify alert displays: "NOTICE: Service maintenance required!"'
    },
    {
        'TestID': 'TEST_006',
        'CGI_Tool_ID': 'CGI_006',
        'TestType': 'TEST',
        'Specification_ID': 'SPEC_006',
        'Text_English': 'DANGER: High RPM - Reduce speed!',
        'Procedure': 'Set Speed=85, RPM=3200, Volt=13.5. Verify alert displays: "DANGER: High RPM - Reduce speed!"'
    },
    {
        'TestID': 'TEST_007',
        'CGI_Tool_ID': 'CGI_007',
        'TestType': 'TMP',
        'Specification_ID': 'SPEC_007',
        'Text_English': 'INFO: System operating normally',
        'Procedure': 'Set Speed=45, RPM=2000, Volt=12.5. Verify alert displays: "INFO: System operating normally"'
    },
    {
        'TestID': 'TEST_008',
        'CGI_Tool_ID': 'CGI_008',
        'TestType': 'TEST',
        'Specification_ID': 'SPEC_008',
        'Text_English': 'URGENT: Immediate attention needed!',
        'Procedure': 'Set Speed=90, RPM=3500, Volt=14.5. Verify alert displays: "URGENT: Immediate attention needed!"'
    },
    {
        'TestID': 'TEST_009',
        'CGI_Tool_ID': 'CGI_009',
        'TestType': 'TMP',
        'Specification_ID': 'SPEC_009',
        'Text_English': 'ERROR: System malfunction detected!',
        'Procedure': 'Set Speed=0, RPM=0, Volt=9.0. Verify alert displays: "ERROR: System malfunction detected!"'
    },
    {
        'TestID': 'TEST_010',
        'CGI_Tool_ID': 'CGI_010',
        'TestType': 'TEST',
        'Specification_ID': 'SPEC_010',
        'Text_English': 'REMINDER: Regular inspection due!',
        'Procedure': 'Set Speed=55, RPM=2300, Volt=12.8. Verify alert displays: "REMINDER: Regular inspection due!"'
    }
]

# Styling
header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
header_font = Font(bold=True, color="FFFFFF", size=11)
border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)
alignment_center = Alignment(horizontal='center', vertical='center', wrap_text=True)
alignment_left = Alignment(horizontal='left', vertical='center', wrap_text=True)

def create_master_sheet(wb):
    """Create MasterSheet with English data and Procedure column"""
    ws = wb.create_sheet("MasterSheet", 0)

    # Headers
    headers = ['TestID', 'CGI_Tool_ID', 'TestType(TMP/TEST)', 'Specification ID',
               'Text English Specific', 'Procedure']

    # Column widths
    ws.column_dimensions['A'].width = 15
    ws.column_dimensions['B'].width = 15
    ws.column_dimensions['C'].width = 20
    ws.column_dimensions['D'].width = 18
    ws.column_dimensions['E'].width = 40
    ws.column_dimensions['F'].width = 70

    # Write headers
    for col_num, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_num, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = alignment_center
        cell.border = border

    # Write data
    for row_num, data in enumerate(test_data, 2):
        ws.cell(row=row_num, column=1, value=data['TestID']).border = border
        ws.cell(row=row_num, column=2, value=data['CGI_Tool_ID']).border = border
        ws.cell(row=row_num, column=3, value=data['TestType']).border = border
        ws.cell(row=row_num, column=4, value=data['Specification_ID']).border = border
        ws.cell(row=row_num, column=5, value=data['Text_English']).border = border
        ws.cell(row=row_num, column=6, value=data['Procedure']).border = border

        # Align text
        ws.cell(row=row_num, column=5).alignment = alignment_left
        ws.cell(row=row_num, column=6).alignment = alignment_left

    print("Created MasterSheet")

def create_language_sheet(wb, language, index):
    """Create language-specific sheet with Status and Remark columns"""
    ws = wb.create_sheet(language, index)

    # Headers - Added Status(NG/OK) and Remark columns
    headers = ['TestID', 'CGI_Tool_ID', 'TestType(TMP/TEST)', 'Specification ID',
               f'Text {language} Specific', 'Status(NG/OK)', 'Remark']

    # Column widths
    ws.column_dimensions['A'].width = 15
    ws.column_dimensions['B'].width = 15
    ws.column_dimensions['C'].width = 20
    ws.column_dimensions['D'].width = 18
    ws.column_dimensions['E'].width = 50
    ws.column_dimensions['F'].width = 15
    ws.column_dimensions['G'].width = 50

    # Write headers
    for col_num, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_num, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = alignment_center
        cell.border = border

    # Get translations for this language
    translations = alert_translations.get(language, alert_translations['English'])

    # Write data
    for row_num, data in enumerate(test_data, 2):
        ws.cell(row=row_num, column=1, value=data['TestID']).border = border
        ws.cell(row=row_num, column=2, value=data['CGI_Tool_ID']).border = border
        ws.cell(row=row_num, column=3, value=data['TestType']).border = border
        ws.cell(row=row_num, column=4, value=data['Specification_ID']).border = border

        # Use translated text
        translated_text = translations[row_num - 2] if row_num - 2 < len(translations) else data['Text_English']
        cell = ws.cell(row=row_num, column=5, value=translated_text)
        cell.border = border
        cell.alignment = alignment_left

        # Leave Status and Remark columns empty (to be filled during validation)
        ws.cell(row=row_num, column=6, value='').border = border  # Status(NG/OK)
        ws.cell(row=row_num, column=7, value='').border = border  # Remark

    print(f"Created {language} sheet")

# Create all sheets
print("Creating Excel workbook with 28 sheets (1 Master + 27 Languages)...\n")

# Create MasterSheet
create_master_sheet(wb)

# Create 27 language sheets
for idx, language in enumerate(languages, 1):
    create_language_sheet(wb, language, idx)

# Save the workbook
today_date = datetime.now().strftime("%d%m%Y")
filename = f"Tractor_Display_TestData_{today_date}.xlsx"
filepath = f"D:\\A FULL ENGINEERING DATA\\1.GenAI\\FolderMatchWithTextImage\\{filename}"

wb.save(filepath)

print(f"\nExcel file created successfully!")
print(f"File: {filename}")
print(f"Location: {filepath}")
print(f"Total Sheets: 28 (1 MasterSheet + 27 Language Sheets)")
print(f"Total Test Cases: 10")
