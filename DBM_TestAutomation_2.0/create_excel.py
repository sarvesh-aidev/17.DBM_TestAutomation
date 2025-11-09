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

# Alert messages in different languages - COMPLETE TRANSLATIONS FOR ALL 27 LANGUAGES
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
        'HINWEIS: Servicewartung erforderlich!',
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
        'AVIS: Entretien de service requis!',
        'DANGER: Régime élevé - Réduire la vitesse!',
        'INFO: Système fonctionne normalement',
        'URGENT: Attention immédiate nécessaire!',
        'ERREUR: Dysfonctionnement du système détecté!',
        'RAPPEL: Inspection régulière due!'
    ],
    'Spanish': [
        '¡ALERTA: Verifique sus parámetros!',
        '¡ADVERTENCIA: Temperatura del motor alta!',
        '¡CRÍTICO: Nivel bajo de combustible detectado!',
        '¡PRECAUCIÓN: Voltaje de batería crítico!',
        '¡AVISO: Mantenimiento de servicio requerido!',
        '¡PELIGRO: RPM altas - ¡Reduzca velocidad!',
        'INFO: Sistema funcionando normalmente',
        '¡URGENTE: Atención inmediata necesaria!',
        '¡ERROR: Mal funcionamiento del sistema detectado!',
        '¡RECORDATORIO: Inspección regular vencida!'
    ],
    'Italian': [
        'AVVISO: Controlla i tuoi parametri!',
        'ATTENZIONE: Temperatura motore alta!',
        'CRITICO: Livello carburante basso rilevato!',
        'CAUTELA: Tensione batteria critica!',
        'NOTIFICA: Manutenzione di servizio richiesta!',
        'PERICOLO: Giri motore elevati - Ridurre velocità!',
        'INFO: Sistema in funzione normale',
        'URGENTE: Attenzione immediata necessaria!',
        'ERRORE: Malfunzionamento sistema rilevato!',
        'PROMEMORIA: Ispezione regolare scaduta!'
    ],
    'Portuguese': [
        'ALERTA: Verifique seus parâmetros!',
        'AVISO: Temperatura do motor alta!',
        'CRÍTICO: Nível baixo de combustível detectado!',
        'CUIDADO: Tensão da bateria crítica!',
        'AVISO: Manutenção de serviço necessária!',
        'PERIGO: RPM alta - Reduza velocidade!',
        'INFO: Sistema operando normalmente',
        'URGENTE: Atenção imediata necessária!',
        'ERRO: Mau funcionamento do sistema detectado!',
        'LEMBRETE: Inspeção regular vencida!'
    ],
    'Dutch': [
        'WAARSCHUWING: Controleer uw parameters!',
        'WAARSCHUWING: Motortemperatuur hoog!',
        'KRITIEK: Laag brandstofniveau gedetecteerd!',
        'VOORZICHTIG: Batterijspanning kritiek!',
        'KENNISGEVING: Service-onderhoud vereist!',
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
        'UWAGA: Napięcie akumulatora krytyczne!',
        'INFORMACJA: Wymagana konserwacja serwisowa!',
        'NIEBEZPIECZEŃSTWO: Wysokie obroty - Zmniejsz prędkość!',
        'INFO: System działa normalnie',
        'PILNE: Wymagana natychmiastowa uwaga!',
        'BŁĄD: Wykryto usterkę systemu!',
        'PRZYPOMNIENIE: Termin regularnej kontroli!'
    ],
    'Romanian': [
        'ALERTĂ: Verificați parametrii!',
        'AVERTISMENT: Temperatura motorului ridicată!',
        'CRITIC: Nivel scăzut de combustibil detectat!',
        'ATENȚIE: Tensiune baterie critică!',
        'NOTIFICARE: Întreținere service necesară!',
        'PERICOL: Turație mare - Reduceți viteza!',
        'INFO: Sistem funcționează normal',
        'URGENT: Atenție imediată necesară!',
        'EROARE: Defecțiune sistem detectată!',
        'MEMENTO: Inspecție regulată scadentă!'
    ],
    'Czech': [
        'VÝSTRAHA: Zkontrolujte své parametry!',
        'VAROVÁNÍ: Vysoká teplota motoru!',
        'KRITICKÉ: Zjištěna nízká hladina paliva!',
        'POZOR: Kritické napětí baterie!',
        'OZNÁMENÍ: Vyžadována servisní údržba!',
        'NEBEZPEČÍ: Vysoké otáčky - Snižte rychlost!',
        'INFO: Systém funguje normálně',
        'NALÉHAVÉ: Vyžadována okamžitá pozornost!',
        'CHYBA: Zjištěna porucha systému!',
        'PŘIPOMÍNKA: Splatná pravidelná kontrola!'
    ],
    'Greek': [
        'ΣΥΝΑΓΕΡΜΟΣ: Ελέγξτε τις παραμέτρους σας!',
        'ΠΡΟΕΙΔΟΠΟΙΗΣΗ: Υψηλή θερμοκρασία κινητήρα!',
        'ΚΡΙΣΙΜΟ: Ανιχνεύθηκε χαμηλή στάθμη καυσίμου!',
        'ΠΡΟΣΟΧΗ: Κρίσιμη τάση μπαταρίας!',
        'ΕΙΔΟΠΟΙΗΣΗ: Απαιτείται συντήρηση σέρβις!',
        'ΚΙΝΔΥΝΟΣ: Υψηλές στροφές - Μειώστε ταχύτητα!',
        'ΠΛΗΡΟΦΟΡΙΕΣ: Το σύστημα λειτουργεί κανονικά',
        'ΕΠΕΙΓΟΝ: Απαιτείται άμεση προσοχή!',
        'ΣΦΑΛΜΑ: Ανιχνεύθηκε βλάβη συστήματος!',
        'ΥΠΕΝΘΥΜΙΣΗ: Οφείλεται τακτικός έλεγχος!'
    ],
    'Hungarian': [
        'FIGYELEM: Ellenőrizze a paramétereket!',
        'FIGYELMEZTETÉS: Magas motorhőmérséklet!',
        'KRITIKUS: Alacsony üzemanyagszint észlelve!',
        'ÓVATOSAN: Kritikus akkumulátorfeszültség!',
        'ÉRTESÍTÉS: Szerviz karbantartás szükséges!',
        'VESZÉLY: Magas fordulatszám - Csökkentse sebességet!',
        'INFO: Rendszer normálisan működik',
        'SÜRGŐS: Azonnali figyelem szükséges!',
        'HIBA: Rendszerhiba észlelve!',
        'EMLÉKEZTETŐ: Esedékes rendszeres ellenőrzés!'
    ],
    'Swedish': [
        'VARNING: Kontrollera dina parametrar!',
        'VARNING: Hög motortemperatur!',
        'KRITISK: Låg bränslenivå upptäckt!',
        'FÖRSIKTIGHET: Kritisk batterispänning!',
        'MEDDELANDE: Service underhåll krävs!',
        'FARA: Högt varvtal - Minska hastighet!',
        'INFO: System fungerar normalt',
        'BRÅDSKANDE: Omedelbar uppmärksamhet krävs!',
        'FEL: Systemfel upptäckt!',
        'PÅMINNELSE: Regelbunden inspektion förfallen!'
    ],
    'Finnish': [
        'HÄLYTYS: Tarkista parametrisi!',
        'VAROITUS: Korkea moottorin lämpötila!',
        'KRIITTINEN: Alhainen polttoainetaso havaittu!',
        'VAROITUS: Kriittinen akun jännite!',
        'ILMOITUS: Huolto vaaditaan!',
        'VAARA: Korkeat kierrokset - Vähennä nopeutta!',
        'INFO: Järjestelmä toimii normaalisti',
        'KIIREELLINEN: Välitön huomio tarvitaan!',
        'VIRHE: Järjestelmähäiriö havaittu!',
        'MUISTUTUS: Säännöllinen tarkastus erääntynyt!'
    ],
    'Danish': [
        'ADVARSEL: Tjek dine parametre!',
        'ADVARSEL: Høj motortemperatur!',
        'KRITISK: Lavt brændstofniveau opdaget!',
        'FORSIGTIG: Kritisk batterispænding!',
        'MEDDELELSE: Service vedligeholdelse påkrævet!',
        'FARE: Høje omdrejninger - Reducer hastighed!',
        'INFO: System fungerer normalt',
        'HASTER: Øjeblikkelig opmærksomhed påkrævet!',
        'FEJL: Systemfejl opdaget!',
        'PÅMINDELSE: Regelmæssig inspektion forfalden!'
    ],
    'Norwegian': [
        'VARSEL: Sjekk parametrene dine!',
        'ADVARSEL: Høy motortemperatur!',
        'KRITISK: Lavt drivstoffnivå oppdaget!',
        'FORSIKTIG: Kritisk batterispenning!',
        'MERKNAD: Service vedlikehold nødvendig!',
        'FARE: Høyt turtall - Reduser hastighet!',
        'INFO: System fungerer normalt',
        'HASTER: Umiddelbar oppmerksomhet nødvendig!',
        'FEIL: Systemfeil oppdaget!',
        'PÅMINNELSE: Regelmessig inspeksjon forfalt!'
    ],
    'Slovak': [
        'VÝSTRAHA: Skontrolujte parametre!',
        'VAROVANIE: Vysoká teplota motora!',
        'KRITICKÉ: Zistená nízka hladina paliva!',
        'POZOR: Kritické napätie batérie!',
        'OZNÁMENIE: Vyžaduje sa servisná údržba!',
        'NEBEZPEČENSTVO: Vysoké otáčky - Znížte rýchlosť!',
        'INFO: Systém funguje normálne',
        'NALIEHAVÉ: Vyžaduje sa okamžitá pozornosť!',
        'CHYBA: Zistená porucha systému!',
        'PRIPOMIENKA: Splatná pravidelná kontrola!'
    ],
    'Croatian': [
        'UPOZORENJE: Provjerite parametre!',
        'UPOZORENJE: Visoka temperatura motora!',
        'KRITIČNO: Otkrivena niska razina goriva!',
        'OPREZ: Kritičan napon baterije!',
        'OBAVIJEST: Potrebno servisno održavanje!',
        'OPASNOST: Visoki okretaji - Smanjite brzinu!',
        'INFO: Sustav radi normalno',
        'HITNO: Potrebna hitna pažnja!',
        'GREŠKA: Otkrivena neispravnost sustava!',
        'PODSJETNIK: Dospjela redovna inspekcija!'
    ],
    'Bulgarian': [
        'АЛАРМА: Проверете параметрите си!',
        'ПРЕДУПРЕЖДЕНИЕ: Висока температура на двигателя!',
        'КРИТИЧНО: Открито ниско ниво на гориво!',
        'ВНИМАНИЕ: Критично напрежение на батерията!',
        'ИЗВЕСТИЕ: Необходима сервизна поддръжка!',
        'ОПАСНОСТ: Високи обороти - Намалете скоростта!',
        'ИНФО: Системата работи нормално',
        'СПЕШНО: Необходимо е незабавно внимание!',
        'ГРЕШКА: Открита неизправност на системата!',
        'НАПОМНЯНЕ: Дължи се редовна проверка!'
    ],
    'Lithuanian': [
        'ĮSPĖJIMAS: Patikrinkite parametrus!',
        'ĮSPĖJIMAS: Aukšta variklio temperatūra!',
        'KRITINIS: Aptiktas žemas kuro lygis!',
        'ATSARGIAI: Kritinė akumuliatoriaus įtampa!',
        'PRANEŠIMAS: Reikalingas techninis aptarnavimas!',
        'PAVOJUS: Aukšti apsisukimai - Sumažinkite greitį!',
        'INFO: Sistema veikia normaliai',
        'SKUBU: Reikalingas skubus dėmesys!',
        'KLAIDA: Aptiktas sistemos gedimas!',
        'PRIMINIMAS: Atėjo reguliarios patikros laikas!'
    ],
    'Slovenian': [
        'OPOZORILO: Preverite parametre!',
        'OPOZORILO: Visoka temperatura motorja!',
        'KRITIČNO: Zaznana nizka raven goriva!',
        'PREVIDNO: Kritična napetost baterije!',
        'OBVESTILO: Potrebno servisno vzdrževanje!',
        'NEVARNOST: Visoki vrtljaji - Zmanjšajte hitrost!',
        'INFO: Sistem deluje normalno',
        'NUJNO: Potrebna takojšnja pozornost!',
        'NAPAKA: Zaznana okvara sistema!',
        'OPOMNIK: Redni pregled je zapadel!'
    ],
    'Latvian': [
        'BRĪDINĀJUMS: Pārbaudiet parametrus!',
        'BRĪDINĀJUMS: Augsta motora temperatūra!',
        'KRITISKS: Konstatēts zems degvielas līmenis!',
        'UZMANĪBU: Kritisks akumulatora spriegums!',
        'PAZIŅOJUMS: Nepieciešama apkope!',
        'BĪSTAMI: Augsti apgriezieni - Samaziniet ātrumu!',
        'INFO: Sistēma darbojas normāli',
        'STEIDZAMI: Nepieciešama tūlītēja uzmanība!',
        'KĻŪDA: Konstatēta sistēmas darbības kļūme!',
        'ATGĀDINĀJUMS: Regulārā pārbaude nokavēta!'
    ],
    'Estonian': [
        'HOIATUS: Kontrollige oma parameetreid!',
        'HOIATUS: Kõrge mootori temperatuur!',
        'KRIITILINE: Tuvastatud madal kütuse tase!',
        'ETTEVAATUST: Kriitilne aku pinge!',
        'TEADE: Vajalik teenindushooldus!',
        'OHTLIK: Kõrged pöörded - Vähendage kiirust!',
        'INFO: Süsteem töötab normaalselt',
        'KIIRELOOMULINE: Vajalik kohene tähelepanu!',
        'VIGA: Tuvastatud süsteemihäire!',
        'MEELDETULETUS: Regulaarne kontroll on tähtajaks!'
    ],
    'Irish': [
        'AIRDEALL: Seiceáil do pharaiméadair!',
        'RABHADH: Teocht innil ard!',
        'CRITICIÚIL: Leibhéal íseal breosla braite!',
        'AIRE: Voltais ceallraí criticiúil!',
        'FÓGRA: Cothabháil seirbhíse ag teastáil!',
        'CONTÚIRT: RPM ard - Laghdaigh luas!',
        'EOLAS: Córas ag feidhmiú go normálta',
        'PRÁINNEACH: Aird láithreach ag teastáil!',
        'EARRÁID: Mífheidhmiú córais braite!',
        'MEABHRÚCHÁN: Iniúchadh rialta dlite!'
    ],
    'Maltese': [
        'TWISSIJA: Iċċekkja l-parametri tiegħek!',
        'TWISSIJA: Temperatura għolja tal-magna!',
        'KRITIKU: Livell baxx ta\' fjuwil iskopert!',
        'ATTENZJONI: Vultaġġ kritiku tal-batterija!',
        'AVVIŻ: Manutenzjoni tas-servizz meħtieġa!',
        'PERIKLU: RPM għoli - Naqqas il-veloċità!',
        'INFO: Is-sistema qed topera normalment',
        'URĠENTI: Attenzjoni immedjata meħtieġa!',
        'ŻBALL: Ħsara fis-sistema skoperta!',
        'TFAKKIRA: Spezzjoni regolari dovuta!'
    ],
    'Luxembourgish': [
        'ALARM: Iwwerpréift Är Parameter!',
        'WARNUNG: Héich Motortemperatur!',
        'KRITESCH: Niddrege Brennstoffniveau detektéiert!',
        'VORSICHT: Kritesch Batteriespannung!',
        'NOTIZ: Service Ënnerhalt erfuerderlech!',
        'GEFOR: Héich Ëmdreiungen - Reduséiert Geschwindegkeet!',
        'INFO: System funktionéiert normal',
        'DRÉNGEND: Direkt Opmierksamkeet erfuerderlech!',
        'FEELER: Systemstéierung detektéiert!',
        'ERËNNERUNG: Regelméisseg Inspektioun fälleg!'
    ],
    'Icelandic': [
        'VIÐVÖRUN: Athugaðu færibreytur þínar!',
        'VIÐVÖRUN: Há hitastig vélar!',
        'ALVARLEGT: Lágur eldsneytisstaða greindur!',
        'VARÚÐ: Mikilvæg rafhlöðuspenna!',
        'TILKYNNING: Þjónustuviðhald nauðsynlegt!',
        'HÆTTA: Hátt snúningshraða - Minnkaðu hraða!',
        'UPPLÝSINGAR: Kerfi starfar eðlilega',
        'BRÝNT: Tafarlaus athygli nauðsynleg!',
        'VILLA: Bilun kerfis greind!',
        'ÁMINNING: Regluleg skoðun á gjalddaga!'
    ]
}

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
filepath = f"D:\\A FULL ENGINEERING DATA\\1.GenAI\\DBM_TestAutomation\\{filename}"

wb.save(filepath)

print(f"\nExcel file created successfully!")
print(f"File: {filename}")
print(f"Location: {filepath}")
print(f"Total Sheets: 28 (1 MasterSheet + 27 Language Sheets)")
print(f"Total Test Cases: 10")
