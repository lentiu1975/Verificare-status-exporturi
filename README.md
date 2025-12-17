# Verificare Status Exporturi

Aplicatie Excel VBA pentru verificarea statusului exporturilor prin cautare in registrele RE6 (Access .mdb).

## Functionalitati

- Incarca fisiere sursa Excel (.xlsx) cu declaratii BVI
- Cauta MRN-uri in bazele de date RE6 (Access 2003 .mdb)
- Extrage automat: TIP DOC IESIRE, NR DOC IESIRE, NAVA IESIRE
- Logica inteligenta de cautare bazata pe anul din MRN:
  - MRN care incepe cu "24" → cauta in RE6 2024, apoi 2025
  - MRN care incepe cu "25" → cauta doar in RE6 2025
- Marcheaza randuri ca ignorate (persistent intre sesiuni)
- Exporta rezultatele in fisier .xls nou

## Instalare

### Varianta 1: Doar fisierul Excel (recomandat)
1. Descarca `VerificareExporturi.xls`
2. Deschide si activeaza macro-urile ("Enable Content")
3. Configureaza caile RE6 in sheet-ul Config
4. Gata!

### Varianta 2: Reinstalare completa
1. Descarca tot proiectul
2. Ruleaza `INSTALEAZA_COMPLET.vbs` cu dublu-click
3. Deschide `VerificareExporturi.xls` generat

## Cerinte sistem

- Microsoft Excel (cu macro-uri activate)
- Microsoft Access Database Engine sau Access instalat (pentru citirea fisierelor .mdb)

## Utilizare

1. **Sheet Config**: Seteaza caile catre fisierele RE6 2024 si 2025
2. **Sheet Rezultate**:
   - Click "Incarca Fisier Sursa" pentru a incarca declaratiile
   - Click "Ruleaza Verificarea" pentru a cauta in RE6
   - Click "Exporta Rezultate" pentru a salva rezultatele
   - Click "Marcheaza/Demarcheaza" pentru a ignora randuri

## Fisiere proiect

- `VerificareExporturi.xls` - Aplicatia principala (doar acest fisier e necesar)
- `VerificareExporturi.vba` - Codul sursa VBA
- `INSTALEAZA_COMPLET.vbs` - Script pentru regenerarea aplicatiei
- `CreeazaAplicatia.vbs` - Script alternativ de creare
- `InjecteazaCod.vbs` - Script pentru injectare cod VBA

## Configurare anuala

Pentru adaptare la ani noi (ex: 2026), modifica in sheet-ul Config:
- Anul curent: 2026
- Anul anterior: 2025
- Adauga calea catre noul fisier RE6 2026
