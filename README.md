# Email Template Manager
Minimalny dodatek do pisania wiadomości Outlook (Office.js, TypeScript, manifest XML). Gotowe pliki statyczne – nie trzeba uruchamiać poleceń instalacji ani kompilacji.

## Publikacja
1. W GitHub utwórz publiczne repozytorium (np. outlook-template-manager).
2. Wgraj wszystkie pliki z tego archiwum do katalogu głównego repozytorium.
3. Settings → Pages → Deploy from a branch → main → / (root) → Save.
4. Po publikacji otwórz adres strony z Settings → Pages. Kliknij Pobierz manifest.xml.
5. Otwórz https://aka.ms/olksideload → My add-ins → Add a custom add-in → Add from File. Wskaż manifest.
6. W oknie tworzenia NOWEJ wiadomości, w menu Apps, wybierz Email Template Manager.
7. Importuj prywatny szablon JSON z dysku. Nie publikuj go w repozytorium.

## Użycie i bezpieczeństwo
- Wybierz szablon, uzupełnij pola, kliknij Wstaw do wiadomości.
- Wstawianie zmienia temat i poprzedza dotychczasową treść, np. podpis; nie wysyła wiadomości i nie ustawia adresata.
- Numer faktury i inne wartości wpisane do pól nie są zapisywane w bibliotece ani wysyłane do serwera aplikacji.
- Szablony zapisuje Office.context.roamingSettings do skrzynki użytkownika; nie przechowuj tam haseł, tokenów ani informacji wymagających zabezpieczonego magazynu. Limit biblioteki w aplikacji 24 KB.
- Kopię szablonów można eksportować/importować w JSON.
- Kod taskpane ładuje Office.js z oficjalnej domeny Microsoft. Nie ma backendu ani telemetrii.
- Poza Outlookiem interfejs działa w trybie podglądu, bez zapisu do skrzynki.
- app.ts to źródło, app.js to gotowy skrypt przeglądarkowy (usunięte adnotacje TypeScript). Do dalszej pracy można dodać kompilator TypeScript oraz typy Office.js.

Dokumentacja:
- https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/sideload-outlook-add-ins-for-testing
- https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/insert-data-in-the-body
- https://docs.github.com/en/pages/getting-started-with-github-pages/configuring-a-publishing-source-for-your-github-pages-site
