# Računi

Web aplikacija (PWA) za mobitel: slika račun i sprema ga u OneDrive mapu
`Desktop/RAČUNI JADRANKA`, koja se na računalu sinkronizira u
`C:\OD\OneDrive - ENERGYCOM D.O.O\Desktop\RAČUNI JADRANKA`.

Slike se smanjuju na najviše 2400 px i spremaju kao
`racun_GGGG-MM-DD_HHMMSS_opis.jpg`. Nema vlastitog poslužitelja: mobitel šalje
sliku izravno u OneDrive prijavljenog korisnika (Microsoft Graph).

## Postavljanje

### 1. Objava stranice

Aplikacija su statične datoteke i mora biti na HTTPS adresi. Najjednostavnije
je GitHub Pages: **Settings → Pages → Deploy from a branch**, grana `main`,
mapa `/ (root)`. Adresa će biti npr. `https://KORISNIK.github.io/REPO/`.

GitHub Pages na privatnom repozitoriju traži plaćeni GitHub plan; inače
repozitorij treba biti javan (u kodu nema tajni) ili se datoteke stave na
drugi statični hosting.

### 2. Registracija u Microsoft Entra

Na <https://entra.microsoft.com> prijavite se ENERGYCOM računom:

1. **Applications → App registrations → New registration**
2. Name: `Računi`; Supported account types: *Accounts in this organizational directory only*
3. Redirect URI: tip **Single-page application (SPA)**, vrijednost je točna
   adresa stranice iz 1. koraka, s kosom crtom na kraju
4. **Register**, pa s *Overview* kopirajte **Application (client) ID** i
   **Directory (tenant) ID**
5. **API permissions → Add a permission → Microsoft Graph → Delegated →
   `Files.ReadWrite`**

Ako pri prvoj prijavi piše da treba odobrenje administratora, administrator
na istom mjestu klikne **Grant admin consent**.

### 3. config.js

Upišite `clientId` i `tenantId` u `config.js`. Tu se po potrebi mijenja i
odredišna mapa (`folder`).

### 4. Na mobitelu

Otvorite adresu u Chromeu, prijavite se, pa **⋮ → Dodaj na početni zaslon**.

Prijaviti se mora onaj korisnik u čijem je OneDriveu mapa. Ako slika netko
drugi, računi idu u njegov OneDrive, u istoimenu mapu.

## Napomene

- Bez interneta slika ostaje na popisu s gumbom **Ponovi** i šalje se sama kad
  se veza vrati, ali samo dok je aplikacija otvorena.
- Nakon izmjene datoteka povećajte `CACHE` u `sw.js`.
- Microsoftova biblioteka za prijavu (`@azure/msal-browser` 3.30.0) učitava se
  s jsDelivr CDN-a.
