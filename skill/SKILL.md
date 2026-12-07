---
name: zczytywacz
description: Narzędzia kancelarii Tabert Przyniczka do korekty JĘZYKOWEJ pism .docx (Zczytywacz) — ortografia, interpunkcja, literówki, fleksja, składnia, naniesione jako śledzone zmiany. Instaluje z plików tego skilla pakiet tplegal-proofreading 2.3.1 z komendami extract-text, apply-corrections i verify-docx. Użyj ZAWSZE, gdy instrukcja Projektu „Zczytywacz” każe zainstalować pakiet albo przygotować narzędzia, oraz gdy użytkownik prosi o zczytanie, korektę językową lub sprawdzenie literówek w pliku .docx — zamiast instalować cokolwiek z GitHuba i zamiast pisać własne skrypty na pliku .docx.
---

# Zczytywacz — narzędzia kancelarii

Ten skill dostarcza gotowy pakiet `tplegal-proofreading` **2.3.1** (ten sam kod co dotąd
instalowany z GitHuba, tag `v2.3.1`, commit `fcb6396`). Plik pakietu leży w katalogu tego skilla,
obok tego `SKILL.md`: `tplegal_proofreading-2.3.1-py3-none-any.whl`.

## Instalacja — raz na rozmowę, zanim zaczniesz korektę

Zainstaluj pakiet z pliku skilla, a zależności z PyPI. Katalog skilla to ten, z którego czytasz
ten plik — podstaw go jako `SKILL_DIR`:

```bash
SKILL_DIR="/ścieżka/do/katalogu/tego/skilla"
pip install "$SKILL_DIR/tplegal_proofreading-2.3.1-py3-none-any.whl" lxml defusedxml
extract-text --help > /dev/null && echo "zczytywacz gotowy"
```

Jeśli nie znasz ścieżki katalogu, znajdź plik:

```bash
find / -name 'tplegal_proofreading-2.3.1-py3-none-any.whl' -not -path '*/proc/*' 2>/dev/null | head -1
```

Masz wtedy komendy `extract-text`, `apply-corrections` i `verify-docx`. Dalej pracujesz dokładnie
według instrukcji Projektu „Zczytywacz” (zakres korekty, `corrections.json`, weryfikacja).

## Dlaczego tak, a nie z GitHuba

Od grudnia 2026 Claude w trybie Auto blokuje instalację z zewnętrznego repozytorium git, gdy
polecenie pochodzi z instrukcji, a nie od użytkownika. Ten skill wgrał właściciel kancelarii,
więc pakiet pochodzi z zaufanego, wewnętrznego źródła i pracownik nie musi nic robić ręcznie.

## Czego nie robić — i dlaczego

- **Nie instaluj z GitHuba** (`pip install git+https://github.com/...`) — zostanie zablokowane,
  a pakiet masz tutaj.
- **Nie instaluj z PyPI pakietów o podobnych nazwach** (np. `zczytywacz`, `extract-text`). Naszego
  pakietu na PyPI nie ma; ktoś obcy mógłby zarejestrować taką nazwę i podsunąć złośliwy kod.
- **Nie proponuj pracownikowi komend w terminalu, „Add folder” ani instalacji na jego komputerze.**
  Pracownicy kancelarii nie wykonują komend ręcznie — to wymóg właściciela.
- **Nie obrabiaj pliku .docx innymi narzędziami** (`python-docx`, `pandoc`, `libreoffice`, własne
  skrypty) — tylko trzy komendy pakietu zachowują formatowanie i śledzone zmiany.

## Gdy instalacja się nie uda

Przekaż użytkownikowi dosłowny komunikat błędu i napisz, żeby zgłosił go Maciejowi Tabertowi.
Nie obchodź blokady innymi komendami i nie poprawiaj dokumentu bez pakietu.
