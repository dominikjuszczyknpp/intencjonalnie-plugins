# Intencjonalnie — pluginy i skille do Claude

Narzędzia z Intencjonalnie, które pomagają przejść od wiedzy do działania.

| Plugin | Co robi |
| --- | --- |
| [Intencjonalny tydzień](plugins/intencjonalny-tydzien) | Prowadzony przegląd tygodnia: podsumowanie, wnioski, plan i 3 intencje |
| [Rozmowy z pracownikami](plugins/rozmowy-z-pracownikami) | Skille dla menedżerów: przygotowanie i podsumowanie spotkania 1:1 |
| [Planowanie 12-tygodniowego roku](plugins/planowanie-12-tygodniowego-roku) | Cel i mierniki, kalendarz na 12 tygodni, taktyki z czasem; plan w Excelu i PDF |

## Instalacja

**Claude (web, desktop, Cowork):** Customize → Plugins → Add → Add marketplace → `dominikjuszczyknpp/intencjonalnie-plugins` → zakładka Discover → wybierz plugin → Add.

**Claude Code:**

    /plugin install intencjonalny-tydzien --marketplace dominikjuszczyknpp/intencjonalnie-plugins

## Dodawanie kolejnego pluginu

1. Nowy folder w `plugins/<nazwa>/` z `.claude-plugin/plugin.json` i `skills/<nazwa>/SKILL.md`.
2. Wpis w `.claude-plugin/marketplace.json`.
3. `claude plugin validate .` przed pushem.

Autor: Dominik Juszczyk · [intencjonalnie.pl](https://intencjonalnie.pl)
