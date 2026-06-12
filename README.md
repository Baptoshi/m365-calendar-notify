# m365-calendar-notify

Récupère ton calendrier **Microsoft 365 / Outlook** via l'API **Microsoft Graph**
et affiche des **notifications système natives** dans GNOME **et** KDE avant
chaque réunion.

Pas besoin de licence PowerShell ni de console web Azure : une **App Registration**
gratuite dans Entra ID, un login navigateur une seule fois, et le démon tourne en
arrière-plan.

L'accès au calendrier passe par l'API REST Microsoft Graph (endpoint
`/me/calendarView`), pas par GraphQL malgré le nom du service.

---

## Comment ça marche

```
Entra ID (App Registration)
        │  device code flow, delegated Calendars.Read
        ▼
Microsoft Graph  /me/calendarView   ──►  events du jour (+ récurrences)
        │
        ▼
notify-send (libnotify, freedesktop spec)  ──►  GNOME + KDE
```

- **Auth** : OAuth2 *device code flow* (`msal`). Tu te connectes une fois dans le
  navigateur, le refresh token est mis en cache (`~/.config/m365-calendar-notify/token_cache.bin`,
  chmod 600). Ensuite ça reste connecté tout seul.
- **Permission** : `Calendars.Read` en **délégué** → consentement utilisateur,
  pas besoin d'un admin (sauf si ton tenant exige l'admin consent).
- **Notifs** : `notify-send` est implémenté pareil par GNOME et KDE (spec
  freedesktop), donc un seul code marche sur les deux.

---

## 1. App Registration (Entra ID) — une fois, 2 min

1. <https://entra.microsoft.com> → **Identity** → **Applications** → **App registrations** → **New registration**
2. Nom : `calendar-notify` · comptes : *Accounts in this organizational directory only* (single tenant) suffit.
3. **Register**. Note le **Application (client) ID** et le **Directory (tenant) ID**.
4. **Authentication** → **Add a platform** → **Mobile and desktop applications**
   → coche `https://login.microsoftonline.com/common/oauth2/nativeclient`,
   puis plus bas **Advanced settings** → **Allow public client flows** = **Yes**. Save.
5. **API permissions** → **Add a permission** → **Microsoft Graph** →
   **Delegated** → `Calendars.Read` → **Add**. (Le consentement se fait au 1er login.)

Pas de client secret nécessaire (client public).

---

## 2. Install (sur le poste Linux)

```bash
cd ~/m365-calendar-notify          # ou là où tu as cloné
python3 -m pip install -r requirements.txt
sudo apt install libnotify-bin     # fournit notify-send (Debian/Ubuntu)
                                   # Fedora: dnf install libnotify · Arch: pacman -S libnotify

cp config.example.json ~/.config/m365-calendar-notify/config.json
# édite config.json : colle client_id et tenant_id
chmod +x calendar_notify.py
```

`config.json` minimal :

```json
{
  "client_id": "xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx",
  "tenant_id": "yyyyyyyy-yyyy-yyyy-yyyy-yyyyyyyyyyyy"
}
```

Tu peux aussi passer par les variables d'env `CAL_CLIENT_ID`, `CAL_TENANT_ID`, etc.

---

## 3. Utilisation

```bash
./calendar_notify.py --login     # 1er login : ouvre l'URL, entre le code affiché
./calendar_notify.py --once      # notif avec l'agenda du jour, puis quitte (test rapide)
./calendar_notify.py --daemon    # tourne en continu, notif avant chaque event

# n'alerter que sur les réunions avec lien Teams (visio) :
./calendar_notify.py --daemon --online-only
```

Au démarrage du démon : il poll le calendrier toutes les 5 min et déclenche une
notif au rappel de l'event (celui défini dans Outlook, sinon 10 min avant par
défaut). Les events « toute la journée » sont ignorés pour les rappels.

### Bouton « Rejoindre » 🔘

Quand la réunion a un lien Teams, la notif affiche un **bouton cliquable
« Rejoindre »** qui ouvre directement la visio (`xdg-open` → navigateur ou
client Teams). Techniquement c'est `notify-send --action`, géré dans un thread
pour ne pas bloquer le démon. Supporté par KDE (Plasma) et par GNOME (le bouton
apparaît au survol / dans le tiroir de notifications).

### Mode visio uniquement 💻

`--online-only` (ou `"online_only": true` dans le config) ne notifie **que** les
réunions qui ont un lien de visio, et ignore les events en présentiel / perso.
Dans l'agenda `--once`, les réunions en ligne sont marquées d'un 💻.

---

## 4. Démarrage automatique (systemd user)

```bash
mkdir -p ~/.config/systemd/user
cp m365-calendar-notify.service ~/.config/systemd/user/
# ajuste le chemin ExecStart si besoin
systemctl --user daemon-reload
systemctl --user enable --now m365-calendar-notify.service
loginctl enable-linger "$USER"   # pour que ça tourne même session fermée (optionnel)

journalctl --user -u m365-calendar-notify -f   # voir les logs
```

---

## Config (toutes les clés)

| Clé | Défaut | Rôle |
|-----|--------|------|
| `client_id` | — | **requis**, Application (client) ID |
| `tenant_id` | `organizations` | GUID du tenant, ou `organizations`/`common` |
| `timezone` | `Europe/Paris` | fuseau pour l'affichage et les rappels |
| `reminder_minutes` | `10` | délai par défaut si l'event n'a pas de rappel |
| `poll_interval_minutes` | `5` | fréquence de rafraîchissement du calendrier |
| `lookahead_hours` | `24` | horizon de chargement des events |
| `online_only` | `false` | n'alerter que les réunions avec lien visio (= `--online-only`) |
| `app_name` | `Calendrier M365` | nom affiché dans la notif |
| `icon` | `x-office-calendar` | icône freedesktop |

---

## Dépannage

- **`notify-send: command not found`** → installe `libnotify-bin` (le script
  retombe sur stdout sinon).
- **Pas de notif visible** → vérifie que tu es dans une session graphique (le
  démon a besoin du bus DBus de session) ; teste avec `notify-send test`.
- **`AADSTS65001` / consent required** → ton tenant bloque le consentement
  utilisateur, demande à un admin de consentir `Calendars.Read` pour l'app.
- **`AADSTS7000218`** → active **Allow public client flows = Yes** (étape 1.4).
- **Token expiré et pas de reconnexion** → relance `--login`.

> Note : un client lourd avec connecteur **CalDAV** (Evolution, KOrganizer)
> couvre aussi l'affichage du calendrier. Ce script vise le cas « notification
> système légère sans client lourd », branché directement sur Microsoft Graph.

---

## Licence

MIT — voir [LICENSE](LICENSE). Aucun secret n'est commité : `config.json` et le
cache de token sont dans `.gitignore`.
