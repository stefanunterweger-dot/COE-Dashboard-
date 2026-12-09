#!/usr/bin/env python3
"""
Erzeugt die importierbare Power-Platform-Lösung „CoE Cockpit Aktionen“ (nicht verwaltet) mit dem Flow
„CoE Cockpit | Aktion ausführen“. Aufruf:  python3 flow/build-flow-solution.py   → flow/CoECockpitAktionen_<Version>.zip

Ab Webpart-Version 1.14 führt das CoE Cockpit alle Aktionen, für die die Rolle „Power Platform Administrator“
reicht, selbst aus (im Namen der angemeldeten Person). Der Flow mit Dienstkonto bleibt nur für Aktionen, die
zusätzlich Rechte im jeweiligen Environment brauchen – derzeit „Solution löschen“ (System Administrator bzw.
System Customizer im Ziel-Environment) – und (ab 1.4.0.0) für E-Mail-Benachrichtigungen über Office 365 Outlook
(Postfach des Dienstkontos): Auftrag „mailnotice“ des Webparts (z. B. nach „Solution gesamt löschen“: was nicht gelöscht
wurde bzw. erhalten blieb). E-Mails gehen immer nur an die Person, die den Eintrag angelegt hat (Erstellt von).

Der Flow arbeitet nur Aufträge mit Status „Angefordert“ ab (Auslösebedingung). Einträge, die das Webpart
für direkt ausgeführte Aktionen ins Protokoll schreibt („In Arbeit“ → „Erledigt“/„Fehler“), ignoriert er.
  0. Auftrag neu lesen (ab 1.3.0.0): Die Auslösebedingung sieht nur den Stand beim Abfragen. Ist der Auftrag inzwischen nicht mehr
     „Angefordert“ (z. B. im Cockpit zurückgezogen), endet der Lauf ohne Änderung; ist er älter als 30 Minuten (Flow war aus und holt
     nach), wird er als „Abgelehnt“ vermerkt und nicht ausgeführt – das Cockpit gibt die Ressource nach 30 Minuten wieder frei.
  1. Status „In Arbeit“ mit Vermerk „Übernommen von Flow-Lauf <Lauf-ID>“ – nur, wenn der Eintrag seit dem Lesen unverändert ist
     (IF-MATCH mit dem ETag; vorübergehende Fehler werden wiederholt). Scheitert das endgültig, wird nichts ausgeführt: Steht der Auftrag
     dann noch auf „Angefordert“ oder trägt er den Vermerk dieses Laufs (das Schreiben gelang, die Antwort ging verloren und die
     Wiederholung bekam 412), wird er als „Fehler – nicht ausgeführt“ vermerkt; zurückgezogene bzw. anderweitig übernommene Aufträge
     bleiben unverändert. Gelingt die Übernahme erst nach Ablauf der 30 Minuten (Wiederholungen), wird nichts ausgeführt („Abgelehnt“).
  2. Prüfen, ob die anfragende Person (Erstellt von) Mitglied der SharePoint-Gruppe ist – sonst „Abgelehnt“
  3. Aktion ausführen (Dataverse-Verbindung des Dienstkontos)
  4. CoE-Inventar nachziehen (Solution gelöscht) – Fehler dabei sind nur ein Hinweis
  5. Status „Erledigt“, „Fehler“ oder „Abgelehnt“ mit Ergebnistext und Zeitpunkt zurückschreiben
  6. „Solution löschen“ nicht erledigt (auch zu alt, zu spät übernommen, nicht übernommen): E-Mail an die anfragende Person mit
     Status, Grund, Environment und Begründung (ab 1.4.0.0); scheitert die E-Mail, steht das im Ergebnis. Bei „Erledigt“ keine E-Mail.
     Ließ sich das Ergebnis bzw. der Fehlervermerk nicht zurückschreiben, endet der Lauf als „Fehlgeschlagen“ (auch bei „zu alt“ und
     „zu spät übernommen“, die sonst als „Abgebrochen“ enden).
  Benachrichtigungen („mailnotice“) sperren keine Ressource – für sie gilt die 30-Minuten-Frist nicht.
"""
import io
import json
import os
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
# Aufträge, die älter sind, führt der Flow nicht mehr aus (das Cockpit gibt die Ressource nach 30 Minuten wieder frei – hasOpenRequest)
MAX_AGE_MINUTES = 30
VERSION = '1.5.0.0'
SOLUTION = 'CoECockpitAktionen'
FLOW_ID = '7c0c0c4a-3b1e-4f6a-9d2e-5a1b2c3d4e01'
FLOW_NAME = 'CoE Cockpit | Aktion ausführen'
FLOW_FILE = f'CoECockpit-Aktionausfuehren-{FLOW_ID.upper()}.json'

# ---------- Umgebungsvariablen ----------
ENV_VARS = [
    ('coeck_CockpitSiteUrl', 'CoE Cockpit – SharePoint-Website',
     'URL der SharePoint-Website, auf der das CoE Cockpit eingebunden ist und die Liste „CoE Cockpit Aktionen“ liegt, z. B. https://contoso.sharepoint.com/sites/powerplatform', None),
    ('coeck_ActionListName', 'CoE Cockpit – Name der Aktionsliste',
     'Titel oder ID der SharePoint-Liste mit den Aufträgen (Standard: CoE Cockpit Aktionen).', 'CoE Cockpit Aktionen'),
    ('coeck_PurgeMonths', 'CoE Cockpit – Mindestalter für Bereinigung (Monate)',
     'Nur für „Solution samt ungenutzten Komponenten löschen“ (ab 1.5.0.0): Solution und Komponenten müssen seit mindestens so vielen Monaten '
     'unverändert sein (mindestens 3; Standard 8 – wie „Inaktiv seit“ in den Webpart-Einstellungen).', '8'),
    ('coeck_AdminGroupName', 'CoE Cockpit – SharePoint-Gruppe',
     'Nur Aufträge von Mitgliedern dieser SharePoint-Gruppe werden ausgeführt (dieselbe Gruppe wie in den Webpart-Eigenschaften, Standard: CoE Cockpit Admins).', 'CoE Cockpit Admins'),
]
P_SITE = "@parameters('CoE Cockpit – SharePoint-Website (coeck_CockpitSiteUrl)')"
P_LIST = "parameters('CoE Cockpit – Name der Aktionsliste (coeck_ActionListName)')"
P_GROUP = "parameters('CoE Cockpit – SharePoint-Gruppe (coeck_AdminGroupName)')"
P_MONTHS = "parameters('CoE Cockpit – Mindestalter für Bereinigung (Monate) (coeck_PurgeMonths)')"

# ---------- Verbindungsreferenzen ----------
CONN = {
    'sp': ('shared_sharepointonline', 'coeck_SharePoint', 'CoE Cockpit – SharePoint', 'Liest Aufträge aus der Liste „CoE Cockpit Aktionen“ und schreibt das Ergebnis zurück.'),
    'dv': ('shared_commondataserviceforapps', 'coeck_Dataverse', 'CoE Cockpit – Dataverse',
           'Löscht Solutions (ab 1.5.0.0 auf Wunsch samt ungenutzten Flows, Umgebungsvariablen und Verbindungsreferenzen) im Ziel-Environment '
           '(Dienstkonto mit System Administrator dort) und aktualisiert das CoE-Inventar.'),
    'mail': ('shared_office365', 'coeck_Office365Outlook', 'CoE Cockpit – Office 365 Outlook',
             'Schickt der Person, die einen Auftrag angelegt hat, eine E-Mail, wenn eine Solution bzw. ihre Komponenten nicht gelöscht wurden (Postfach des Dienstkontos).'),
}


def api(key):
    return f'/providers/Microsoft.PowerApps/apis/{CONN[key][0]}'


def op(key, operation, params, run_after=None, retry=False):
    a = {
        'type': 'OpenApiConnection',
        'inputs': {
            'host': {'connectionName': CONN[key][0], 'operationId': operation, 'apiId': api(key)},
            'parameters': params,
            'authentication': "@parameters('$authentication')"
        }
    }
    if retry:
        a['inputs']['retryPolicy'] = {'type': 'exponential', 'count': 4, 'interval': 'PT15S'}
    if run_after is not None:
        a['runAfter'] = run_after
    return a


def sp_http(method, uri, body=None, run_after=None, merge=False, if_match='*', accept='application/json;odata=nometadata', retry=False):
    headers = {'Accept': accept, 'Content-Type': 'application/json;odata=nometadata'}
    if merge:
        headers.update({'IF-MATCH': if_match, 'X-HTTP-Method': 'MERGE'})
    params = {'dataset': P_SITE, 'parameters/method': method, 'parameters/uri': uri, 'parameters/headers': headers}
    if body is not None:
        params['parameters/body'] = body
    return op('sp', 'HttpRequest', params, run_after, retry)


def set_var(name, value, run_after=None):
    a = {'type': 'SetVariable', 'inputs': {'name': name, 'value': value}}
    if run_after is not None:
        a['runAfter'] = run_after
    return a


def append_var(name, value, run_after=None):
    a = {'type': 'AppendToStringVariable', 'inputs': {'name': name, 'value': value}}
    if run_after is not None:
        a['runAfter'] = run_after
    return a


def err_of(action):
    """Fehlermeldung einer fehlgeschlagenen Aktion."""
    return (f"@{{coalesce(body('{action}')?['error']?['message'], body('{action}')?['message'], "
            f"actions('{action}')?['error']?['message'], 'Aktion {action} ist fehlgeschlagen.')}}")


# Werte aus dem Auftrag
ACTION = "@triggerOutputs()?['body/Action']"
RTYPE = "triggerOutputs()?['body/ResourceType']"
RID = "@triggerOutputs()?['body/ResourceId']"
COEID = "@triggerOutputs()?['body/CoeRecordId']"


def lit(text):
    """Zeichenkette als Literal in einem Ausdruck (einfache Anführungszeichen verdoppelt)."""
    return "'" + text.replace("'", "''") + "'"


def html(expr):
    """Ausdruck als HTML-Text: &, <, > maskiert, Zeilenumbrüche als <br> (Inhalt stammt aus dem Auftrag)."""
    return (f"replace(replace(replace(replace(coalesce({expr}, ''), '&', '&amp;'), '<', '&lt;'), '>', '&gt;'), "
            "decodeUriComponent('%0A'), '<br>')")


# E-Mails gehen nur an die Person, die den Auftrag angelegt hat (Erstellt von) – nie an eine Adresse aus dem Auftrag
AUTHOR_MAIL = "triggerOutputs()?['body/Author/Email']"
MAIL_FOOT = ("<p style=\"color:#605e5c;font-size:12px\">Automatische Nachricht des Flows „CoE Cockpit | Aktion ausführen“ "
             "(Liste „CoE Cockpit Aktionen“, Eintrag @{triggerOutputs()?['body/ID']}).</p></div>")
MAIL_HEAD = "<div style=\"font-family:Segoe UI,Arial,sans-serif;font-size:14px\">"
# Auftrag in der Liste – Liste über Titel oder ID (GUID) ansprechen
LIST_SEG = (f"@{{if(equals(length(trim({P_LIST})), 36), concat('lists(guid''', trim({P_LIST}), ''')'), "
            f"concat('lists/getbytitle(''', replace(trim({P_LIST}), '''', ''''''), ''')'))}}")
ITEM_URI = f"_api/web/{LIST_SEG}/items(@{{triggerOutputs()?['body/ID']}})"


def send_mail(subject, body, run_after=None):
    """Office 365 Outlook „E-Mail senden (V2)“ an die anfragende Person (Standard-Wiederholung des Connectors)."""
    return op('mail', 'SendEmailV2', {
        'emailMessage/To': f'@{AUTHOR_MAIL}',
        'emailMessage/Subject': subject,
        'emailMessage/Body': body,
        'emailMessage/Importance': 'Normal'
    }, run_after)


def sol_fail_mail(name, status_expr, text_expr, run_after, cond=None, codes=('soldelete', 'solpurgeflow')):
    """
    „Solution löschen“ nicht ausgeführt (Abgelehnt/Fehler): E-Mail an die anfragende Person. Nur für diese Aktion und nur mit bekannter
    Adresse; status_expr/text_expr sind Ausdrücke ohne @ (text_expr = Ergebnistext, wie er im Auftrag steht). Scheitert die E-Mail, wird
    das an den Ergebnistext angehängt. cond: zusätzliche Bedingung.
    """
    body = (MAIL_HEAD
            + "<p>Hallo @{" + html("triggerOutputs()?['body/Author/DisplayName']") + "},</p>"
            + "<p>dein Auftrag <b>„Solution löschen“</b> für die Solution <b>„@{" + html("triggerOutputs()?['body/ResourceName']") + "}“</b> wurde nicht "
            + "ausgeführt – <b>die Solution wurde nicht gelöscht</b>.</p>"
            + "<p><b>Status:</b> @{" + status_expr + "}<br><b>Grund:</b> @{" + html(text_expr) + "}</p>"
            + "<p><b>Environment:</b> @{" + html("triggerOutputs()?['body/EnvironmentId']") + "}<br>"
            + "<b>Auftrag vom:</b> @{convertFromUtc(triggerOutputs()?['body/Created'], 'W. Europe Standard Time', 'dd.MM.yyyy HH:mm')}<br>"
            + "<b>Begründung:</b> @{" + html("triggerOutputs()?['body/Reason']") + "}</p>"
            + MAIL_FOOT)
    err = err_of(f'{name}_senden')[2:-1]
    note = (f"@string(addProperty(json('{{}}'), 'Result', concat({text_expr}, ' (E-Mail-Benachrichtigung an ', {AUTHOR_MAIL}, "
            f"' nicht gesendet: ', {err}, ')')))")
    acts = {
        f'{name}_senden': send_mail("@{concat('CoE Cockpit: Solution „', triggerOutputs()?['body/ResourceName'], '“ nicht gelöscht')}", body),
        f'{name}_Fehler_vermerken': sp_http('POST', ITEM_URI, note, {f'{name}_senden': ['Failed', 'TimedOut']}, merge=True)
    }
    conds = [{'equals': ["@contains(createArray(" + ', '.join(lit(c) for c in codes) + "), triggerOutputs()?['body/Action'])", True]},
             {'equals': [f'@empty({AUTHOR_MAIL})', False]}]
    if cond:
        conds.append(cond)
    return {
        'type': 'If',
        'runAfter': run_after,
        'expression': {'and': conds},
        'actions': acts,
        'else': {'actions': {}}
    }


def end_run(name, run_after, failed_if, message):
    """
    Lauf beenden, ohne auszuführen: „Fehlgeschlagen“, wenn failed_if zutrifft (Ergebnis bzw. Fehlervermerk ließ sich nicht schreiben –
    Benachrichtigung von Power Automate an die Besitzer), sonst „Abgebrochen“.
    """
    return {
        'type': 'If',
        'runAfter': run_after,
        'expression': failed_if,
        'actions': {f'{name}_fehlgeschlagen': {'type': 'Terminate', 'runAfter': {}, 'inputs': {
            'runStatus': 'Failed', 'runError': {'code': 'ErgebnisNichtZurueckgeschrieben', 'message': message}}}},
        'else': {'actions': {f'{name}_abbrechen': {'type': 'Terminate', 'runAfter': {}, 'inputs': {'runStatus': 'Cancelled'}}}}
    }


def failed(action):
    """Bedingung: Aktion ist fehlgeschlagen bzw. abgelaufen."""
    return [{'equals': [f"@actions('{action}')?['status']", 'Failed']}, {'equals': [f"@actions('{action}')?['status']", 'TimedOut']}]


def guarded(steps, ok_text, coe_steps=None):
    """
    Folge von Admin-Aktionen; jede Aktion bekommt einen Fehler-Merker. Nach Erfolg: Ergebnistext setzen und
    optional das CoE-Inventar nachziehen (Fehler dort nur als Hinweis).
    steps: [(name, action)] – die Aktionen laufen nacheinander.
    """
    acts = {}
    prev = None
    for name, action in steps:
        action = dict(action)
        if prev:
            action['runAfter'] = {prev: ['Succeeded']}
        else:
            action.pop('runAfter', None)
        acts[name] = action
        acts[f'{name}_Fehler'] = set_var('Fehler', err_of(name), {name: ['Failed', 'TimedOut']})
        prev = name
    acts['Ergebnis_setzen'] = set_var('Ergebnis', ok_text, {prev: ['Succeeded']})
    last = 'Ergebnis_setzen'
    for name, action in (coe_steps or []):
        action = dict(action)
        action['runAfter'] = {last: ['Succeeded']}
        acts[name] = action
        acts[f'{name}_Hinweis'] = append_var('Hinweis', ' (CoE-Inventar nicht aktualisiert: ' + err_of(name) + ')', {name: ['Failed', 'TimedOut']})
        last = name
    return acts




def is_type(t):
    return {'equals': [f'@{RTYPE}', t]}


def _containers(node):
    """Alle Aktions-Container (dicts mit Aktionen) unterhalb eines Aktions-Dicts."""
    yield node
    for a in node.values():
        if not isinstance(a, dict):
            continue
        if 'actions' in a and isinstance(a['actions'], dict):
            yield from _containers(a['actions'])
        if isinstance(a.get('else'), dict) and isinstance(a['else'].get('actions'), dict):
            yield from _containers(a['else']['actions'])
        for c in (a.get('cases') or {}).values():
            yield from _containers(c.get('actions', {}))
        if isinstance(a.get('default'), dict):
            yield from _containers(a['default'].get('actions', {}))


def unique_names(actions, suffix):
    """Logic Apps verlangt eindeutige Aktionsnamen im ganzen Flow → Namen je Fall mit Suffix versehen."""
    names = set()
    for c in _containers(actions):
        names.update(c.keys())
    mapping = {n: f'{n}_{suffix}' for n in names}

    def fix(x):
        if isinstance(x, str):
            for n in sorted(mapping, key=len, reverse=True):
                x = x.replace(f"('{n}')", f"('{mapping[n]}')").replace(f"Aktion {n} ", f"Aktion {mapping[n]} ")
            return x
        if isinstance(x, list):
            return [fix(v) for v in x]
        if isinstance(x, dict):
            out = {}
            for k, v in x.items():
                if k == 'runAfter' and isinstance(v, dict):
                    out[k] = {mapping.get(n, n): st for n, st in v.items()}
                else:
                    out[k] = fix(v)
            return out
        return x

    def rename(container):
        out = {}
        for k, a in container.items():
            a = fix(a)
            if isinstance(a, dict):
                if isinstance(a.get('actions'), dict):
                    a['actions'] = rename(a['actions'])
                if isinstance(a.get('else'), dict) and isinstance(a['else'].get('actions'), dict):
                    a['else']['actions'] = rename(a['else']['actions'])
                for c in (a.get('cases') or {}).values():
                    c['actions'] = rename(c.get('actions', {}))
                if isinstance(a.get('default'), dict):
                    a['default']['actions'] = rename(a['default'].get('actions', {}))
            out[mapping.get(k, k)] = a
        return out

    return rename(actions)


# ---------- Fälle ----------
def case_soldelete():
    """Nicht verwaltete Solution löschen (nur der Container – Komponenten bleiben). EnvironmentId = Dataverse-URL des Environments."""
    org = "@triggerOutputs()?['body/EnvironmentId']"
    acts = {
        'Solution_lesen': op('dv', 'GetItemWithOrganization', {
            'organization': org, 'entityName': 'solutions', 'recordId': RID, '$select': 'uniquename,ismanaged,isvisible'}),
        'Solution_lesen_Fehler': set_var('Fehler', err_of('Solution_lesen'), {'Solution_lesen': ['Failed', 'TimedOut']}),
        'Loeschen_erlaubt': {
            'type': 'If',
            'runAfter': {'Solution_lesen': ['Succeeded']},
            'expression': {'and': [
                {'equals': ["@body('Solution_lesen')?['ismanaged']", False]},
                {'not': {'contains': ["@createArray('default','active','basic','system','crmservicesolution')", "@toLower(coalesce(body('Solution_lesen')?['uniquename'], ''))"]}}
            ]},
            'actions': guarded(
                [('Solution_loeschen', op('dv', 'DeleteRecordWithOrganization', {'organization': org, 'entityName': 'solutions', 'recordId': RID}, retry=True))],
                'Die Solution wurde gelöscht. Ihre Komponenten (Apps, Flows, Tabellen …) bleiben im Environment erhalten.',
                [('CoE_Solution_geloescht', op('dv', 'UpdateRecord', {
                    'entityName': 'admin_solutions', 'recordId': COEID, 'item/admin_solutiondeleted': True, 'item/admin_solutiondeletedon': '@utcNow()'}))]),
            'else': {'actions': {
                'Abgelehnt_verwaltet': set_var('Abgelehnt', 'Verwaltete Solutions und System-Solutions werden nicht gelöscht (Deinstallation nur über das Admin Center bzw. ALM).')
            }}
        }
    }
    return {'Nur_Solution': {
        'type': 'If', 'expression': is_type('solution'), 'actions': acts,
        'else': {'actions': {'Abgelehnt_keine_Solution': set_var('Abgelehnt', 'Diese Aktion gibt es nur für Solutions.')}}
    }}


def case_mailnotice():
    """
    Benachrichtigung des Webparts (z. B. nach „Solution gesamt löschen“: was nicht gelöscht wurde bzw. erhalten blieb): E-Mail an die Person,
    die den Eintrag angelegt hat – nie an eine andere Adresse. Betreff = ResourceName, Text = Reason (reiner Text, wird maskiert).
    """
    body = (MAIL_HEAD
            + "<p>Hallo @{" + html("triggerOutputs()?['body/Author/DisplayName']") + "},</p>"
            + "<p>@{" + html("triggerOutputs()?['body/Reason']") + "}</p>"
            + MAIL_FOOT)
    return {'Adresse_bekannt': {
        'type': 'If',
        'expression': {'equals': [f'@empty({AUTHOR_MAIL})', False]},
        'actions': {
            'Benachrichtigung_senden': send_mail("@{concat('CoE Cockpit: ', triggerOutputs()?['body/ResourceName'])}", body),
            'Benachrichtigung_Fehler': set_var('Fehler', "@{concat('E-Mail nicht gesendet: ', " + err_of('Benachrichtigung_senden')[2:-1] + ")}",
                                               {'Benachrichtigung_senden': ['Failed', 'TimedOut']}),
            'Benachrichtigung_gesendet': set_var('Ergebnis', f"@{{concat('E-Mail an ', {AUTHOR_MAIL}, ' gesendet.')}}",
                                                 {'Benachrichtigung_senden': ['Succeeded']})
        },
        'else': {'actions': {
            'Keine_Adresse': set_var('Fehler', 'E-Mail nicht gesendet: Die E-Mail-Adresse der Person, die den Eintrag angelegt hat, ist nicht bekannt.')
        }}
    }}


# ---------- Solution samt ungenutzten Komponenten löschen (ab 1.5.0.0, Aktion „solpurgeflow“) ----------
# Läuft NICHT im Switch, sondern als eigener Block auf oberster Ebene („Bereinigung“): Power Automate erlaubt höchstens 8 verschachtelte
# Container; die Prüfungen je Komponente brauchen selbst vier. Der Switch-Fall setzt nur die Variable „Purge“.
ORG = "@triggerOutputs()?['body/EnvironmentId']"
RID_X = "triggerOutputs()?['body/ResourceId']"
NEUTRAL_IDS = "createArray('fd140aaf-4df4-11dd-bd17-0019b9312238','fd140aae-4df4-11dd-bd17-0019b9312238')"
NEUTRAL_NAMES = "createArray('default','active','basic')"
# reine Metadaten/Struktur – kein Code, der Umgebungsvariablen oder Verbindungsreferenzen nutzen könnte
METADATA_TYPES = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 16, 17, 18, 20, 21, 22, 23, 24, 25, 26, 59, 60, 62, 63, 65, 70, 71, 80]
PURGE_MAX = 300
SECRET_TYPE = 100000005


def dv_list(entity, select, filter_expr, top=None, expand=None, run_after=None):
    p = {'organization': ORG, 'entityName': entity, '$select': select, '$filter': filter_expr}
    if top:
        p['$top'] = top
    if expand:
        p['$expand'] = expand
    return op('dv', 'ListRecordsWithOrganization', p, run_after, retry=True)


def dv_get(entity, rid, select, expand=None, run_after=None, retry=True):
    p = {'organization': ORG, 'entityName': entity, 'recordId': rid, '$select': select}
    if expand:
        p['$expand'] = expand
    return op('dv', 'GetItemWithOrganization', p, run_after, retry=retry)


def append_arr(name, value, run_after=None):
    a = {'type': 'AppendToArrayVariable', 'inputs': {'name': name, 'value': value}}
    if run_after is not None:
        a['runAfter'] = run_after
    return a


def not_neutral(src):
    """Query: Zeilen aus solutioncomponents ohne die neutralen Container (Default/Active/Basic)."""
    return {'type': 'Query', 'inputs': {'from': f"@coalesce(body('{src}')?['value'], createArray())", 'where':
            f"@not(or(contains({NEUTRAL_IDS}, toLower(coalesce(item()?['_solutionid_value'], ''))), "
            f"contains({NEUTRAL_NAMES}, toLower(coalesce(item()?['solutionid']?['uniquename'], '')))))"},
            'runAfter': {src: ['Succeeded']}}


def stop(name, text_expr, run_after):
    """
    Bereinigung anhalten: Grund in „Halt“. Jeder Weg setzt Halt höchstens einmal und nur, solange Halt leer ist (alle Prüfungen und
    Löschungen laufen nur bei leerem Halt) – ein Selbstbezug in „Variable festlegen“ ist in Power Automate nicht erlaubt.
    """
    return set_var('Halt', f"@{{{text_expr}}}", run_after)


def purge_item(p, loop, entity, pk, select, label, ok_cond, kept_reason, record_keep, dep_extra='', extras=None, extra_cond=None,
               pre_delete=None, keep_why="'wird noch verwendet'"):
    """
    Eine Komponente prüfen und ggf. löschen (in einer Schleife „loop“, nacheinander). Unmittelbar vor dem Löschen wird neu gelesen:
    unverändert (ok_cond), in keiner anderen Solution (außer Default/Active/Basic), keine Abhängigkeit (Tabelle dependencies) –
    sonst bleibt sie. Lese- bzw. Prüffehler halten die ganze Bereinigung an (die Solution selbst bleibt dann bestehen).
    label/ok_cond/kept_reason: Ausdrücke ohne @ (b = body des Neu-Lesens).
    """
    rid = f"items('{loop}')"
    b = f"body('{p}_lesen')"
    lbl = label.replace('§B', b).replace('§ID', rid)
    deleted = {f'{p}_weg_id': append_arr('GeloeschtIds', f"@{rid}"),
               f'{p}_weg_text': append_arr('Geloescht', f"@{{concat({lbl}, ' (war bereits gelöscht)')}}", {f'{p}_weg_id': ['Succeeded']})}
    checks = {
        f'{p}_andere': dv_list('solutioncomponents', 'objectid,_solutionid_value',
                               f"@{{concat('objectid eq ', {rid}, ' and _solutionid_value ne ', {RID_X})}}", 50, 'solutionid($select=uniquename)'),
        f'{p}_andere_echt': not_neutral(f'{p}_andere'),
    }
    last = f'{p}_andere_echt'
    for k, a in (extras or {}).items():
        a = dict(a)
        a['runAfter'] = {last: ['Succeeded']}
        checks[k] = a
        last = k
    checks[f'{p}_abh'] = dv_list('dependencies', 'dependentcomponentobjectid,dependentcomponenttype',
                                 f"@{{concat('requiredcomponentobjectid eq ', {rid}{dep_extra})}}", 20, None, {last: ['Succeeded']})
    checks[f'{p}_pruef_halt'] = stop(f'{p}_pruef_halt', f"concat('Prüfung von ', {lbl}, ' fehlgeschlagen – nichts weiter gelöscht.')",
                                     {f'{p}_abh': ['Failed', 'TimedOut', 'Skipped']})
    free = {'and': [{'equals': [f"@length(body('{p}_andere_echt'))", 0]},
                    {'equals': [f"@length(coalesce(body('{p}_abh')?['value'], createArray()))", 0]}]}
    if extra_cond:
        free['and'].append(extra_cond)
    dele = {}
    lastd = None
    for k, a in (pre_delete or {}).items():
        a = dict(a)
        a['runAfter'] = {lastd: ['Succeeded']} if lastd else {}
        dele[k] = a
        lastd = k
    dele[f'{p}_loeschen'] = op('dv', 'DeleteRecordWithOrganization', {'organization': ORG, 'entityName': entity, 'recordId': f"@{rid}"},
                               {lastd: ['Succeeded']} if lastd else None, retry=True)
    if lastd:
        dele[f'{p}_sicherung_halt'] = stop(f'{p}_sicherung_halt', f"concat('Sicherung vor dem Löschen von ', {lbl}, ' ließ sich nicht schreiben.')",
                                           {lastd: ['Failed', 'TimedOut']})
    dele[f'{p}_ok_id'] = append_arr('GeloeschtIds', f"@{rid}", {f'{p}_loeschen': ['Succeeded']})
    dele[f'{p}_ok_text'] = append_arr('Geloescht', f"@{lbl}", {f'{p}_ok_id': ['Succeeded']})
    # Das Dataverse-Konnektor meldet „nicht gefunden“ beim Löschen als Fehler (z. B. bei einer Wiederholung) → neu lesen: 404 = gelöscht
    dele[f'{p}_nachlesen'] = dv_get(entity, f"@{rid}", pk, None, {f'{p}_loeschen': ['Failed', 'TimedOut']}, retry=False)
    dele[f'{p}_nachlesen_weg'] = {
        'type': 'If', 'runAfter': {f'{p}_nachlesen': ['Failed', 'TimedOut']},
        'expression': {'equals': [f"@outputs('{p}_nachlesen')?['statusCode']", 404]},
        'actions': {f'{p}_n_id': append_arr('GeloeschtIds', f"@{rid}"),
                    f'{p}_n_text': append_arr('Geloescht', f"@{lbl}", {f'{p}_n_id': ['Succeeded']})},
        'else': {'actions': {f'{p}_n_halt': stop(f'{p}_n_halt', f"concat('Löschen von ', {lbl}, ' fehlgeschlagen: ', {err_of(p + '_loeschen')[2:-1]})", {})}}
    }
    dele[f'{p}_noch_da'] = stop(f'{p}_noch_da', f"concat('Löschen von ', {lbl}, ' fehlgeschlagen: ', {err_of(p + '_loeschen')[2:-1]})",
                                {f'{p}_nachlesen': ['Succeeded']})
    keep_used = (f"concat({lbl}, ' (', if(greater(length(body('{p}_andere_echt')), 0), concat('auch in Solution „', "
                 f"coalesce(first(body('{p}_andere_echt'))?['solutionid']?['uniquename'], first(body('{p}_andere_echt'))?['_solutionid_value']), '“'), "
                 f"{keep_why}), ')')")
    checks[f'{p}_frei'] = {
        'type': 'If', 'runAfter': {f'{p}_abh': ['Succeeded']}, 'expression': free, 'actions': dele,
        'else': {'actions': {f'{p}_bleibt': append_arr('Bleibt', f"@{keep_used}")} if record_keep else {}}
    }
    return {
        'type': 'If',
        'expression': {'and': [{'equals': ["@empty(variables('Halt'))", True]},
                               {'equals': [f"@contains(variables('GeloeschtIds'), {rid})", False]}]},
        'actions': {
            f'{p}_lesen': dv_get(entity, f"@{rid}", select),
            f'{p}_schon_weg': {
                'type': 'If', 'runAfter': {f'{p}_lesen': ['Failed', 'TimedOut']},
                'expression': {'equals': [f"@outputs('{p}_lesen')?['statusCode']", 404]},
                'actions': deleted,
                'else': {'actions': {f'{p}_lese_halt': stop(f'{p}_lese_halt', f"concat({lbl}, ' ließ sich nicht lesen: ', {err_of(p + '_lesen')[2:-1]})", {})}}
            },
            f'{p}_unveraendert': {
                'type': 'If', 'runAfter': {f'{p}_lesen': ['Succeeded']},
                'expression': {'equals': [f"@{ok_cond.replace('§B', b)}", True]},
                'actions': checks,
                'else': {'actions': {f'{p}_geaendert': append_arr('Bleibt', f"@{{concat({lbl}, ' (', {kept_reason.replace('§B', b)}, ')')}}")}
                         if record_keep else {}}
            }
        },
        'else': {'actions': {}}
    }


def loop(name, items, body_actions, run_after):
    return {'type': 'Foreach', 'foreach': items, 'actions': body_actions, 'runAfter': run_after,
            'runtimeConfiguration': {'concurrency': {'repetitions': 1}}}


def purge_block():
    """Aktionen der Bereinigung (im If „Bereinigung“ auf oberster Ebene)."""
    sol = "body('P_Sol_lesen')"
    cut = "outputs('P_Grenze')"
    months = f"string({P_MONTHS})"
    uniq = f"toLower(coalesce({sol}?['uniquename'], ''))"
    creator = f"{sol}?['createdby']"
    protected = (f"or(contains(createArray('default','active','basic','system','crmservicesolution'), {uniq}), startsWith({uniq}, 'msdyn'), "
                 f"startsWith({uniq}, 'msft'), startsWith({uniq}, 'mspp'), startsWith({uniq}, 'adx'), startsWith({uniq}, 'centerofexcellence'), "
                 f"startsWith({uniq}, 'coecockpitaktionen'), startsWith(toLower(coalesce({sol}?['publisherid']?['uniquename'], '')), 'microsoft'), "
                 f"equals(toLower(coalesce({sol}?['friendlyname'], '')), 'common data services default solution'))")
    creator_gone = (f"and(not(empty({creator})), empty({creator}?['applicationid']), not(empty({creator}?['azureactivedirectoryobjectid'])), "
                    f"equals({creator}?['isdisabled'], true), contains(createArray(0, 1, 2), {creator}?['accessmode']), "
                    f"not(contains(createArray('system', 'integration'), toLower(coalesce({creator}?['fullname'], '')))))")
    reasons = ("@createArray("
               f"if(equals({sol}?['ismanaged'], false), '', 'Die Solution ist verwaltet (managed) – Deinstallation nur über das Admin Center bzw. ALM.'), "
               f"if(equals({sol}?['isvisible'], false), 'Unsichtbare System-Solution.', ''), "
               f"if(empty({sol}?['_parentsolutionid_value']), '', 'Die Solution ist ein Patch.'), "
               f"if({protected}, 'System- bzw. geschützte Solution.', ''), "
               f"if(and(not(empty({sol}?['modifiedon'])), lessOrEquals(ticks(coalesce({sol}?['modifiedon'], utcNow())), ticks({cut}))), '', "
               f"concat('Die Solution wurde in den letzten ', {months}, ' Monaten geändert.')), "
               f"if({creator_gone}, '', 'Der Ersteller der Solution ist im Environment noch aktiv (bzw. kein deaktivierter Benutzer).'))")
    meta_types = 'createArray(' + ', '.join(str(t) for t in METADATA_TYPES) + ', 29, 380, 381)'
    comps = "coalesce(body('P_Komponenten')?['value'], createArray())"
    crtype = "coalesce(first(coalesce(body('P_CR_Typ')?['value'], createArray()))?['solutioncomponenttype'], -1)"

    reads = {
        'P_Patches': dv_list('solutions', 'solutionid',
                             f"@{{concat('_parentsolutionid_value eq ', {RID_X}, ' or uniquename eq ''', replace(coalesce({sol}?['uniquename'], ''), '''', ''''''), '_Upgrade''')}}",
                             1),
        'P_Komponenten': dv_list('solutioncomponents', 'objectid,componenttype', f"@{{concat('_solutionid_value eq ', {RID_X})}}", PURGE_MAX + 1, None,
                                 {'P_Patches': ['Succeeded']}),
        'P_CR_Typ': dv_list('solutioncomponentdefinitions', 'solutioncomponenttype', "primaryentityname eq 'connectionreference'", 1, None,
                            {'P_Komponenten': ['Succeeded']}),
        'P_Lesefehler': set_var('Fehler', "@{concat('Die Komponenten der Solution ließen sich nicht lesen: ', coalesce(body('P_Patches')?['error']?['message'], "
                                          "body('P_Komponenten')?['error']?['message'], body('P_CR_Typ')?['error']?['message'], 'unbekannter Fehler'))}",
                                {'P_CR_Typ': ['Failed', 'TimedOut', 'Skipped']}),
        'P_Flows_q': {'type': 'Query', 'runAfter': {'P_CR_Typ': ['Succeeded']},
                      'inputs': {'from': f"@{comps}", 'where': "@equals(item()?['componenttype'], 29)"}},
        'P_EV_q': {'type': 'Query', 'runAfter': {'P_Flows_q': ['Succeeded']},
                   'inputs': {'from': f"@{comps}", 'where': "@equals(item()?['componenttype'], 380)"}},
        'P_CR_q': {'type': 'Query', 'runAfter': {'P_EV_q': ['Succeeded']},
                   'inputs': {'from': f"@{comps}", 'where': f"@equals(item()?['componenttype'], {crtype})"}},
        'P_Flows_s': {'type': 'Select', 'runAfter': {'P_CR_q': ['Succeeded']}, 'inputs': {'from': "@body('P_Flows_q')", 'select': "@toLower(item()?['objectid'])"}},
        'P_EV_s': {'type': 'Select', 'runAfter': {'P_Flows_s': ['Succeeded']}, 'inputs': {'from': "@body('P_EV_q')", 'select': "@toLower(item()?['objectid'])"}},
        'P_CR_s': {'type': 'Select', 'runAfter': {'P_EV_s': ['Succeeded']}, 'inputs': {'from': "@body('P_CR_q')", 'select': "@toLower(item()?['objectid'])"}},
        'P_Andere_q': {'type': 'Query', 'runAfter': {'P_CR_s': ['Succeeded']},
                       'inputs': {'from': f"@{comps}", 'where': f"@and(not(contains({meta_types}, item()?['componenttype'])), not(equals(item()?['componenttype'], {crtype})))"}},
        'P_Umfang': {
            'type': 'If', 'runAfter': {'P_Andere_q': ['Succeeded']},
            'expression': {'and': [{'equals': ["@length(coalesce(body('P_Patches')?['value'], createArray()))", 0]},
                                   {'lessOrEquals': [f"@length({comps})", PURGE_MAX]}]},
            'actions': {
                'P_set_flows': set_var('FlowIDs', "@body('P_Flows_s')", {}),
                'P_set_ev': set_var('EVIDs', "@body('P_EV_s')", {'P_set_flows': ['Succeeded']}),
                'P_set_cr': set_var('CRIDs', "@body('P_CR_s')", {'P_set_ev': ['Succeeded']}),
                'P_set_andere': set_var('AndereN', "@length(body('P_Andere_q'))", {'P_set_cr': ['Succeeded']}),
                'P_set_bereit': set_var('Bereit', True, {'P_set_andere': ['Succeeded']})
            },
            'else': {'actions': {'P_zu_gross': set_var('Abgelehnt', "@{if(greater(length(coalesce(body('P_Patches')?['value'], createArray())), 0), "
                                                                    "'Nicht gelöscht: Zur Solution gibt es Patches bzw. ein offenes Upgrade.', "
                                                                    f"'Nicht gelöscht: Die Solution hat mehr als {PURGE_MAX} Komponenten – bitte im Cockpit („Solution gesamt löschen“) bzw. von Hand bereinigen.')}}")}}
        }
    }

    acts = {
        'P_Sol_lesen': dv_get('solutions', f"@{RID_X}", 'solutionid,uniquename,friendlyname,ismanaged,isvisible,modifiedon,_parentsolutionid_value',
                              'publisherid($select=uniquename),createdby($select=fullname,applicationid,isdisabled,azureactivedirectoryobjectid,accessmode)', {}),
        'P_Sol_Fehler': set_var('Fehler', "@{concat('Die Solution ließ sich nicht lesen: ', " + err_of('P_Sol_lesen')[2:-1] + ")}", {'P_Sol_lesen': ['Failed', 'TimedOut']}),
        'P_Grenze': {'type': 'Compose', 'runAfter': {'P_Sol_lesen': ['Succeeded']},
                     'inputs': f"@addToTime(utcNow(), mul(-1, max(3, int({P_MONTHS}))), 'Month')"},
        'P_Grenze_Fehler': set_var('Fehler', 'Die Umgebungsvariable „CoE Cockpit – Mindestalter (Monate)“ (coeck_PurgeMonths) ist keine ganze Zahl.',
                                   {'P_Grenze': ['Failed']}),
        'P_Gruende': {'type': 'Query', 'runAfter': {'P_Grenze': ['Succeeded']}, 'inputs': {'from': reasons, 'where': "@not(empty(item()))"}},
        'P_Freigabe': {
            'type': 'If', 'runAfter': {'P_Gruende': ['Succeeded']},
            'expression': {'equals': ["@length(body('P_Gruende'))", 0]},
            'actions': reads,
            'else': {'actions': {'P_abgelehnt': set_var('Abgelehnt', "@{concat('Nicht gelöscht: ', join(body('P_Gruende'), ' '))}")}}
        }
    }
    after_gate = {'P_Freigabe': ['Succeeded', 'Failed', 'Skipped', 'TimedOut']}

    # Flows: zwei Durchgänge – ein Flow, den ein anderer (zu löschender) Flow aufruft, ist im zweiten Durchgang frei
    flow_sel = 'workflowid,name,category,type,statecode,ismanaged,modifiedon'
    flow_label = "concat('Flow „', coalesce(§B?['name'], §ID), '“')"
    flow_ok = (f"and(equals(§B?['category'], 5), equals(§B?['type'], 1), equals(§B?['statecode'], 0), equals(§B?['ismanaged'], false), "
               f"lessOrEquals(ticks(coalesce(§B?['modifiedon'], utcNow())), ticks({cut})))")
    flow_kept = (f"if(not(equals(§B?['category'], 5)), 'kein Cloud-Flow', if(not(equals(§B?['type'], 1)), 'Vorlage', "
                 f"if(not(equals(§B?['statecode'], 0)), 'eingeschaltet', if(equals(§B?['ismanaged'], false), "
                 f"concat('in den letzten ', {months}, ' Monaten geändert'), 'verwaltet'))))")
    for n, rec in (('1', False), ('2', True)):
        lp = f'P_Flows{n}'
        acts[lp] = loop(lp, "@variables('FlowIDs')", {f'P_F{n}': purge_item(f'P_F{n}', lp, 'workflows', 'workflowid', flow_sel, flow_label, flow_ok,
                                                                          flow_kept, rec)},
                        after_gate if n == '1' else {'P_Flows1': ['Succeeded', 'Failed', 'TimedOut']})

    # Umgebungsvariablen und Verbindungsreferenzen nur, wenn alle Flows der Solution weg sind und kein Code (Apps, Plug-ins, Web-Ressourcen,
    # Bots …) in ihr bleibt – sonst könnten sie noch gelesen werden, ohne dass Dataverse das als Abhängigkeit kennt
    rest_ok = ("and(empty(variables('Halt')), variables('Bereit'), equals(variables('AndereN'), 0), "
               "equals(length(intersection(variables('FlowIDs'), variables('GeloeschtIds'))), length(variables('FlowIDs'))))")
    acts['P_Rest_frei'] = {'type': 'Compose', 'runAfter': {'P_Flows2': ['Succeeded', 'Failed', 'TimedOut']}, 'inputs': f"@{rest_ok}"}

    ev_sel = 'environmentvariabledefinitionid,schemaname,displayname,defaultvalue,type,ismanaged,modifiedon'
    ev_label = "concat('Umgebungsvariable „', coalesce(§B?['schemaname'], §ID), '“')"
    plain_ok = f"and(equals(§B?['ismanaged'], false), lessOrEquals(ticks(coalesce(§B?['modifiedon'], utcNow())), ticks({cut})))"
    plain_kept = f"if(equals(§B?['ismanaged'], false), concat('in den letzten ', {months}, ' Monaten geändert'), 'verwaltet')"
    # Geheimnisse (Azure Key Vault) bleiben immer: die Sicherung enthielte den Verweis nicht – bitte von Hand prüfen
    ev_ok = f"and({plain_ok}, not(equals(§B?['type'], {SECRET_TYPE})))"
    ev_kept = (f"if(equals(§B?['type'], {SECRET_TYPE}), 'Geheimnis (Azure Key Vault) – bitte von Hand prüfen und löschen', "
               f"if(equals(§B?['ismanaged'], false), concat('in den letzten ', {months}, ' Monaten geändert'), 'verwaltet'))")
    rid_ev = "items('P_EV')"
    ev_extras = {
        # alle Werte dieser Definition: keiner darf (außer in Default/Active) in einer anderen Solution liegen – sonst bleibt die Definition
        'P_E_werte': dv_list('environmentvariablevalues', 'environmentvariablevalueid,value,modifiedon',
                             f"@{{concat('_environmentvariabledefinitionid_value eq ', {rid_ev})}}", 50),
        'P_E_werte_ids': {'type': 'Select', 'inputs': {'from': "@coalesce(body('P_E_werte')?['value'], createArray())",
                                                         'select': "@concat('objectid eq ', item()?['environmentvariablevalueid'])"}},
        'P_E_werte_andere': dv_list('solutioncomponents', 'objectid,_solutionid_value',
                                    f"@{{concat('componenttype eq 381 and _solutionid_value ne ', {RID_X}, ' and (', "
                                    "if(empty(body('P_E_werte_ids')), 'objectid eq 00000000-0000-0000-0000-000000000000', join(body('P_E_werte_ids'), ' or ')), ')')}",
                                    50, 'solutionid($select=uniquename)'),
        'P_E_werte_echt': not_neutral('P_E_werte_andere'),
        'P_E_werte_txt': {'type': 'Select', 'inputs': {'from': "@coalesce(body('P_E_werte')?['value'], createArray())",
                                                         'select': "@coalesce(item()?['value'], '')"}},
        # ein Wert, der in den letzten X Monaten gesetzt bzw. geändert wurde, zeigt Nutzung – dann bleibt die Variable
        'P_E_werte_neu': {'type': 'Query', 'inputs': {'from': "@coalesce(body('P_E_werte')?['value'], createArray())",
                                                        'where': f"@greater(ticks(coalesce(item()?['modifiedon'], utcNow())), ticks({cut}))"}},
    }
    ev_keep_why = (f"if(greater(length(body('P_E_werte_neu')), 0), concat('Wert in den letzten ', {months}, ' Monaten geändert'), "
                   "if(greater(length(body('P_E_werte_echt')), 0), 'Wert liegt auch in einer anderen Solution', 'wird noch verwendet'))")
    ev_backup_entry = (f"@{{concat(body('P_E_lesen')?['schemaname'], ' – Standard: ', if(equals(body('P_E_lesen')?['type'], {SECRET_TYPE}), '(Geheimnis)', "
                       "coalesce(body('P_E_lesen')?['defaultvalue'], '–')), '; aktueller Wert: ', if(equals(body('P_E_lesen')?['type'], "
                       f"{SECRET_TYPE}), '(Geheimnis)', if(empty(body('P_E_werte_txt')), '–', join(body('P_E_werte_txt'), ' | '))), ' ¦ ')}}")
    backup_body = ("@{string(addProperty(json('{}'), 'Result', concat('In Arbeit – Sicherung der Umgebungsvariablen vor dem Löschen: ', "
                   "variables('Sicherung'))))}")
    ev_pre = {
        'P_E_sichern': append_var('Sicherung', ev_backup_entry),
        'P_E_sicherung_schreiben': sp_http('POST', ITEM_URI, backup_body, merge=True, retry=True),
    }
    acts['P_EV'] = loop('P_EV', "@if(outputs('P_Rest_frei'), variables('EVIDs'), createArray())",
                        {'P_E': purge_item('P_E', 'P_EV', 'environmentvariabledefinitions', 'environmentvariabledefinitionid', ev_sel, ev_label,
                                           ev_ok, ev_kept, True, ", ' and dependentcomponenttype ne 381'", ev_extras,
                                           {'and': [{'equals': ["@length(body('P_E_werte_echt'))", 0]},
                                                    {'equals': ["@length(body('P_E_werte_neu'))", 0]}]}, ev_pre, ev_keep_why)},
                        {'P_Rest_frei': ['Succeeded']})
    cr_sel = 'connectionreferenceid,connectionreferencelogicalname,connectionreferencedisplayname,ismanaged,modifiedon'
    cr_label = "concat('Verbindungsreferenz „', coalesce(§B?['connectionreferencedisplayname'], §B?['connectionreferencelogicalname'], §ID), '“')"
    acts['P_CR'] = loop('P_CR', "@if(outputs('P_Rest_frei'), variables('CRIDs'), createArray())",
                        {'P_C': purge_item('P_C', 'P_CR', 'connectionreferences', 'connectionreferenceid', cr_sel, cr_label, plain_ok, plain_kept, True)},
                        {'P_EV': ['Succeeded', 'Failed', 'TimedOut']})
    acts['P_Rest_bleibt'] = {
        'type': 'If', 'runAfter': {'P_CR': ['Succeeded', 'Failed', 'TimedOut']},
        'expression': {'and': [{'equals': ["@outputs('P_Rest_frei')", False]}, {'equals': ["@variables('Bereit')", True]},
                               {'greater': ["@add(length(variables('EVIDs')), length(variables('CRIDs')))", 0]}]},
        'actions': {'P_Rest_bleibt_text': append_arr('Bleibt', "@{concat(string(length(variables('EVIDs'))), ' Umgebungsvariable(n) und ', "
                                                               "string(length(variables('CRIDs'))), ' Verbindungsreferenz(en) (in der Solution bleiben Flows, Apps "
                                                               "oder anderer Code, die sie nutzen könnten)')}")},
        'else': {'actions': {}}
    }
    summary = ("concat(' Gelöscht: ', if(empty(variables('Geloescht')), 'keine Komponenten', join(variables('Geloescht'), '; ')), '. Bleibt: ', "
               "if(empty(variables('Bleibt')), 'nichts', join(variables('Bleibt'), '; ')), '.', if(empty(variables('Sicherung')), '', "
               "concat(' Sicherung der Umgebungsvariablen: ', variables('Sicherung'))))")
    acts['P_Container'] = {
        'type': 'If', 'runAfter': {'P_Rest_bleibt': ['Succeeded', 'Failed', 'TimedOut']},
        'expression': {'and': [{'equals': ["@variables('Bereit')", True]}, {'equals': ["@empty(variables('Halt'))", True]}]},
        'actions': {
            'P_Sol_nochmal': dv_get('solutions', f"@{RID_X}", 'solutionid,ismanaged,_parentsolutionid_value', None, {}),
            'P_Sol_nochmal_halt': stop('P_Sol_nochmal_halt', "concat('Die Solution ließ sich vor dem Löschen nicht erneut lesen: ', "
                                       + err_of('P_Sol_nochmal')[2:-1] + ")", {'P_Sol_nochmal': ['Failed', 'TimedOut']}),
            'P_Sol_noch_ok': {
                'type': 'If', 'runAfter': {'P_Sol_nochmal': ['Succeeded']},
                'expression': {'and': [{'equals': ["@body('P_Sol_nochmal')?['ismanaged']", False]},
                                       {'equals': ["@empty(body('P_Sol_nochmal')?['_parentsolutionid_value'])", True]}]},
                'actions': {
                    'P_Sol_loeschen': op('dv', 'DeleteRecordWithOrganization', {'organization': ORG, 'entityName': 'solutions', 'recordId': f"@{RID_X}"},
                                         retry=True),
                    'P_Sol_ok': set_var('SolWeg', True, {'P_Sol_loeschen': ['Succeeded']}),
                    # „nicht gefunden“ beim Löschen (z. B. nach einer Wiederholung) → neu lesen: 404 = die Solution ist gelöscht
                    'P_Sol_nachlesen': dv_get('solutions', f"@{RID_X}", 'solutionid', None, {'P_Sol_loeschen': ['Failed', 'TimedOut']}, retry=False),
                    'P_Sol_nachlesen_weg': {
                        'type': 'If', 'runAfter': {'P_Sol_nachlesen': ['Failed', 'TimedOut']},
                        'expression': {'equals': ["@outputs('P_Sol_nachlesen')?['statusCode']", 404]},
                        'actions': {'P_Sol_n_weg': set_var('SolWeg', True, {})},
                        'else': {'actions': {'P_Sol_n_halt': stop('P_Sol_n_halt', "concat('Die Solution selbst ließ sich nicht löschen: ', "
                                                                  + err_of('P_Sol_loeschen')[2:-1] + ")", {})}}
                    },
                    'P_Sol_loeschen_halt': stop('P_Sol_loeschen_halt', "concat('Die Solution selbst ließ sich nicht löschen: ', "
                                                + err_of('P_Sol_loeschen')[2:-1] + ")", {'P_Sol_nachlesen': ['Succeeded']}),
                    'P_Sol_fertig': {
                        'type': 'If',
                        'runAfter': {'P_Sol_ok': ['Succeeded', 'Skipped'], 'P_Sol_nachlesen_weg': ['Succeeded', 'Skipped', 'Failed'],
                                     'P_Sol_loeschen_halt': ['Succeeded', 'Skipped']},
                        'expression': {'equals': ["@variables('SolWeg')", True]},
                        'actions': {
                            'P_Ergebnis': set_var('Ergebnis', f"@{{concat('Die Solution wurde gelöscht.', {summary}, ' Verbindungen (Connections) selbst bleiben bestehen.')}}",
                                                  {}),
                            'P_CoE': op('dv', 'UpdateRecord', {'entityName': 'admin_solutions', 'recordId': COEID, 'item/admin_solutiondeleted': True,
                                                               'item/admin_solutiondeletedon': '@utcNow()'}, {'P_Ergebnis': ['Succeeded']}),
                            'P_CoE_Hinweis': append_var('Hinweis', ' (CoE-Inventar nicht aktualisiert: ' + err_of('P_CoE') + ')', {'P_CoE': ['Failed', 'TimedOut']})
                        },
                        'else': {'actions': {}}
                    }
                },
                'else': {'actions': {'P_Sol_geaendert': stop('P_Sol_geaendert', "'Die Solution ist inzwischen verwaltet bzw. ein Patch.'", {})}}
            }
        },
        'else': {'actions': {}}
    }
    acts['P_Abschluss'] = {
        'type': 'If', 'runAfter': {'P_Container': ['Succeeded', 'Failed', 'TimedOut']},
        'expression': {'equals': ["@empty(variables('Halt'))", False]},
        'actions': {'P_Fehlertext': set_var('Fehler', f"@{{concat(if(empty(variables('Geloescht')), 'Nicht bereinigt – es wurde nichts gelöscht. Angehalten: ', "
                                                      f"'Teilweise bereinigt – angehalten: '), variables('Halt'), {summary}, "
                                                      "' Die Solution selbst wurde nicht gelöscht – der Auftrag kann neu angefordert werden (geprüft wird dann der aktuelle Stand).')}}")},
        'else': {'actions': {}}
    }
    return acts


def case_solpurgeflow():
    """Nur Freigabe – die eigentliche Bereinigung läuft im Block „Bereinigung“ (oberste Ebene, wegen der Verschachtelungsgrenze)."""
    return {'Nur_Solution': {
        'type': 'If', 'expression': is_type('solution'),
        'actions': {'Bereinigung_anfordern': set_var('Purge', True)},
        'else': {'actions': {'Abgelehnt_keine_Solution': set_var('Abgelehnt', 'Diese Aktion gibt es nur für Solutions.')}}
    }}



def purge_mail(name, status_expr, text_expr, run_after):
    """„Solution samt ungenutzten Komponenten löschen“: E-Mail mit dem Ergebnis an die anfragende Person – bei jedem Ausgang."""
    head = (f"if(equals({status_expr}, 'Erledigt'), 'wurde gelöscht', if(equals({status_expr}, 'Abgelehnt'), 'wurde nicht gelöscht', "
            "if(empty(variables('Geloescht')), 'wurde nicht gelöscht – es wurde nichts gelöscht', "
            "'wurde nur teilweise bereinigt – die Solution selbst besteht noch')))")
    body = (MAIL_HEAD
            + "<p>Hallo @{" + html("triggerOutputs()?['body/Author/DisplayName']") + "},</p>"
            + "<p>dein Auftrag <b>„Solution samt ungenutzten Komponenten löschen“</b>: Die Solution <b>„@{" + html("triggerOutputs()?['body/ResourceName']")
            + "}“</b> @{" + head + "}.</p>"
            + "<p><b>Status:</b> @{" + status_expr + "}<br><b>Ergebnis:</b> @{" + html(text_expr) + "}</p>"
            + "<p><b>Environment:</b> @{" + html("triggerOutputs()?['body/EnvironmentId']") + "}<br>"
            + "<b>Auftrag vom:</b> @{convertFromUtc(triggerOutputs()?['body/Created'], 'W. Europe Standard Time', 'dd.MM.yyyy HH:mm')}<br>"
            + "<b>Begründung:</b> @{" + html("triggerOutputs()?['body/Reason']") + "}</p>"
            + MAIL_FOOT)
    err = err_of(f'{name}_senden')[2:-1]
    note = (f"@string(addProperty(json('{{}}'), 'Result', concat({text_expr}, ' (E-Mail an ', {AUTHOR_MAIL}, ' nicht gesendet: ', {err}, ')')))")
    subj = (f"@{{concat('CoE Cockpit: Solution „', triggerOutputs()?['body/ResourceName'], '“ – ', if(equals({status_expr}, 'Erledigt'), 'gelöscht', "
            f"if(equals({status_expr}, 'Abgelehnt'), 'nicht gelöscht', if(empty(variables('Geloescht')), 'nicht bereinigt', 'teilweise bereinigt'))))}}")
    return {
        'type': 'If', 'runAfter': run_after,
        'expression': {'and': [{'equals': [ACTION, 'solpurgeflow']}, {'equals': [f'@empty({AUTHOR_MAIL})', False]}]},
        'actions': {f'{name}_senden': send_mail(subj, body),
                    f'{name}_Fehler_vermerken': sp_http('POST', ITEM_URI, note, {f'{name}_senden': ['Failed', 'TimedOut']}, merge=True)},
        'else': {'actions': {}}
    }


CASES = {
    'soldelete': case_soldelete(),
    'solpurgeflow': case_solpurgeflow(),
    'mailnotice': case_mailnotice(),
}


def strip_none(x):
    if isinstance(x, dict):
        return {k: strip_none(v) for k, v in x.items() if v is not None}
    if isinstance(x, list):
        return [strip_none(v) for v in x]
    return x


def definition():
    item_uri = ITEM_URI

    switch = {
        'type': 'Switch',
        'expression': ACTION,
        'cases': {f'Fall_{k}': {'case': k, 'actions': unique_names(v, k)} for k, v in CASES.items()},
        'default': {'actions': {'Nicht_im_Flow': set_var('Abgelehnt', "@{concat('Die Aktion „', triggerOutputs()?['body/Action'], '“ führt das CoE Cockpit (ab Version 1.14) direkt aus, nicht dieser Flow. Bitte das Webpart aktualisieren.')}")}},
        'runAfter': {}
    }

    member_check = {
        'type': 'If',
        'runAfter': {'Mitglied_pruefen': ['Succeeded']},
        'expression': {'greater': ["@length(body('Mitglied_pruefen'))", 0]},
        'actions': {
            'Aktion': switch
        },
        'else': {'actions': {
            'Nicht_Mitglied': set_var('Abgelehnt', f"@{{concat(triggerOutputs()?['body/Author/DisplayName'], ' ist nicht Mitglied der SharePoint-Gruppe „', {P_GROUP}, '“. Der Auftrag wurde nicht ausgeführt.')}}")
        }}
    }

    scope = {
        'type': 'Scope',
        # nur nach erfolgreichem „In Arbeit“ – scheitert das (fehlende Rechte auf der Liste, Eintrag inzwischen geändert), wird nichts ausgeführt
        'runAfter': {'Rechtzeitig_uebernommen': ['Succeeded']},
        'actions': {
            'Gruppenmitglieder_lesen': sp_http('GET', f"_api/web/sitegroups/getbyname('@{{{P_GROUP}}}')/users?$select=LoginName,Email&$top=5000"),
            'Mitglied_pruefen': {
                'type': 'Query',
                'runAfter': {'Gruppenmitglieder_lesen': ['Succeeded']},
                'inputs': {
                    'from': "@coalesce(body('Gruppenmitglieder_lesen')?['value'], body('Gruppenmitglieder_lesen')?['d']?['results'], createArray())",
                    'where': "@or(equals(toLower(item()?['LoginName']), toLower(triggerOutputs()?['body/Author/Claims'])), and(not(empty(item()?['Email'])), equals(toLower(item()?['Email']), toLower(triggerOutputs()?['body/Author/Email']))))"
                }
            },
            'Mitgliedschaft': member_check
        }
    }

    end_status = ("if(not(empty(variables('Abgelehnt'))), 'Abgelehnt', if(not(empty(variables('Fehler'))), 'Fehler', "
                  "if(empty(variables('Ergebnis')), 'Fehler', 'Erledigt')))")
    end_text = ("if(not(empty(variables('Abgelehnt'))), variables('Abgelehnt'), if(not(empty(variables('Fehler'))), variables('Fehler'), "
                "if(empty(variables('Ergebnis')), 'Unerwarteter Fehler im Flow – Details im Ausführungsverlauf von „CoE Cockpit | Aktion ausführen“.', "
                "concat(variables('Ergebnis'), variables('Hinweis')))))")
    end_body = f"@string(addProperty(addProperty(addProperty(json('{{}}'), 'Status', {end_status}), 'Result', {end_text}), 'CompletedAt', utcNow()))"

    # 0. Auftrag neu lesen – Status und Alter jetzt, nicht beim Abfragen des Auslösers; ETag für das bedingte Schreiben von „In Arbeit“
    #    (odata=minimalmetadata liefert „odata.etag“ im Text)
    etag = "@{body('Auftrag_lesen')?['odata.etag']}"
    still_requested = {'or': [{'equals': ["@empty(body('Auftrag_lesen')?['Status'])", True]},
                              {'equals': ["@body('Auftrag_lesen')?['Status']", 'Angefordert']}]}
    # Benachrichtigungen (mailnotice) sperren keine Ressource – für sie gilt die Frist nicht
    notice = {'equals': [ACTION, 'mailnotice']}
    fresh = {'or': [notice, {'greaterOrEquals': ["@ticks(body('Auftrag_lesen')?['Created'])", f"@ticks(addMinutes(utcNow(), -{MAX_AGE_MINUTES}))"]}]}
    too_old_text = (f'Nicht ausgeführt: Der Flow hat den Auftrag erst nach mehr als {MAX_AGE_MINUTES} Minuten abgeholt (war er aus bzw. ausgesetzt?). '
                    'Das Cockpit hatte die Ressource schon wieder freigegeben – bei Bedarf im Cockpit neu anfordern.')
    too_old_body = ("@{string(addProperty(addProperty(addProperty(json('{}'), 'Status', 'Abgelehnt'), 'Result', "
                    f"{lit(too_old_text)}), 'CompletedAt', utcNow()))}}")
    open_check = {
        'type': 'If',
        'runAfter': {'Auftrag_lesen': ['Succeeded']},
        'expression': {'and': [still_requested, fresh]},
        'actions': {},
        'else': {'actions': {
            'Zu_alt_ablehnen': {
                'type': 'If',
                'expression': still_requested,
                'actions': {'Status_zu_alt': sp_http('POST', item_uri, too_old_body, merge=True, if_match=etag),
                            'Mail_zu_alt': sol_fail_mail('Mail_zu_alt', "'Abgelehnt'", lit(too_old_text), {'Status_zu_alt': ['Succeeded']})},
                'else': {'actions': {}},
                'runAfter': {}
            },
            # 412 beim Ablehnen: inzwischen zurückgezogen bzw. übernommen – kein Fehler
            'Nicht_ausfuehren': end_run('Nicht_ausfuehren', {'Zu_alt_ablehnen': ['Succeeded', 'Failed', 'Skipped', 'TimedOut']},
                                        {'or': [{'and': [{'or': failed('Status_zu_alt')},
                                                         {'not': {'equals': ["@actions('Status_zu_alt')?['outputs']?['statusCode']", 412]}}]}]
                                               + failed('Mail_zu_alt')},
                                        'Zu alter Auftrag: „Abgelehnt“ ließ sich nicht zurückschreiben bzw. der Fehler der E-Mail-Benachrichtigung ließ '
                                        'sich nicht vermerken – Details in „Zu_alt_ablehnen“.')
        }}
    }

    # 1b. „In Arbeit“ erst nach Ablauf der Frist bestätigt (Wiederholungen beim Schreiben): nicht mehr ausführen – das Cockpit hat die Ressource
    #     nach 30 Minuten „Angefordert“ schon wieder freigegeben (sonst liefe womöglich ein zweiter Auftrag parallel)
    late_text = (f'Nicht ausgeführt: Der Flow konnte den Auftrag erst nach mehr als {MAX_AGE_MINUTES} Minuten übernehmen (Wiederholungen beim Setzen von „In Arbeit“). '
                 'Das Cockpit hatte die Ressource schon wieder freigegeben – bei Bedarf im Cockpit neu anfordern.')
    late_body = ("@{string(addProperty(addProperty(addProperty(json('{}'), 'Status', 'Abgelehnt'), 'Result', "
                 f"{lit(late_text)}), 'CompletedAt', utcNow()))}}")
    take_check = {
        'type': 'If',
        'runAfter': {'Status_In_Arbeit': ['Succeeded']},
        'expression': {'or': [notice, {'greaterOrEquals': ["@ticks(body('Auftrag_lesen')?['Created'])", f"@ticks(addMinutes(utcNow(), -{MAX_AGE_MINUTES}))"]}]},
        'actions': {},
        'else': {'actions': {
            'Status_zu_spaet': sp_http('POST', item_uri, late_body, merge=True, retry=True),
            # E-Mail auch, wenn „Abgelehnt“ nicht geschrieben werden konnte – ausgeführt wird ohnehin nichts
            'Mail_zu_spaet': sol_fail_mail('Mail_zu_spaet', "'Abgelehnt'", lit(late_text), {'Status_zu_spaet': ['Succeeded', 'Failed', 'TimedOut']}),
            'Zu_spaet_beenden': end_run('Zu_spaet_beenden', {'Mail_zu_spaet': ['Succeeded', 'Failed', 'Skipped', 'TimedOut']},
                                        {'or': failed('Status_zu_spaet') + failed('Mail_zu_spaet')},
                                        'Zu spät übernommen: „Abgelehnt“ ließ sich nicht zurückschreiben (der Eintrag steht ggf. noch auf „In Arbeit“) '
                                        'bzw. der Fehler der E-Mail-Benachrichtigung ließ sich nicht vermerken – nichts ausgeführt.')
        }}
    }

    # „In Arbeit“ nicht bestätigt (Fehler, Zeitüberschreitung, 412): nichts ausgeführt. Steht der Auftrag noch auf „Angefordert“ (z. B.
    # anhaltender Fehler von SharePoint) oder trägt er den Vermerk DIESES Laufs (Schreiben gelang, Antwort verloren, Wiederholung bekam 412),
    # wird er mit Vermerk auf „Fehler“ gesetzt – sonst (zurückgezogen, von einem anderen Lauf übernommen) bleibt er, wie er ist.
    taken_marker = "concat('Übernommen von Flow-Lauf ', workflow()?['run']?['name'])"
    taken_body = f"@{{string(addProperty(addProperty(json('{{}}'), 'Status', 'In Arbeit'), 'Result', {taken_marker}))}}"
    not_run_text = 'Nicht ausgeführt: Der Flow konnte den Auftrag nicht übernehmen (Status „In Arbeit“ ließ sich nicht setzen) – bitte im Cockpit neu anfordern.'
    not_run_body = ("@{string(addProperty(addProperty(addProperty(json('{}'), 'Status', 'Fehler'), 'Result', "
                    f"{lit(not_run_text)}), 'CompletedAt', utcNow()))}}")
    not_taken = {
        'type': 'Scope',
        'runAfter': {'Status_In_Arbeit': ['Failed', 'TimedOut']},
        'actions': {
            'Auftrag_erneut_lesen': sp_http('GET', f"{item_uri}?$select=Status,Result", None, {}, accept='application/json;odata=minimalmetadata',
                                            retry=True),
            'Noch_angefordert': {
                'type': 'If',
                'runAfter': {'Auftrag_erneut_lesen': ['Succeeded']},
                'expression': {'or': [{'equals': ["@empty(body('Auftrag_erneut_lesen')?['Status'])", True]},
                                      {'equals': ["@body('Auftrag_erneut_lesen')?['Status']", 'Angefordert']},
                                      {'and': [{'equals': ["@body('Auftrag_erneut_lesen')?['Status']", 'In Arbeit']},
                                               {'equals': ["@body('Auftrag_erneut_lesen')?['Result']", f"@{taken_marker}"]}]}]},
                # 412 hier: inzwischen geändert (zurückgezogen bzw. übernommen) – dann bleibt er, wie er ist
                'actions': {'Status_nicht_uebernommen': sp_http('POST', item_uri, not_run_body, merge=True,
                                                                if_match="@{body('Auftrag_erneut_lesen')?['odata.etag']}", retry=True),
                            'Mail_nicht_uebernommen': sol_fail_mail('Mail_nicht_uebernommen', "'Fehler'", lit(not_run_text),
                                                                    {'Status_nicht_uebernommen': ['Succeeded']})},
                'else': {'actions': {}}
            }
        }
    }

    actions = {
        'Ergebnis_init': {'type': 'InitializeVariable', 'inputs': {'variables': [{'name': 'Ergebnis', 'type': 'string', 'value': ''}]}, 'runAfter': {}},
        'Fehler_init': {'type': 'InitializeVariable', 'inputs': {'variables': [{'name': 'Fehler', 'type': 'string', 'value': ''}]}, 'runAfter': {'Ergebnis_init': ['Succeeded']}},
        'Abgelehnt_init': {'type': 'InitializeVariable', 'inputs': {'variables': [{'name': 'Abgelehnt', 'type': 'string', 'value': ''}]}, 'runAfter': {'Fehler_init': ['Succeeded']}},
        'Hinweis_init': {'type': 'InitializeVariable', 'inputs': {'variables': [{'name': 'Hinweis', 'type': 'string', 'value': ''}]}, 'runAfter': {'Abgelehnt_init': ['Succeeded']}},
        'Bereinigung_init': {'type': 'InitializeVariable', 'runAfter': {'Hinweis_init': ['Succeeded']}, 'inputs': {'variables': [
            {'name': 'Purge', 'type': 'boolean', 'value': False}, {'name': 'Bereit', 'type': 'boolean', 'value': False},
            {'name': 'Halt', 'type': 'string', 'value': ''}, {'name': 'SolWeg', 'type': 'boolean', 'value': False}, {'name': 'Sicherung', 'type': 'string', 'value': ''},
            {'name': 'Geloescht', 'type': 'array', 'value': []}, {'name': 'GeloeschtIds', 'type': 'array', 'value': []},
            {'name': 'Bleibt', 'type': 'array', 'value': []}, {'name': 'FlowIDs', 'type': 'array', 'value': []},
            {'name': 'EVIDs', 'type': 'array', 'value': []}, {'name': 'CRIDs', 'type': 'array', 'value': []},
            {'name': 'AndereN', 'type': 'integer', 'value': 0}]}},
        'Auftrag_lesen': sp_http('GET', f"{item_uri}?$select=Status,Created", None, {'Bereinigung_init': ['Succeeded']}, accept='application/json;odata=minimalmetadata'),
        'Auftrag_offen': open_check,
        # nur bei unverändertem Eintrag (ETag) – sonst (412: inzwischen zurückgezogen bzw. übernommen) läuft nichts weiter. Vorübergehende
        # Fehler werden wiederholt; gelang das Schreiben, aber die Antwort ging verloren, bekommt die Wiederholung 412 – der Vermerk mit der
        # Lauf-ID zeigt dann in „Nicht_uebernommen“, dass es dieser Lauf war (→ „Fehler – nicht ausgeführt“ statt hängendem „In Arbeit“)
        'Status_In_Arbeit': sp_http('POST', item_uri, taken_body, {'Auftrag_offen': ['Succeeded']}, merge=True, if_match=etag, retry=True),
        'Nicht_uebernommen': not_taken,
        'Rechtzeitig_uebernommen': take_check,
        'Ausfuehrung': scope,
        # „Solution samt ungenutzten Komponenten löschen“ (solpurgeflow): eigener Block auf oberster Ebene (Verschachtelungsgrenze)
        'Bereinigung': {
            'type': 'If', 'runAfter': {'Ausfuehrung': ['Succeeded', 'Failed', 'TimedOut']},
            'expression': {'and': [{'equals': ["@variables('Purge')", True]}, {'equals': ["@empty(variables('Abgelehnt'))", True]},
                                   {'equals': ["@empty(variables('Fehler'))", True]}]},
            'actions': purge_block(),
            'else': {'actions': {}}
        },
        # nur nach einer Ausführung (nicht, wenn „In Arbeit“ nicht geschrieben werden konnte – dann lief nichts; dann ist auch „Bereinigung“ übersprungen)
        'Status_zurueckschreiben': sp_http('POST', item_uri, end_body, {'Bereinigung': ['Succeeded', 'Failed', 'TimedOut']}, merge=True),
        # „Solution löschen“ nicht erledigt → E-Mail an die anfragende Person (auch wenn das Zurückschreiben scheiterte); bei „Erledigt“ keine
        'Mail_Ergebnis': sol_fail_mail('Mail_Ergebnis', end_status, end_text, {'Status_zurueckschreiben': ['Succeeded', 'Failed', 'TimedOut']},
                                       {'not': {'equals': [f'@{end_status}', 'Erledigt']}}, codes=('soldelete',)),
        # Bereinigung: Ergebnis-E-Mail bei jedem Ausgang (was gelöscht wurde, was bleibt, Sicherung der Umgebungsvariablen)
        'Mail_Bereinigung': purge_mail('Mail_Bereinigung', end_status, end_text, {'Mail_Ergebnis': ['Succeeded', 'Failed', 'TimedOut']}),
        # Zurückschreiben gescheitert (Eintrag bleibt „In Arbeit“) bzw. E-Mail-Zweig unbehandelt gescheitert: Lauf als „Fehlgeschlagen“
        # kennzeichnen – sonst wäre die E-Mail-Prüfung die letzte Aktion und der Lauf erschiene erfolgreich
        'Lauf_pruefen': {
            'type': 'If',
            'runAfter': {'Mail_Bereinigung': ['Succeeded', 'Failed', 'TimedOut']},
            'expression': {'or': [
                {'equals': ["@actions('Mail_Bereinigung')?['status']", 'Failed']},
                {'equals': ["@actions('Mail_Bereinigung')?['status']", 'TimedOut']},
                {'equals': ["@actions('Status_zurueckschreiben')?['status']", 'Failed']},
                {'equals': ["@actions('Status_zurueckschreiben')?['status']", 'TimedOut']},
                {'equals': ["@actions('Mail_Ergebnis')?['status']", 'Failed']},
                {'equals': ["@actions('Mail_Ergebnis')?['status']", 'TimedOut']}]},
            'actions': {'Lauf_fehlgeschlagen': {
                'type': 'Terminate',
                'inputs': {'runStatus': 'Failed', 'runError': {
                    'code': 'ErgebnisNichtZurueckgeschrieben',
                    'message': 'Status bzw. Ergebnis ließ sich nicht in die Liste „CoE Cockpit Aktionen“ zurückschreiben (der Eintrag steht ggf. '
                               'noch auf „In Arbeit“) oder der Fehler der E-Mail-Benachrichtigung ließ sich nicht vermerken – Details in den '
                               'Aktionen „Status_zurueckschreiben“ bzw. „Mail_Ergebnis“.'}},
                'runAfter': {}}},
            'else': {'actions': {}}
        }
    }
    # Fehler im Scope (z. B. Gruppe nicht gefunden) als Fehlertext übernehmen
    scope['actions']['Gruppe_nicht_lesbar'] = set_var(
        'Fehler', f"@{{concat('Die SharePoint-Gruppe „', {P_GROUP}, '“ konnte nicht gelesen werden: ', coalesce(body('Gruppenmitglieder_lesen')?['error']?['message'], body('Gruppenmitglieder_lesen')?['odata.error']?['message']?['value'], 'unbekannter Fehler'))}}",
        {'Gruppenmitglieder_lesen': ['Failed', 'TimedOut']})

    trigger = {
        'Wenn_ein_Auftrag_angelegt_wird': {
            'recurrence': {'interval': 1, 'frequency': 'Minute'},
            'splitOn': "@triggerOutputs()?['body/value']",
            'type': 'OpenApiConnection',
            'inputs': {
                'host': {'connectionName': CONN['sp'][0], 'operationId': 'GetOnNewItems', 'apiId': api('sp')},
                'parameters': {'dataset': P_SITE, 'table': f'@{P_LIST}'},
                'authentication': "@parameters('$authentication')"
            },
            'description': 'Neuer Auftrag aus dem CoE Cockpit (Liste „CoE Cockpit Aktionen“). Nur Status „Angefordert“ – direkt im Webpart ausgeführte Aktionen stehen schon auf „In Arbeit“.',
            'conditions': [{'expression': "@or(empty(triggerOutputs()?['body/Status']), equals(triggerOutputs()?['body/Status'], 'Angefordert'))"}]
        }
    }

    params = {
        '$connections': {'defaultValue': {}, 'type': 'Object'},
        '$authentication': {'defaultValue': {}, 'type': 'SecureObject'},
    }
    for schema, display, desc, default in ENV_VARS:
        params[f'{display} ({schema})'] = {'defaultValue': default or '', 'type': 'String', 'metadata': {'schemaName': schema, 'description': desc}}

    return strip_none({
        'properties': {
            'connectionReferences': {
                CONN[k][0]: {'runtimeSource': 'embedded', 'connection': {'connectionReferenceLogicalName': CONN[k][1]}, 'api': {'name': CONN[k][0]}}
                for k in CONN
            },
            'definition': {
                '$schema': 'https://schema.management.azure.com/providers/Microsoft.Logic/schemas/2016-06-01/workflowdefinition.json#',
                'contentVersion': '1.0.0.0',
                'parameters': params,
                'triggers': trigger,
                'actions': actions,
                'outputs': {}
            },
            'templateName': ''
        },
        'schemaVersion': '1.0.0.0'
    })


# ---------- Lösungsdateien ----------
CONTENT_TYPES = ('<?xml version="1.0" encoding="utf-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                 '<Default Extension="xml" ContentType="application/octet-stream" /><Default Extension="json" ContentType="application/octet-stream" /></Types>')

ADDRESS = ''.join(f'<{t} xsi:nil="true"></{t}>' for t in [
    'City', 'County', 'Country', 'Fax', 'FreightTermsCode', 'ImportSequenceNumber', 'Latitude', 'Line1', 'Line2', 'Line3', 'Longitude',
    'Name', 'PostalCode', 'PostOfficeBox', 'PrimaryContactName'])


def esc(s):
    return s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;').replace('"', '&quot;')


def solution_xml():
    addr = (f'<Address><AddressNumber>{{n}}</AddressNumber><AddressTypeCode>1</AddressTypeCode>{ADDRESS}'
            '<ShippingMethodCode>1</ShippingMethodCode><StateOrProvince xsi:nil="true"></StateOrProvince><Telephone1 xsi:nil="true"></Telephone1>'
            '<Telephone2 xsi:nil="true"></Telephone2><Telephone3 xsi:nil="true"></Telephone3><TimeZoneRuleVersionNumber xsi:nil="true"></TimeZoneRuleVersionNumber>'
            '<UPSZone xsi:nil="true"></UPSZone><UTCOffset xsi:nil="true"></UTCOffset><UTCConversionTimeZoneCode xsi:nil="true"></UTCConversionTimeZoneCode></Address>')
    return f'''<?xml version="1.0" encoding="utf-8"?>
<ImportExportXml version="9.2.25123.166" SolutionPackageVersion="9.2" languagecode="1033" generatedBy="CrmLive" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" OrganizationVersion="9.2.25123.166" OrganizationSchemaType="Standard" CRMServerServiceabilityVersion="9.2.25123.00166">
  <SolutionManifest>
    <UniqueName>{SOLUTION}</UniqueName>
    <LocalizedNames>
      <LocalizedName description="CoE Cockpit Aktionen" languagecode="1033" />
    </LocalizedNames>
    <Descriptions>
      <Description description="Führt die Aufträge des SharePoint-Webparts „CoE Cockpit“ aus, die Rechte im Environment brauchen (derzeit „Solution löschen“), und verschickt E-Mail-Benachrichtigungen an die anfragende Person. Alle anderen Aktionen führt das Webpart selbst aus." languagecode="1033" />
    </Descriptions>
    <Version>{VERSION}</Version>
    <Managed>0</Managed>
    <Publisher>
      <UniqueName>coecockpit</UniqueName>
      <LocalizedNames>
        <LocalizedName description="CoE Cockpit" languagecode="1033" />
      </LocalizedNames>
      <Descriptions>
        <Description description="CoE Cockpit" languagecode="1033" />
      </Descriptions>
      <EMailAddress xsi:nil="true"></EMailAddress>
      <SupportingWebsiteUrl xsi:nil="true"></SupportingWebsiteUrl>
      <CustomizationPrefix>coeck</CustomizationPrefix>
      <CustomizationOptionValuePrefix>47121</CustomizationOptionValuePrefix>
      <Addresses>
        {addr.replace('{n}', '1')}
        {addr.replace('{n}', '2')}
      </Addresses>
    </Publisher>
    <RootComponents>
      <RootComponent type="29" id="{{{FLOW_ID}}}" behavior="0" />
    </RootComponents>
    <MissingDependencies />
  </SolutionManifest>
</ImportExportXml>
'''


def customizations_xml():
    refs = '\n'.join(f'''    <connectionreference connectionreferencelogicalname="{CONN[k][1]}">
      <connectionreferencedisplayname>{esc(CONN[k][2])}</connectionreferencedisplayname>
      <connectorid>{api(k)}</connectorid>
      <iscustomizable>1</iscustomizable>
      <statecode>0</statecode>
      <statuscode>1</statuscode>
    </connectionreference>''' for k in CONN)
    desc = ('Führt Aufträge mit Status „Angefordert“ aus der SharePoint-Liste „CoE Cockpit Aktionen“ aus, die Rechte im Environment brauchen (derzeit „Solution löschen“), '
            'und schickt der anfragenden Person E-Mails (nicht gelöschte Solutions, Benachrichtigungen des Webparts).')
    return f'''<?xml version="1.0" encoding="utf-8"?>
<ImportExportXml xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" OrganizationVersion="9.2.25123.166" OrganizationSchemaType="Standard" CRMServerServiceabilityVersion="9.2.25123.00166">
  <Entities />
  <Roles />
  <Workflows>
    <Workflow WorkflowId="{{{FLOW_ID}}}" Name="{esc(FLOW_NAME)}" Description="{esc(desc)}">
      <JsonFileName>/Workflows/{FLOW_FILE}</JsonFileName>
      <Type>1</Type>
      <Subprocess>0</Subprocess>
      <Category>5</Category>
      <Mode>0</Mode>
      <Scope>4</Scope>
      <OnDemand>0</OnDemand>
      <TriggerOnCreate>0</TriggerOnCreate>
      <TriggerOnDelete>0</TriggerOnDelete>
      <AsyncAutodelete>0</AsyncAutodelete>
      <SyncWorkflowLogOnFailure>0</SyncWorkflowLogOnFailure>
      <StateCode>1</StateCode>
      <StatusCode>2</StatusCode>
      <RunAs>1</RunAs>
      <IsTransacted>1</IsTransacted>
      <IntroducedVersion>1.0.0.0</IntroducedVersion>
      <IsCustomizable>1</IsCustomizable>
      <PrimaryEntity>none</PrimaryEntity>
      <LocalizedNames>
        <LocalizedName languagecode="1033" description="{esc(FLOW_NAME)}" />
      </LocalizedNames>
      <Descriptions>
        <Description languagecode="1033" description="{esc(desc)}" />
      </Descriptions>
    </Workflow>
  </Workflows>
  <FieldSecurityProfiles />
  <Templates />
  <EntityMaps />
  <EntityRelationships />
  <OrganizationSettings />
  <optionsets />
  <CustomControls />
  <EntityDataProviders />
  <connectionreferences>
{refs}
  </connectionreferences>
  <Languages>
    <Language>1033</Language>
  </Languages>
</ImportExportXml>
'''


def env_var_xml(schema, display, desc, default):
    d = f'\n  <defaultvalue>{esc(default)}</defaultvalue>' if default else ''
    # Wie in echten Exporten OHNE <?xml?>-Deklaration: Dataverse haengt den Wurzelknoten dieser Datei
    # in seine Gesamtdefinition ein; eine Deklaration fuehrt beim Import zu
    # "The specified node cannot be inserted as the valid child of this node, because the specified node is the wrong type."
    return f'''<environmentvariabledefinition schemaname="{schema}">{d}
  <description default="{esc(desc)}">
    <label description="{esc(desc)}" languagecode="1033" />
  </description>
  <displayname default="{esc(display)}">
    <label description="{esc(display)}" languagecode="1033" />
  </displayname>
  <introducedversion>1.0.0.0</introducedversion>
  <iscustomizable>1</iscustomizable>
  <isrequired>1</isrequired>
  <secretstore>0</secretstore>
  <type>100000000</type>
</environmentvariabledefinition>
'''


def main():
    flow = definition()
    out = os.path.join(HERE, f'{SOLUTION}_{VERSION.replace(".", "_")}.zip')
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', CONTENT_TYPES)
        z.writestr('solution.xml', solution_xml())
        z.writestr('customizations.xml', customizations_xml())
        z.writestr(f'Workflows/{FLOW_FILE}', json.dumps(flow, ensure_ascii=False, indent=2))
        for schema, display, desc, default in ENV_VARS:
            z.writestr(f'environmentvariabledefinitions/{schema}/environmentvariabledefinition.xml', env_var_xml(schema, display, desc, default))
    with open(out, 'wb') as f:
        f.write(buf.getvalue())
    # Flow-Definition zusätzlich lesbar ablegen (für Prüfung/Vergleich)
    with open(os.path.join(HERE, 'CoECockpit-Aktionausfuehren.definition.json'), 'w', encoding='utf-8') as f:
        json.dump(flow, f, ensure_ascii=False, indent=2)
    print('OK', out, len(buf.getvalue()), 'Bytes')


if __name__ == '__main__':
    main()
