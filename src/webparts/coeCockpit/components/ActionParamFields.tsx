import * as React from 'react';
import { TextField } from '@fluentui/react/lib/TextField';
import { ChoiceGroup } from '@fluentui/react/lib/ChoiceGroup';
import { Checkbox } from '@fluentui/react/lib/Checkbox';
import { Icon } from '@fluentui/react/lib/Icon';
import { MSGraphClientFactory } from '@microsoft/sp-http';
import styles from './CoeCockpit.module.scss';
import { ActionCode, ACTION_PARAM } from '../models/actions';

/**
 * Eingaben für Aktionen, die mehr als eine Begründung brauchen (Einzel- und Sammel-Dialog):
 * neuer Name, Sicherheitsgruppe (Suche über Microsoft Graph), Freigabelimit, Lösungsprüfer, Hintergrundvorgänge im Administrationsmodus.
 */
export type ParamValues = { [key: string]: string };

export function hasParams(code: ActionCode): boolean {
  return !!ACTION_PARAM[code] || code === 'envadminon';
}

/** Sind die Eingaben vollständig? */
export function paramsValid(code: ActionCode, v: ParamValues): boolean {
  switch (ACTION_PARAM[code]) {
    case 'text':
      return !!(v.name || '').trim() && (v.name || '').trim().length <= 100;
    case 'group':
      return v.none === '1' || !!v.groupId;
    case 'sharing':
      return v.mode === 'nolimit' || (v.mode === 'limit' && parseInt(v.max || '', 10) > 0);
    case 'checker':
      return /^(none|warn|block)$/.test(v.mode || '');
    default:
      return true;
  }
}

/** Lesbare Zusammenfassung (steht im Aktionsprotokoll als „Ziel“). */
export function paramsSummary(code: ActionCode, v: ParamValues): string {
  switch (ACTION_PARAM[code]) {
    case 'text':
      return (v.name || '').trim();
    case 'group':
      return v.none === '1' ? 'Keine Sicherheitsgruppe' : v.groupName || v.groupId || '';
    case 'sharing':
      return v.mode === 'limit' ? `Keine Freigabe an Sicherheitsgruppen, höchstens ${v.max} Personen` : 'Keine Begrenzung';
    case 'checker':
      return `Lösungsprüfer: ${v.mode === 'block' ? 'Blockieren' : v.mode === 'none' ? 'Aus' : 'Warnen'}`;
    default:
      return code === 'envadminon' && v.background === 'off' ? 'Hintergrundvorgänge angehalten' : '';
  }
}

export function defaultParams(code: ActionCode, currentName?: string): ParamValues {
  switch (ACTION_PARAM[code]) {
    case 'text':
      return { name: currentName || '' };
    case 'sharing':
      return { mode: 'limit', max: '20' };
    case 'checker':
      return { mode: 'warn' };
    default:
      return {};
  }
}

interface IGroupHit { id: string; name: string; sub: string }

export const ActionParamFields: React.FC<{ code: ActionCode; value: ParamValues; onChange: (v: ParamValues) => void; graphFactory?: MSGraphClientFactory }> = props => {
  const { code, value, onChange } = props;
  const kind = ACTION_PARAM[code];
  const set = (k: string, v: string): void => onChange({ ...value, [k]: v });
  const [query, setQuery] = React.useState<string>('');
  const [hits, setHits] = React.useState<IGroupHit[]>([]);
  const [searchError, setSearchError] = React.useState<string>('');

  // Sicherheitsgruppen suchen (Microsoft Graph, Anfang des Namens)
  React.useEffect(() => {
    const q = query.trim();
    if (kind !== 'group' || !props.graphFactory || q.length < 2 || q === value.groupName) {
      setHits([]);
      return;
    }
    // veraltete Antworten (schneller weitergetippt, schon gewählt) verwerfen
    let cancelled = false;
    const timer = window.setTimeout(() => {
      props.graphFactory!.getClient('3').then(graph => graph.api('/groups').version('v1.0')
        .filter(`securityEnabled eq true and startswith(displayName,'${encodeURIComponent(q.replace(/'/g, "''"))}')`)
        .select('id,displayName,description').top(10).get() as Promise<{ value?: { id: string; displayName?: string; description?: string }[] }>)
        .then(r => {
          if (!cancelled) {
            setSearchError('');
            setHits(((r && r.value) || []).map(g => ({ id: g.id, name: g.displayName || g.id, sub: g.description || '' })));
          }
        }, (e: unknown) => {
          if (!cancelled) {
            setHits([]);
            setSearchError(e instanceof Error ? e.message : String(e));
          }
        });
    }, 300);
    return () => { cancelled = true; window.clearTimeout(timer); };
  }, [query, kind]);

  if (kind === 'text') {
    return <TextField label="Neuer Name" required={true} value={value.name || ''} maxLength={100} onChange={(_e, v) => set('name', v || '')} data-param="name" />;
  }
  if (kind === 'group') {
    return (
      <div>
        <ChoiceGroup
          label="Sicherheitsgruppe"
          selectedKey={value.none === '1' ? 'none' : 'group'}
          options={[{ key: 'group', text: 'Gruppe wählen' }, { key: 'none', text: 'Keine Gruppe (alle lizenzierten Benutzer)' }]}
          onChange={(_e, o) => onChange(o && o.key === 'none' ? { none: '1' } : { none: '' })}
        />
        {value.none !== '1' && (
          <>
            <TextField placeholder="Name der Sicherheitsgruppe (Anfang)" value={value.groupName && !query ? value.groupName : query}
              onChange={(_e, v) => { setQuery(v || ''); onChange({ none: '' }); }} data-param="group"
              description={value.groupId ? `Gewählt: ${value.groupName} (${value.groupId})` : 'Suche über Microsoft Graph – nur Sicherheitsgruppen.'} />
            {searchError && <div className={styles.muted}><Icon iconName="Warning" /> Gruppensuche nicht möglich: {searchError}</div>}
            {hits.length > 0 && (
              <div className={styles.actionSuggest} role="listbox" aria-label="Gruppen">
                {hits.map(h => (
                  <button key={h.id} type="button" role="option" aria-selected={false} className={styles.searchItem}
                    onClick={() => { onChange({ none: '', groupId: h.id, groupName: h.name }); setQuery(''); setHits([]); }}>
                    <span className={styles.searchItemTitle}><Icon iconName="Group" /> {h.name}</span>
                    {h.sub && <span className={styles.searchItemSub}>{h.sub}</span>}
                  </button>
                ))}
              </div>
            )}
          </>
        )}
      </div>
    );
  }
  if (kind === 'sharing') {
    return (
      <div>
        <ChoiceGroup
          label="Freigabe von Canvas-Apps"
          selectedKey={value.mode || 'limit'}
          options={[{ key: 'limit', text: 'Begrenzen: keine Freigabe an Sicherheitsgruppen, höchstens N Personen' }, { key: 'nolimit', text: 'Keine Begrenzung' }]}
          onChange={(_e, o) => set('mode', o ? String(o.key) : 'limit')}
        />
        {value.mode !== 'nolimit' && (
          <TextField label="Höchstens so viele Personen" type="number" min={1} value={value.max !== undefined ? value.max : '20'}
            errorMessage={value.max !== undefined && !(parseInt(value.max, 10) > 0) ? 'Bitte eine Zahl ab 1 eingeben' : undefined} onChange={(_e, v) => set('max', v || '')} data-param="max" />
        )}
      </div>
    );
  }
  if (kind === 'checker') {
    return (
      <ChoiceGroup
        label="Lösungsprüfer beim Solution-Import"
        selectedKey={value.mode || 'warn'}
        options={[{ key: 'none', text: 'Aus' }, { key: 'warn', text: 'Warnen' }, { key: 'block', text: 'Blockieren (kritische Befunde stoppen den Import)' }]}
        onChange={(_e, o) => set('mode', o ? String(o.key) : 'warn')}
      />
    );
  }
  if (code === 'envadminon') {
    return (
      <Checkbox label="Auch Hintergrundvorgänge anhalten (Flows mit Dataverse-Trigger, E-Mails)" checked={value.background === 'off'}
        onChange={(_e, c) => set('background', c ? 'off' : '')} />
    );
  }
  return null;
};
