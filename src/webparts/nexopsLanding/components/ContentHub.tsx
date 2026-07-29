import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import styles from './NexopsLanding.module.scss';
import {
  getSiteUrl, fetchJson, fetchJsonSafe, extractListItemsFromResponse,
  AUTHOR_GROUP_NAME, checkIsGroupMember, fetchDataCenterChoices, IDataCenterChoice,
  createListItem, updateListItem, deleteListItem, updateListItemDataCenter,
} from '../services/spRest';

export interface IContentHubProps {
  context: WebPartContext;
  /** Called after any successful create/update/delete, so a feed elsewhere on the page can
   * refresh itself without polling. */
  onChanged?: () => void;
}

type ContentType = 'announcement' | 'event' | 'news';
type Mode = 'list' | 'create' | 'edit';

interface IAnnouncementRow { Id: number; Title: string; NexopsSubtitle?: string; NexopsTag?: string; DataCenter?: string; Created?: string; }
interface IEventRow       { Id: number; Title: string; EventDate: string; EndDate?: string; Location?: string; DataCenter?: string; }
interface INewsRow        { Id: number; Title: string; Description?: string; DataCenter?: string; FirstPublishedDate?: string; }

const TABS: { key: ContentType; label: string }[] = [
  { key: 'announcement', label: 'Announcements' },
  { key: 'event',        label: 'Events' },
  { key: 'news',         label: 'News' },
];

const ANNOUNCEMENT_TAGS = ['Event', 'Update', 'Policy'];

const fmtEventTime = (iso: string): string => iso ? new Date(iso).toLocaleString('en-US', { month: 'short', day: 'numeric', hour: '2-digit', minute: '2-digit' }) : '';
const toDateTimeLocal = (iso: string): string => {
  if (!iso) return '';
  const d = new Date(iso);
  if (isNaN(d.getTime())) return '';
  const pad = (n: number) => (n < 10 ? '0' : '') + n;
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}T${pad(d.getHours())}:${pad(d.getMinutes())}`;
};

// ── Small shared pieces ─────────────────────────────────────────────────────
const PillPicker = ({
  options, value, onChange, allLabel,
}: { options: string[]; value: string; onChange: (v: string) => void; allLabel?: string }) => (
  <div className={styles.chPillRow}>
    {allLabel && (
      <button type="button" className={`${styles.chPill} ${value === '' ? styles.chPillActive : ''}`} onClick={() => onChange('')}>
        {allLabel}
      </button>
    )}
    {options.map(opt => (
      <button
        key={opt}
        type="button"
        className={`${styles.chPill} ${value === opt ? styles.chPillActive : ''}`}
        onClick={() => onChange(opt)}
      >
        {opt}
      </button>
    ))}
  </div>
);

const Field = ({ label, children }: { label: string; children: React.ReactNode }) => (
  <div className={styles.chField}>
    <label className={styles.chFieldLabel}>{label}</label>
    {children}
  </div>
);

// ── The hub itself ───────────────────────────────────────────────────────────
const ContentHub: React.FC<IContentHubProps> = ({ context, onChanged }) => {
  const [isAuthor, setIsAuthor] = React.useState<boolean | null>(null);
  const [tab, setTab]           = React.useState<ContentType>('announcement');
  const [mode, setMode]         = React.useState<Mode>('list');
  const [dcOptions, setDcOptions] = React.useState<IDataCenterChoice[]>([]);

  const [announcements, setAnnouncements] = React.useState<IAnnouncementRow[]>([]);
  const [events, setEvents]               = React.useState<IEventRow[]>([]);
  const [news, setNews]                   = React.useState<INewsRow[]>([]);
  const [loading, setLoading]             = React.useState(true);
  const [error, setError]                 = React.useState('');
  const [saving, setSaving]               = React.useState(false);

  // Form state — one shared set of fields, only the relevant ones are shown per tab.
  const [editId, setEditId]     = React.useState<number | null>(null);
  const [fTitle, setFTitle]     = React.useState('');
  const [fSubtitle, setFSubtitle] = React.useState('');
  const [fTag, setFTag]         = React.useState('Event');
  const [fStart, setFStart]     = React.useState('');
  const [fEnd, setFEnd]         = React.useState('');
  const [fLocation, setFLocation] = React.useState('');
  const [fDc, setFDc]           = React.useState('');

  // News doesn't use the shared create/edit form at all — it's just a one-click inline
  // Data Center assignment, tracked separately by which row currently has its picker open.
  const [assigningNewsId, setAssigningNewsId] = React.useState<number | null>(null);
  const [assigning, setAssigning]             = React.useState(false);

  React.useEffect(() => {
    checkIsGroupMember(context, AUTHOR_GROUP_NAME).then(setIsAuthor).catch(() => setIsAuthor(false));
    fetchDataCenterChoices(context).then(setDcOptions).catch(() => setDcOptions([]));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const loadAll = React.useCallback(() => {
    setLoading(true);
    const annUrl  = getSiteUrl(context) + "/_api/web/lists/getbytitle('NexopsAnnouncements')/items?$select=Id,Title,NexopsSubtitle,NexopsTag,DataCenter,Created&$top=500&$orderby=Created desc";
    const evtUrl  = getSiteUrl(context) + "/_api/web/lists/getbytitle('Events')/items?$select=Id,Title,EventDate,EndDate,Location,DataCenter&$top=500&$orderby=EventDate desc";
    const newsUrl = getSiteUrl(context) + "/_api/web/lists/getbytitle('Site Pages')/items?$select=Id,Title,Description,DataCenter,FirstPublishedDate&$filter=PromotedState eq 2&$top=500&$orderby=FirstPublishedDate desc";

    Promise.all([
      fetchJsonSafe(context, annUrl),
      fetchJson(context, evtUrl).catch(() => ({ value: [] })),
      fetchJson(context, newsUrl).catch(() => ({ value: [] })),
    ]).then(([annData, evtData, newsData]) => {
      setAnnouncements(extractListItemsFromResponse(annData) as IAnnouncementRow[]);
      setEvents((evtData?.value || []) as IEventRow[]);
      setNews((newsData?.value || []) as INewsRow[]);
      setLoading(false);
    }).catch(() => setLoading(false));
  }, [context]);

  React.useEffect(() => {
    if (isAuthor) loadAll();
  }, [isAuthor, loadAll]);

  if (isAuthor !== true) return null;

  const resetForm = (): void => {
    setEditId(null);
    setFTitle(''); setFSubtitle(''); setFTag('Event'); setFStart(''); setFEnd(''); setFLocation(''); setFDc('');
    setError('');
  };

  const startCreate = (): void => { resetForm(); setMode('create'); };

  const startEdit = (item: IAnnouncementRow | IEventRow): void => {
    setError('');
    setEditId(item.Id);
    setFDc(item.DataCenter || '');
    if (tab === 'announcement') {
      const a = item as IAnnouncementRow;
      setFTitle(a.Title); setFSubtitle(a.NexopsSubtitle || ''); setFTag(a.NexopsTag || 'Event');
    } else {
      const e = item as IEventRow;
      setFTitle(e.Title); setFStart(toDateTimeLocal(e.EventDate)); setFEnd(toDateTimeLocal(e.EndDate || '')); setFLocation(e.Location || '');
    }
    setMode('edit');
  };

  const cancelForm = (): void => { resetForm(); setMode('list'); };

  const listName = tab === 'announcement' ? 'NexopsAnnouncements' : 'Events';

  const handleDelete = (id: number): void => {
    if (!window.confirm('Delete this item? This cannot be undone.')) return;
    deleteListItem(context, listName, id)
      .then(() => { loadAll(); onChanged?.(); })
      .catch(() => setError('Delete failed — please try again.'));
  };

  const handleSave = (): void => {
    if (!fTitle.trim()) { setError('Title is required.'); return; }
    if (tab === 'event' && !fStart) { setError('Start date is required.'); return; }
    setSaving(true);
    setError('');

    const fields: Record<string, unknown> = tab === 'announcement'
      ? { Title: fTitle.trim(), NexopsSubtitle: fSubtitle.trim(), NexopsTag: fTag, DataCenter: fDc }
      : {
          Title: fTitle.trim(),
          EventDate: new Date(fStart).toISOString(),
          EndDate: fEnd ? new Date(fEnd).toISOString() : null,
          Location: fLocation.trim(),
          DataCenter: fDc,
        };

    const action = mode === 'edit' && editId !== null
      ? updateListItem(context, listName, editId, fields)
      : createListItem(context, listName, fields);

    action
      .then(() => { setSaving(false); cancelForm(); loadAll(); onChanged?.(); })
      .catch(() => { setSaving(false); setError('Save failed — please try again.'); });
  };

  const handleAssignDataCenter = (itemId: number, code: string): void => {
    setAssigning(true);
    setError('');
    updateListItemDataCenter(context, 'Site Pages', itemId, code)
      .then(() => {
        setAssigning(false);
        setAssigningNewsId(null);
        loadAll();
        onChanged?.();
      })
      .catch(() => {
        setAssigning(false);
        setError('Assign failed — please try again.');
      });
  };

  const activeList: (IAnnouncementRow | IEventRow | INewsRow)[] =
    tab === 'announcement' ? announcements : tab === 'event' ? events : news;

  const countFor = (key: ContentType): number =>
    key === 'announcement' ? announcements.length : key === 'event' ? events.length : news.length;

  return (
    <div className={styles.chHub}>
      <div className={styles.chTabRow}>
        {TABS.map(t => (
          <button
            key={t.key}
            type="button"
            className={`${styles.chTabBtn} ${tab === t.key ? styles.chTabBtnActive : ''}`}
            onClick={() => { setTab(t.key); cancelForm(); setAssigningNewsId(null); }}
          >
            {t.label}
            <span className={styles.chTabCount}>{countFor(t.key)}</span>
          </button>
        ))}
        {mode === 'list' && tab !== 'news' && (
          <button type="button" className={styles.chNewBtn} onClick={startCreate}>+ New</button>
        )}
      </div>

      {mode === 'list' && (
        <div className={styles.chMetaRow}>
          <span className={styles.chMetaCount}>{activeList.length} {activeList.length === 1 ? 'item' : 'items'}</span>
          <button type="button" className={styles.chRefreshBtn} onClick={loadAll}>⟳ Refresh</button>
        </div>
      )}

      {tab !== 'news' && mode !== 'list' ? (
        <div className={styles.chForm}>
          <Field label="Title">
            <input className={styles.chInput} value={fTitle} onChange={e => setFTitle(e.target.value)} placeholder="Title" />
          </Field>

          {tab === 'announcement' && (
            <>
              <Field label="Subtitle">
                <textarea className={styles.chTextarea} rows={3} value={fSubtitle} onChange={e => setFSubtitle(e.target.value)} placeholder="Short description" />
              </Field>
              <Field label="Category">
                <PillPicker options={ANNOUNCEMENT_TAGS} value={fTag} onChange={setFTag} />
              </Field>
            </>
          )}

          {tab === 'event' && (
            <>
              <Field label="Start">
                <input className={styles.chInput} type="datetime-local" value={fStart} onChange={e => setFStart(e.target.value)} />
              </Field>
              <Field label="End (optional)">
                <input className={styles.chInput} type="datetime-local" value={fEnd} onChange={e => setFEnd(e.target.value)} />
              </Field>
              <Field label="Location">
                <input className={styles.chInput} value={fLocation} onChange={e => setFLocation(e.target.value)} placeholder="e.g. Head Office, Virtual" />
              </Field>
            </>
          )}

          {dcOptions.length > 0 && (
            <Field label="Data Center">
              <PillPicker options={dcOptions.map(d => d.code)} value={fDc} onChange={setFDc} allLabel="All Data Centers" />
            </Field>
          )}

          {error && <p className={styles.chError}>{error}</p>}

          <div className={styles.chFormActions}>
            <button type="button" className={styles.chCancelBtn} onClick={cancelForm}>Cancel</button>
            <button type="button" className={styles.chSaveBtn} onClick={handleSave} disabled={saving}>
              {saving ? 'Saving...' : mode === 'edit' ? 'Save Changes' : 'Add'}
            </button>
          </div>
        </div>
      ) : loading ? (
        <p className={styles.loadingText}>Loading...</p>
      ) : activeList.length === 0 ? (
        <div className={styles.chEmptyState}>
          <span className={styles.chEmptyIcon} aria-hidden="true">📭</span>
          <p className={styles.chEmptyTitle}>Nothing here yet</p>
          <p className={styles.chEmptySubtitle}>
            {tab !== 'news' ? 'Click "+ New" to add one.' : 'Content will appear here once added.'}
          </p>
        </div>
      ) : (
        <div className={styles.chList}>
          {activeList.map(item => (
            <div key={item.Id} className={styles.chRow}>
              <div className={styles.chRowBody}>
                <p className={styles.chRowTitle}>{item.Title}</p>
                <p className={styles.chRowMeta}>
                  {tab === 'announcement' && ((item as IAnnouncementRow).NexopsTag || 'Update') + ' · '}
                  {tab === 'event' && fmtEventTime((item as IEventRow).EventDate) + ' · '}
                  {tab === 'news'
                    ? (item.DataCenter || 'Not assigned — hidden from NexOps News')
                    : (item.DataCenter || 'All Data Centers')}
                </p>
                {tab === 'news' && assigningNewsId === item.Id && (
                  <div className={styles.chInlineAssign}>
                    <PillPicker
                      options={dcOptions.map(d => d.code)}
                      value={item.DataCenter || ''}
                      onChange={code => handleAssignDataCenter(item.Id, code)}
                    />
                    {assigning && <p className={styles.chMetaCount}>Assigning...</p>}
                    {error && <p className={styles.chError}>{error}</p>}
                  </div>
                )}
              </div>
              <div className={styles.chRowActions}>
                {tab === 'news' ? (
                  <button
                    type="button"
                    className={styles.chRowBtn}
                    onClick={() => { setError(''); setAssigningNewsId(assigningNewsId === item.Id ? null : item.Id); }}
                  >
                    {assigningNewsId === item.Id ? 'Close' : 'Assign Data Center'}
                  </button>
                ) : (
                  <>
                    <button type="button" className={styles.chRowBtn} onClick={() => startEdit(item as IAnnouncementRow | IEventRow)}>Edit</button>
                    <button type="button" className={`${styles.chRowBtn} ${styles.chRowBtnDanger}`} onClick={() => handleDelete(item.Id)}>Delete</button>
                  </>
                )}
              </div>
            </div>
          ))}
        </div>
      )}
    </div>
  );
};

export default ContentHub;
