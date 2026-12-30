from hmac import compare_digest
from datetime import date, datetime
from html import escape
from urllib.parse import urlsplit
from zoneinfo import ZoneInfo

import pandas as pd
import requests
import streamlit as st
from streamlit.errors import StreamlitSecretNotFoundError

from audit_data import (
    AGE, DOC, DUE, FULFILLED, LEFT, NO, PIC, PCT, PICS_MISSING, REQUEST, SLA, STATES, STATUS,
    DataError, annotate, export_xlsx, read_tracker,
)
from source import get_workbook

TITLE = 'Audit Pendahuluan Investigasi Atas Pengelolaan Bisnis Reasuransi pada Nasre'
JAKARTA = ZoneInfo('Asia/Jakarta')
COLORS = ['#24564B', '#955824', '#686861', '#5F5969']

st.set_page_config(page_title='Monitoring Audit Nasre', layout='wide')
try:
    dashboard_password = st.secrets["dashboard_access"]["password"]
except (StreamlitSecretNotFoundError, KeyError):
    st.error("Password dashboard belum diatur di Secrets.")
    st.stop()

if not isinstance(dashboard_password, str) or not dashboard_password.strip():
    st.error("Isi password dashboard di Secrets.")
    st.stop()

if not st.session_state.get("dashboard_authenticated", False):
    st.title("Masuk ke dashboard Audit Nasre")

    with st.form("dashboard_login", clear_on_submit=True):
        entered_password = st.text_input("Password dashboard", type="password")
        submitted = st.form_submit_button("Masuk")

    if submitted:
        if compare_digest(entered_password.encode("utf-8"), dashboard_password.encode("utf-8")):
            st.session_state["dashboard_authenticated"] = True
            st.rerun()

        st.error("Password salah. Coba lagi.")

    st.stop()

if st.sidebar.button("Keluar"):
    st.session_state.pop("dashboard_authenticated", None)
    st.rerun()
st.html('''<style>
.stMain .stMainBlockContainer{max-width:77rem;padding-top:calc(4rem + env(safe-area-inset-top));padding-bottom:3rem}
.audit-title{padding:.35rem 0 .9rem;border-bottom:1px solid #a7a197}
.audit-title h1{font-family:Georgia,serif;font-size:clamp(1.6rem,3.3vw,2.65rem);line-height:1.13;font-weight:normal;letter-spacing:-.023em;max-width:38ch;margin:0;padding:0;text-wrap:balance}
.audit-title p{margin:.6rem 0 0;font-size:.95rem;color:#5c6054}
.audit-record{border-top:2px solid #24564b;padding-top:.9rem;margin-top:.35rem;overflow-wrap:anywhere}
.audit-record h3{font-family:Georgia,serif;font-weight:normal;font-size:clamp(1.2rem,2.7vw,1.65rem);line-height:1.3;margin:.4rem 0 .85rem;padding:0;max-width:64ch;white-space:pre-line}
.audit-record p{margin:0;font-variant-numeric:tabular-nums;color:#5c6054}
.audit-fields .audit-long{grid-column:1/-1}
.stCaptionContainer p{color:#5c6054}
.audit-pulse{background:#173D35;color:#fff;display:grid;grid-template-columns:minmax(0,1.6fr) minmax(12rem,1fr);gap:1.5rem;padding:1.25rem 1.5rem;align-items:center;border-radius:.3rem;font-variant-numeric:tabular-nums}
.audit-pulse h2,.audit-pulse p{color:#fff;margin:0;padding:0}
.audit-pulse h2{font-size:1rem;font-weight:600}
.audit-pulse strong{display:block;font-family:Georgia,serif;font-size:clamp(2.25rem,6vw,3.75rem);font-weight:normal;line-height:1.15;margin:.12rem 0}
.audit-pulse p{font-size:.9rem}
.audit-pulse aside{border-top:1px solid #9bb6ad;padding-top:.65rem;display:grid;gap:.35rem}
.audit-pulse aside p:first-child{color:#ffdfab}
.audit-plot{display:grid;gap:.55rem;margin:.25rem 0 .75rem;font-variant-numeric:tabular-nums}
.audit-plot-row{display:grid;grid-template-columns:minmax(7.5rem,1fr) minmax(1.5rem,2.5fr) minmax(5.6rem,auto);align-items:center;gap:.65rem;font-size:.91rem}
.audit-plot-track{background:#ede9e0;height:.55rem;outline:1px solid #8b8377}
.audit-plot-fill{display:block;height:100%}
.audit-plot-value{text-align:right;white-space:nowrap}
.audit-fields{margin:0;display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,17rem),1fr));gap:.65rem 1rem;overflow-wrap:anywhere}
.audit-fields div{border-top:1px solid #a7a197;padding:.45rem 0}
.audit-fields dt{font-weight:650;font-size:.9rem}
.audit-fields dd{margin:.2rem 0 0;white-space:pre-line}
button:not(:disabled),a[href],summary,[role=tab]{cursor:pointer}
button:disabled{cursor:not-allowed}
.stMain :is(button,a,input,summary):focus-visible{outline:2px solid #955824;outline-offset:2px}
.stMain :is(button,[role=tab]){min-height:2.75rem}
@media(max-width:39rem){.stMain .stMainBlockContainer{padding:calc(3.75rem + env(safe-area-inset-top)) 1rem 2rem}.audit-pulse{grid-template-columns:1fr;gap:.75rem;padding:1rem}.audit-plot-row{gap:.4rem}.stMain input{font-size:1rem}}
@media(max-width:24rem){.audit-plot-row{grid-template-columns:minmax(6.8rem,1fr) minmax(1rem,1.3fr) auto}}
</style>''')
st.html(f'<header class="audit-title" lang="id"><h1>{TITLE}</h1><p>Pemantauan permintaan dokumen dan data</p></header>')


@st.cache_data(ttl=300, show_spinner=False, max_entries=4)
def load_data(cfg):
    raw, originals, epoch = read_tracker(get_workbook(cfg), cfg.get('sheet'))
    return raw, originals, epoch, datetime.now(JAKARTA)


def number(value):
    return f'{value:,.2f}'.replace(',', '_').replace('.', ',').replace('_', '.')


def local_date(value):
    return value.strftime('%d/%m/%Y')


def sla_config(cfg):
    days = cfg.get('days', 5)
    kind = cfg.get('unit', 'workdays')
    if type(days) is not int or not 1 <= days <= 365 or kind not in ('workdays', 'calendar'):
        raise DataError('Atur [sla].days antara 1–365 dan unit ke workdays atau calendar.')
    try:
        holidays = [v if isinstance(v, date) else date.fromisoformat(v) for v in cfg.get('holidays', [])]
    except (ValueError, TypeError) as exc:
        raise DataError('Isi [sla].holidays dengan tanggal ISO YYYY-MM-DD.') from exc
    return days, kind == 'workdays', holidays, cfg.get('provisional', True)


def bars(counts, total, colors):
    rows = []
    for (label, count), color in zip(counts, colors):
        share = count / total if total else 0
        rows.append(f'<div class="audit-plot-row" role="listitem"><span>{escape(label)}</span>'
                    f'<span class="audit-plot-track" aria-hidden="true"><span class="audit-plot-fill" style="width:{share:.4%};background:{color}"></span></span>'
                    f'<span class="audit-plot-value">{count} · {number(share * 100)}%</span></div>')
    st.html('<div class="audit-plot" role="list" lang="id">' + ''.join(rows) + '</div>')


def ringkasan(view, states, fractions, pics, target):
    total = len(view)
    open_items = states.ne('Selesai')
    late = int((open_items & view[SLA].eq('Lewat SLA')).sum())
    due_now = int((open_items & view[SLA].eq('Jatuh tempo hari ini')).sum())
    filled = int(fractions.count())
    headline = f'{number(fractions.mean() * 100)}%' if filled else 'Belum tersedia'
    st.html(f'<section class="audit-pulse" lang="id"><div><h2>Rata-rata pemenuhan dokumen</h2><strong>{headline}</strong>'
            f'<p>{filled} dari {total} permintaan memiliki angka pemenuhan yang valid.</p></div><aside>'
            f'<p><b>{late}</b> permintaan melewati tenggat</p><p><b>{due_now}</b> permintaan jatuh tempo hari ini</p>'
            f'<p><b>{int(open_items.sum())}</b> dari {total} permintaan belum selesai</p></aside></section>')
    left, right = st.columns(2, gap='large')
    with left:
        st.subheader('Status pemenuhan')
        bars([(s, int(states.eq(s).sum())) for s in STATES if s != STATES[-1] or states.eq(s).any()], total, COLORS)
        st.caption(f'{int(pics.eq(PICS_MISSING).sum())} dari {total} permintaan belum memiliki PIC Divisi.')
    with right:
        st.subheader('Kepatuhan SLA')
        on_time = int(view[SLA].eq('Tepat waktu').sum())
        closed_late = int(view[SLA].eq('Selesai terlambat').sum())
        closed = int(states.eq('Selesai').sum())
        if not closed:
            st.info('Belum ada permintaan selesai untuk mengukur kepatuhan SLA.')
        else:
            bars([('Tepat waktu', on_time), ('Selesai terlambat', closed_late), ('Tanggal tidak valid', closed - on_time - closed_late)], closed, COLORS[:3])
            st.caption(f'Persentase dari {closed} permintaan selesai. Target: {target}.')


def table_frame(frame, fractions):
    rendered = frame.copy()

    for col in rendered.columns:
        if col not in (PCT, AGE, LEFT):
            rendered[col] = rendered[col].map(
                lambda value: ""
                if value is None
                else local_date(value)
                if isinstance(value, date)
                else str(value)
            )

    rendered[PCT] = [
        f"{number(fractions.at[idx] * 100)}%"
        if pd.notna(fractions.at[idx])
        else "" if value is None else str(value)
        for idx, value in frame[PCT].items()
    ]

    ideal = "Ideal Realisasi Pemenuhan"
    if ideal in frame.columns:
        rendered[ideal] = [
            f"{value:.0%}"
            if isinstance(value, (int, float))
            and not isinstance(value, bool)
            and 0 <= value <= 1
            else display_value
            for value, display_value in zip(frame[ideal], rendered[ideal])
        ]

    return rendered


def pending(view, states, fractions, pics, originals):
    st.subheader('Daftar tindak lanjut')
    open_items = states.ne('Selesai')
    if not open_items.any():
        st.info('Semua permintaan sudah selesai. Buka tab Detail Permintaan untuk membaca riwayatnya.')
        return
    left, middle, right = st.columns([1.4, 1, 1])
    query = left.text_input('Cari dokumen atau nomor', placeholder='Judul, kata kunci, atau nomor')
    pic_pick = middle.selectbox('Filter PIC Divisi', [None] + sorted(pics[open_items].unique()), format_func=lambda x: 'Semua PIC' if x is None else x)
    sla_pick = right.selectbox('Filter status SLA', [None] + sorted(view.loc[open_items, SLA].unique()), format_func=lambda x: 'Semua status SLA' if x is None else x)
    mask = open_items.copy()
    if query.strip():
        term = query.strip().casefold()
        if term.isdecimal():
            mask &= view[NO].map(lambda x: int(str(x).split('.')[0]) == int(term))
        else:
            mask &= view[DOC].map(lambda x: term in str(x).casefold())
    if pic_pick is not None:
        mask &= pics.eq(pic_pick)
    if sla_pick is not None:
        mask &= view[SLA].eq(sla_pick)
    frame = view.loc[mask].sort_values(DUE, na_position='last', kind='stable')
    if frame.empty:
        st.info('Tidak ada permintaan yang cocok. Ubah kata kunci atau filter.')
        return
    priority = [NO, DOC, SLA, DUE, LEFT, AGE]
    display_order = priority + [c for c in frame if c not in priority]
    st.caption(f'Menampilkan {len(frame)} dari {int(open_items.sum())} permintaan yang belum selesai, diurutkan dari tenggat terdekat. Geser tabel untuk melihat kolom lain.')
    st.download_button('Unduh daftar tindak lanjut (XLSX)', export_xlsx(frame, originals), 'pending-audit-nasre.xlsx', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', on_click='ignore')
    rendered = table_frame(frame, fractions)
    st.dataframe(rendered, column_order=display_order, hide_index=True, width='stretch', height=min(450, len(frame) * 36 + 38),
                 column_config={NO: st.column_config.TextColumn(width='small', pinned=True), DOC: st.column_config.TextColumn(width='large'),
                                **{c: st.column_config.TextColumn(dict(originals)[c]) for c in frame if c in dict(originals) and c != PCT and dict(originals)[c] != c}})
    st.caption('Untuk membaca isi permintaan tanpa menggeser tabel, buka tab Detail Permintaan.')


def detail(view, states, fractions, originals):
    st.subheader('Detail per permintaan')
    st.caption('Pilih nomor untuk membaca dokumen yang diminta, status, dan catatan pemenuhan. Permintaan yang sudah selesai juga tersedia.')
    selected = st.selectbox('Nomor permintaan', view.index, format_func=lambda idx: f'No. {view.at[idx, NO]} · {states.at[idx]}')
    row = table_frame(view.loc[[selected]], fractions).iloc[0]
    st.html(f'<section class="audit-record" lang="id"><p>Permintaan no. {escape(row[NO])}</p><h3>{escape(row[DOC])}</h3></section>')
    labels = dict(originals)
    labels.update({REQUEST: 'Tanggal permintaan', FULFILLED: 'Tanggal pemenuhan', PCT: 'Persentase pemenuhan',
                   SLA: 'Status SLA', DUE: 'Tenggat SLA', AGE: 'Durasi SLA (hari)', LEFT: 'Sisa SLA (hari)'})
    link_column = 'Link Pemenuhan Dokumen'
    notes = ['Keterangan', 'Tanggapan Nasre', link_column]
    progress_fields = [STATUS, PCT, PIC, REQUEST, FULFILLED, 'Periode Data/Dokumen', SLA, DUE, AGE, LEFT]

    def fields(columns):
        cells = []
        for col in columns:
            if col not in row.index:
                continue
            value = row[col]
            empty = pd.isna(value) or not str(value).strip()
            text = (PICS_MISSING if col == PIC else 'Tidak diisi') if empty else str(value)
            content = escape(text)
            if col == link_column and text.startswith('https://'):
                try:
                    link = urlsplit(text)
                    if link.hostname and not link.username and not link.password:
                        content = f'<a href="{escape(text, quote=True)}" target="_blank" rel="noopener noreferrer">Buka dokumen pemenuhan</a>'
                except ValueError:
                    pass
            size = ' class="audit-long"' if col in notes else ''
            cells.append(f'<div{size}><dt>{escape(labels.get(col, col))}</dt><dd>{content}</dd></div>')
        st.html('<dl class="audit-fields" lang="id">' + ''.join(cells) + '</dl>')

    st.markdown('#### Pemenuhan dan tenggat')
    fields(progress_fields)
    extra = [col for col in row.index if col not in [NO, DOC, *progress_fields, *notes]]
    if extra:
        st.markdown('#### Realisasi')
        fields(extra)
    if any(col in row.index for col in notes):
        st.markdown('#### Catatan dan dokumen')
        fields(notes)


def main():
    try:
        cfg = dict(st.secrets.get('excel', {}))
        sla = dict(st.secrets.get('sla', {}))
    except StreamlitSecretNotFoundError:
        cfg, sla = {}, {}
    except Exception:
        st.error('Konfigurasi secrets tidak dapat dibaca. Periksa sintaks TOML.')
        return
    cfg.setdefault('mode', 'direct' if str(cfg.get('url', '')).strip() else 'local')
    if st.button('Refresh Data'):
        load_data.clear(cfg)
    try:
        days, workdays, holidays, provisional = sla_config(sla)
        with st.spinner('Membaca workbook permintaan dokumen…'):
            raw, originals, epoch, loaded = load_data(cfg)
    except DataError as exc:
        st.error(str(exc))
        return
    except requests.RequestException:
        st.error('Koneksi ke sumber Excel gagal. Periksa jaringan dan coba REFRESH DATA.')
        return
    except OSError:
        st.error('File Excel tidak dapat dibaca. Periksa lokasi file dan izin akses.')
        return
    if raw.empty:
        st.info('Sheet tidak berisi baris permintaan bernomor. Tambahkan permintaan ke workbook lalu refresh.')
        return
    today = datetime.now(JAKARTA).date()
    view, states, fractions, pics = annotate(raw, epoch, today, days, workdays, holidays)
    unit = 'hari kerja' if workdays else 'hari kalender'
    target = f'{days} {unit}' + (' (sementara)' if provisional else '')
    src = 'Excel lokal' if cfg.get('mode', 'local') == 'local' else 'Excel dari SharePoint'
    st.caption(
        f"Terakhir dibaca: {loaded:%d/%m/%Y %H:%M} WIB | "
        f"Acuan SLA: {local_date(today)} | Target: {target}"
    )

    overview, queue, record = st.tabs(
        ["Ringkasan", "Pending", "Detail Permintaan"]
    )
    with overview:
        ringkasan(view, states, fractions, pics, target)
    with queue:
        pending(view, states, fractions, pics, originals)
    with record:
        detail(view, states, fractions, originals)
    with st.expander('Cara membaca angka dan SLA'):
        st.write('Rata-rata pemenuhan dihitung dari nilai persentase valid dengan bobot sama per permintaan. '
                 'Distribusi status memakai status Excel. Status kosong atau tidak dikenal ditandai Perlu verifikasi dan masuk Pending.')
        calendar = 'Sabtu, Minggu, dan tanggal libur yang dikonfigurasi tidak dihitung.' if workdays else 'Akhir pekan dan libur tetap dihitung.'
        st.write(f'SLA dimulai setelah tanggal permintaan. Durasi permintaan belum selesai dihitung hingga hari ini (WIB); '
                 f'tanggal pemenuhan parsial tidak menutup SLA. {calendar} Sisa hari negatif menandakan keterlambatan dalam satuan SLA. '
                 'Status tetap Lewat SLA setelah tanggal tenggat, meskipun sisa hari kerja masih nol pada akhir pekan.')


main()
