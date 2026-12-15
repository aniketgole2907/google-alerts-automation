#!/usr/bin/env python3
"""Google Alerts RSS -> Excel + optional SMTP delivery. Python 3.10+."""
from __future__ import annotations
import argparse
import hashlib
import json
import logging
import os
import random
import re
import smtplib
import sqlite3
import ssl
import sys
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime, timedelta, timezone
from email.message import EmailMessage
from email.utils import parsedate_to_datetime
from logging.handlers import RotatingFileHandler
from pathlib import Path
from urllib.parse import urlsplit, urlunsplit, parse_qsl, urlencode, parse_qs
from zoneinfo import ZoneInfo

import feedparser
import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

BASE = Path(__file__).resolve().parent
IST = ZoneInfo('Asia/Kolkata')
BLOCKED = ['linkedin.com', 'shine.com', 'glassdoor.com', 'indeed.com', 'naukri.com']
TRACKING = {'gclid', 'fbclid', 'mc_cid', 'mc_eid', 'msclkid', 'igshid'}
INVALID_XML = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]')
LOG = logging.getLogger('alerts')


def local_path(p):
    p = Path(p).expanduser()
    return p if p.is_absolute() else Path.cwd() / p


def default_outdir():
    desktop = Path.home() / 'Desktop'
    return desktop if desktop.is_dir() and os.access(desktop, os.W_OK) else Path.cwd()


def arguments():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('--feeds', default='google_alerts_urls.txt')
    p.add_argument('--config', default='email_config.json')
    p.add_argument('--outdir', help='Default: Desktop if writable, otherwise working directory')
    p.add_argument('--outfile')
    p.add_argument('--state', default='alerts_state.sqlite3')
    p.add_argument('--workers', type=int, default=5)
    p.add_argument('--max-summary', type=int, default=2000)
    p.add_argument('--include-feed-title', action='store_true')
    p.add_argument('--verbose', action='store_true')
    p.add_argument('--strict-feeds', action='store_true', help='Exit nonzero on partial or failed RSS fetches; by default write the health report and allow the workflow email step to run')
    p.add_argument('--since', type=date.fromisoformat)
    p.add_argument('--until', type=date.fromisoformat)
    p.add_argument('--days-ago', type=int)
    p.add_argument('--lookback-days', type=int, help='Today and N-1 preceding IST dates')
    p.add_argument('--incremental', action='store_true', help='Skip articles previously delivered/exported in incremental mode')
    p.add_argument('--email', action='store_true', help='Require email delivery')
    p.add_argument('--no-email', action='store_true', help='Export only even if config enables email')
    p.add_argument('--test-email', action='store_true', help='Send a test email without reading feeds or state')
    a = p.parse_args()
    if not 1 <= a.workers <= 20 or not 1 <= a.max_summary <= 32767:
        p.error('workers must be 1–20 and max-summary must be 1–32767')
    if a.days_ago is not None and a.days_ago < 0: p.error('days-ago cannot be negative')
    if a.lookback_days is not None and a.lookback_days < 1: p.error('lookback-days must be positive')
    if (a.days_ago is not None and a.lookback_days is not None) or ((a.days_ago is not None or a.lookback_days is not None) and (a.since or a.until)):
        p.error('Use only one date filtering mode')
    if a.email and a.no_email or a.test_email and a.no_email: p.error('Conflicting email options')
    return a


def setup_log(verbose):
    (BASE / 'logs').mkdir(exist_ok=True)
    LOG.setLevel(logging.DEBUG if verbose else logging.INFO)
    formatter = logging.Formatter('%(asctime)s %(levelname)s %(message)s')
    for h in (logging.StreamHandler(), RotatingFileHandler(BASE / 'logs' / 'alerts.log', maxBytes=2_000_000, backupCount=5, encoding='utf-8')):
        h.setFormatter(formatter); LOG.addHandler(h)


def config(path):
    if not path.exists(): return {}
    obj = json.loads(path.read_text(encoding='utf-8-sig'))
    if not isinstance(obj, dict): raise ValueError('Configuration must be a JSON object')
    return obj


def text(value):
    return ' '.join(BeautifulSoup(str(value or ''), 'html.parser').get_text(' ').split())


def valid_url(value):
    try:
        p = urlsplit(value)
        return p.scheme.lower() in ('http', 'https') and bool(p.hostname) and not p.username and not p.password
    except (ValueError, TypeError): return False


def original_url(value):
    value = str(value or '').strip()
    for _ in range(5):
        if not valid_url(value): return ''
        p = urlsplit(value); host = p.hostname.lower()
        # Google Alerts commonly uses www.google.com/url?url=...
        if re.fullmatch(r'(?:www\.)?google\.(?:com|[a-z]{2}|(?:co|com)\.[a-z]{2})', host) and p.path == '/url':
            q = parse_qs(p.query); dest = (q.get('url') or q.get('q') or [''])[0]
            if valid_url(dest) and dest != value:
                value = dest; continue
        return value
    return value if valid_url(value) else ''


def canonical_url(value):
    value = original_url(value)
    if not value: return ''
    p = urlsplit(value)
    q = sorted((k,v) for k,v in parse_qsl(p.query, keep_blank_values=True) if not k.lower().startswith('utm_') and k.lower() not in TRACKING)
    return urlunsplit((p.scheme.lower(), p.netloc.lower(), p.path or '/', urlencode(q), ''))


def key_for(row):
    url = row['Link']; title = ' '.join(row['Title'].casefold().split())
    return hashlib.sha256(('url:'+url if url else 'title:'+title).encode()).hexdigest()


def is_blocked(url, domains):
    if not url: return False
    host = urlsplit(url).hostname or ''
    return any(host == d or host.endswith('.'+d) for d in domains)


def entry_date(entry):
    for field in ('published', 'updated'):
        t = entry.get(field+'_parsed')
        if t:
            try: return datetime(*t[:6], tzinfo=timezone.utc).astimezone(IST), field
            except (ValueError, TypeError, OverflowError): pass
        raw = entry.get(field)
        if raw:
            for parser in (parsedate_to_datetime, lambda s: datetime.fromisoformat(s.replace('Z','+00:00'))):
                try:
                    dt = parser(raw)
                    if dt.tzinfo is None: dt = dt.replace(tzinfo=IST)
                    return dt.astimezone(IST), field
                except (ValueError, TypeError, OverflowError, AttributeError): pass
    return None, 'unknown'


def wait_retry(response, attempt):
    seconds = 2 ** attempt + random.random()
    if response is not None:
        raw = response.headers.get('Retry-After')
        if raw:
            try: seconds = max(seconds, float(raw))
            except ValueError:
                try: seconds = max(seconds, (parsedate_to_datetime(raw)-datetime.now(timezone.utc)).total_seconds())
                except (ValueError, TypeError, OverflowError): pass
    # Avoid waiting hours in an unattended report; defer long rate limits to next run.
    if seconds > 120: raise RuntimeError('Server requested a retry delay over 120 seconds; deferred to next run')
    time.sleep(max(0, seconds))


def fetch(url, attempts=3):
    for attempt in range(attempts):
        response = None
        try:
            response = requests.get(url, timeout=(10, 30), headers={'User-Agent':'GoogleAlertsExcelExporter/4.0'}, stream=True)
            response.raise_for_status()
            body = bytearray()
            for chunk in response.iter_content(65536):
                body.extend(chunk)
                if len(body) > 10_000_000: raise ValueError('RSS response exceeds 10 MB')
            feed = feedparser.parse(bytes(body), response_headers={'content-location': response.url})
            if not feed.get('version') or (feed.get('bozo') and not feed.get('entries')):
                raise ValueError('Invalid or malformed RSS/Atom response')
            return feed
        except requests.HTTPError as e:
            if response is None or response.status_code not in (408, 425, 429, 500, 502, 503, 504) or attempt == attempts-1: raise
            LOG.warning('Temporary HTTP %s; retry %s/%s', response.status_code, attempt+1, attempts-1)
        except (requests.RequestException, ValueError) as e:
            if attempt == attempts-1: raise
            LOG.warning('Temporary fetch/parse problem (%s); retry %s/%s', type(e).__name__, attempt+1, attempts-1)
        finally:
            if response is not None: response.close()
        wait_retry(response, attempt)
    raise RuntimeError('Retry limit reached')


def error_label(exc):
    # Avoid logging private Google Alerts feed tokens from request URLs.
    if isinstance(exc, requests.HTTPError) and exc.response is not None:
        return f'HTTP {exc.response.status_code}'
    if isinstance(exc, requests.RequestException): return type(exc).__name__
    return f'{type(exc).__name__}: {str(exc)[:250]}'


def process_feed(item, a, domains, since, until):
    idx, url = item
    LOG.info('Fetching feed %s', idx)
    health = {'Feed #':idx, 'Feed Title':'', 'Status':'OK', 'Received':0, 'Eligible':0, 'Undated skipped':0, 'Error':''}
    rows = []
    try:
        feed = fetch(url)
        name = text(feed.get('feed', {}).get('title', '')) or f'Feed {idx}'
        health['Feed Title'] = name
        entries = feed.get('entries', [])
        health['Received'] = len(entries)
        if feed.get('bozo'):
            health['Status'] = 'WARNING'; health['Error'] = 'Malformed feed; available entries recovered'
        for e in entries:
            title = text(e.get('title')); link = canonical_url(e.get('link'))
            if not title and not link: continue
            if is_blocked(link, domains): continue
            dt, date_type = entry_date(e)
            if not dt and (since or until):
                health['Undated skipped'] += 1; continue
            if dt and ((since and dt.date() < since) or (until and dt.date() > until)): continue
            rows.append({'Title':title, 'Published':dt.date().isoformat() if dt else '', 'Alert timestamp (IST)':dt.isoformat(timespec='seconds') if dt else '', 'Date type':date_type, 'Summary':text(e.get('summary') or e.get('description'))[:a.max_summary], 'Source':urlsplit(link).hostname or '' if link else '', 'Feed Title':name, 'Link':link})
        health['Eligible'] = len(rows)
    except Exception as exc:
        health['Status'] = 'FAILED'; health['Error'] = error_label(exc)
        LOG.error('Feed %s failed: %s', idx, health['Error'])
        # Keep any entries already recovered but flag the feed as failed.
        health['Eligible'] = len(rows)
    return rows, health


def collect(urls, a, domains, since, until):
    merged = {}; health = []
    with ThreadPoolExecutor(max_workers=a.workers) as executor:
        # map preserves input order, even when requests finish out of order.
        for rows, status in executor.map(lambda x: process_feed(x,a,domains,since,until), enumerate(urls,1)):
            health.append(status)
            for row in rows:
                k = key_for(row)
                if k in merged:
                    old = merged[k]
                    names = list(dict.fromkeys(old['Feed Title'].split(' | ')+[row['Feed Title']]))
                    if row['Alert timestamp (IST)'] > old['Alert timestamp (IST)']: merged[k] = row
                    merged[k]['Feed Title'] = ' | '.join(names)
                else: merged[k] = row
    return sorted(merged.items(), key=lambda kv: (kv[1]['Alert timestamp (IST)'], kv[1]['Title'].casefold()), reverse=True), health


def set_cell(cell, value):
    if isinstance(value, str):
        cell.value = INVALID_XML.sub('',value)[:32767]
        cell.data_type = 's'  # Prevent RSS text being executed as an Excel formula.
    else: cell.value = value


def sheet(ws, columns, rows, widths):
    for j,h in enumerate(columns,1):
        c=ws.cell(1,j,h); c.font=Font(bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor='203864')
        ws.column_dimensions[get_column_letter(j)].width=widths.get(h,22)
    for i,row in enumerate(rows,2):
        for j,h in enumerate(columns,1):
            c=ws.cell(i,j); set_cell(c,row.get(h,''))
            c.alignment=Alignment(vertical='top',wrap_text=h in ('Title','Summary','Feed Title','Error'))
            if h=='Link' and valid_url(c.value):
                c.hyperlink=c.value; c.font=Font(color='0563C1',underline='single')
    ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions


def write_excel(path, rows, health, a, metrics):
    wb=Workbook(); ws=wb.active; ws.title='Articles'
    columns=['Title','Published','Alert timestamp (IST)','Date type','Summary','Source']
    if a.include_feed_title: columns.append('Feed Title')
    columns.append('Link')
    sheet(ws,columns,rows,{'Title':60,'Published':15,'Alert timestamp (IST)':30,'Summary':100,'Source':30,'Feed Title':45,'Link':65})
    sheet(wb.create_sheet('Feed health'),['Feed #','Feed Title','Status','Received','Eligible','Undated skipped','Error'],health,{'Feed Title':60,'Error':65})
    sheet(wb.create_sheet('Run summary'),['Metric','Value'],[{'Metric':k,'Value':v} for k,v in metrics.items()],{'Metric':35,'Value':75})
    path.parent.mkdir(parents=True,exist_ok=True)
    tmp=path.with_name(path.stem+'.tmp.xlsx')
    try:
        wb.save(tmp); os.replace(tmp,path)
    finally:
        tmp.unlink(missing_ok=True)
    LOG.info('Excel saved: %s (%d articles)',path,len(rows))


def send_email(cfg, subject, body, attachment=None):
    host=cfg.get('smtp_host','smtp.gmail.com'); port=int(cfg.get('smtp_port',465))
    mode=cfg.get('smtp_security','ssl').lower()
    user=cfg.get('sender','').strip()
    password=os.environ.get('GOOGLE_ALERTS_SMTP_PASSWORD','')
    if not password:
        # Optional plaintext JSON fallback; Windows setup uses DPAPI instead.
        password=cfg.get('smtp_password','')
    if host.lower()=='smtp.gmail.com': password=password.replace(' ','')
    recipients=cfg.get('recipients',[])
    if isinstance(recipients,str): recipients=[s.strip() for s in recipients.split(',') if s.strip()]
    if not user or '@' not in user or not password or not recipients or any(not isinstance(r,str) or '@' not in r for r in recipients):
        raise ValueError('Email configuration incomplete: sender, recipients, and SMTP app password are required')
    msg=EmailMessage(); msg['From']=user; msg['To']=', '.join(recipients); msg['Subject']=subject; msg.set_content(body)
    if attachment:
        msg.add_attachment(attachment.read_bytes(),maintype='application',subtype='vnd.openxmlformats-officedocument.spreadsheetml.sheet',filename=attachment.name)
    ctx=ssl.create_default_context()
    if mode=='ssl': client=smtplib.SMTP_SSL(host,port,timeout=45,context=ctx)
    elif mode=='starttls': client=smtplib.SMTP(host,port,timeout=45)
    else: raise ValueError('smtp_security must be ssl or starttls')
    with client as smtp:
        if mode=='starttls': smtp.ehlo(); smtp.starttls(context=ctx); smtp.ehlo()
        smtp.login(user,password)
        refused=smtp.send_message(msg)
        if refused: raise RuntimeError(f'SMTP rejected {len(refused)} recipient(s); some recipients may already have received the report')
    LOG.info('SMTP accepted message for %d recipient(s)',len(recipients))


def main():
    a=arguments(); setup_log(a.verbose); started=time.monotonic()
    db=None
    try:
        cfg=config(local_path(a.config))
        if a.test_email:
            send_email(cfg,'Google Alerts v4 – email test','SMTP test successful. This is a test message from your Google Alerts exporter.')
            return 0
        email_enabled=not a.no_email and a.email  # Existing GitHub email steps remain authoritative; SMTP is opt-in.
        domains=[str(x).strip().lower().lstrip('.') for x in cfg.get('blocked_domains',BLOCKED) if str(x).strip()]
        raw=local_path(a.feeds).read_text(encoding='utf-8-sig').splitlines()
        urls=list(dict.fromkeys(x.strip() for x in raw if x.strip() and not x.lstrip().startswith('#')))
        if not urls: raise ValueError('No RSS feed URLs found')
        if any(not valid_url(x) for x in urls): raise ValueError('Feed list contains an invalid URL; use one HTTP(S) URL per line')
        today=datetime.now(IST).date(); since=a.since; until=a.until
        if a.days_ago is not None: since=until=today-timedelta(days=a.days_ago)
        if a.lookback_days is not None: since=today-timedelta(days=a.lookback_days-1); until=today
        if since and until and since>until: raise ValueError('since must not be after until')
        if a.incremental:
            state=local_path(a.state); state.parent.mkdir(parents=True,exist_ok=True)
            db=sqlite3.connect(state,timeout=60,isolation_level=None)
            state_table = 'delivered' if email_enabled else 'exported'
            db.execute(f'CREATE TABLE IF NOT EXISTS {state_table} (key TEXT PRIMARY KEY, delivered_at TEXT NOT NULL)')
            # Serialize incremental runs to prevent duplicate emails from overlapping tasks.
            db.execute('BEGIN IMMEDIATE')
        items,health=collect(urls,a,domains,since,until)
        seen={r[0] for r in db.execute(f'SELECT key FROM {state_table}')} if db is not None else set()
        pending=[(k,r) for k,r in items if k not in seen]; rows=[r for _,r in pending]
        failed=sum(x['Status']=='FAILED' for x in health); warnings=sum(x['Status']=='WARNING' for x in health)
        status='FAILED' if failed==len(health) else 'PARTIAL' if failed or warnings else 'OK'
        stamp=datetime.now(IST).strftime('%Y%m%d_%H%M%S')
        outfile=local_path(a.outfile) if a.outfile else (local_path(a.outdir) if a.outdir else default_outdir())/f'google_alerts_{stamp}.xlsx'
        metrics={'Run time (IST)':datetime.now(IST).isoformat(timespec='seconds'),'Status':status,'Feeds':len(health),'Failed feeds':failed,'Warning feeds':warnings,'Unique eligible articles':len(items),'Previously exported/delivered':len(items)-len(rows),'New articles':len(rows),'Since':str(since or 'Not set'),'Until':str(until or 'Not set'),'Date note':'RSS publication/update timestamps, not verified publisher dates','Elapsed seconds':round(time.monotonic()-started,1)}
        write_excel(outfile,rows,health,a,metrics)
        if email_enabled:
            subject=f'[{status}] Google Alerts | {today:%d %b %Y} | {len(rows)} new articles'
            body='Daily Google Alerts report (IST)\n\n'+'\n'.join(f'{k}: {v}' for k,v in metrics.items())+'\n\nSee attached workbook, including Feed health. An empty report does not imply all feeds succeeded.\n'
            send_email(cfg,subject,body,outfile)
        if db is not None:
            # Only mark items after successful requested delivery/export. Failures remain eligible.
            db.executemany(f'INSERT OR IGNORE INTO {state_table} VALUES (?,?)',[(k,datetime.now(IST).isoformat()) for k,_ in pending])
            db.commit()
        LOG.info('Run finished: %s; %.1fs',status,time.monotonic()-started)
        return 3 if a.strict_feeds and status != 'OK' else 0
    except smtplib.SMTPAuthenticationError:
        LOG.error('SMTP authentication failed. Check sender, app password, and account SMTP policy. Report remains on disk.'); return 2
    except Exception as e:
        LOG.error('Run failed: %s',error_label(e)); return 2
    finally:
        if db is not None: db.close()


if __name__=='__main__': sys.exit(main())
