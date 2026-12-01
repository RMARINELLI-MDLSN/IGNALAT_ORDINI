#!/usr/bin/env python3
"""Esegue i file ordine SQL generati da genera_insert.py su SQL Server."""
import argparse
import getpass
import json
import os
from pathlib import Path
import re
import sys


def batches(sql):
    # GO e direttive vengono riconosciuti solo fuori da stringhe/commenti.
    state, depth, current = 'normal', 0, []
    for line in sql.splitlines(keepends=True):
        if state == 'normal':
            if re.match(r'^\s*:', line):
                raise ValueError('Direttiva SQLCMD non supportata: usare i file dei singoli ordini')
            if re.fullmatch(r'\s*GO\s*(?:--[^\r\n]*)?[\r\n]*', line, re.I):
                if ''.join(current).strip():
                    yield ''.join(current)
                current = []
                continue
            if re.match(r'^\s*GO\s+\d', line, re.I):
                raise ValueError('GO con ripetizione non supportato')
        current.append(line)
        i = 0
        while i < len(line):
            c, pair = line[i], line[i:i+2]
            if state == 'comment':
                if pair == '/*': depth += 1; i += 2; continue
                if pair == '*/':
                    depth -= 1
                    if depth == 0: state = 'normal'
                    i += 2; continue
            elif state in ('quote', 'double', 'bracket'):
                end = {'quote': "'", 'double': '"', 'bracket': ']'}[state]
                if c == end:
                    if pair == end * 2: i += 2; continue
                    state = 'normal'
            else:
                if pair == '--': break
                if pair == '/*': state = 'comment'; depth = 1; i += 2; continue
                if c == "'": state = 'quote'
                elif c == '"': state = 'double'
                elif c == '[': state = 'bracket'
            i += 1
    if state != 'normal':
        raise ValueError('Stringa, identificatore o commento SQL non chiuso')
    if ''.join(current).strip():
        yield ''.join(current)


def odbc_value(value):
    return '{' + str(value).replace('}', '}}') + '}'


def connection_string(config):
    sql = config['sql_server']
    for key in ('server', 'database', 'driver'):
        if not sql.get(key) or str(sql[key]).startswith('INSERISCI_'):
            raise ValueError(f'Configurare sql_server.{key} in config.json')
    parts = [f'{key}={odbc_value(sql[field])}' for key, field in
             [('DRIVER', 'driver'), ('SERVER', 'server'), ('DATABASE', 'database')]]
    auth = sql.get('autenticazione', 'windows')
    if auth == 'windows':
        parts.append('Trusted_Connection=yes')
    elif auth == 'sql':
        if not sql.get('utente'):
            raise ValueError('Configurare sql_server.utente')
        password = os.environ.get(sql.get('password_env', 'SQLSERVER_PASSWORD'))
        if password is None:
            password = getpass.getpass('Password SQL Server: ')
        parts += ['UID=' + odbc_value(sql['utente']), 'PWD=' + odbc_value(password)]
    else:
        raise ValueError('autenticazione deve essere windows oppure sql')
    parts += ['Encrypt=' + ('yes' if sql.get('encrypt', True) else 'no'),
              'TrustServerCertificate=' + ('yes' if sql.get('trust_server_certificate', False) else 'no')]
    return ';'.join(parts)


def prepare(config, config_path, override=None):
    root = Path(override or config['cartella_sql']).expanduser()
    if not root.is_absolute():
        root = config_path.parent / root
    root = root.resolve()
    if not root.is_dir():
        raise ValueError(f'Cartella SQL non trovata: {root}')
    excluded = {str(n).casefold() for n in config.get('escludi_file', [])}
    excluded.add('esegui_tutti.sql')
    candidates = root.rglob('*') if config.get('ricorsivo', True) else root.iterdir()
    files = sorted((p for p in candidates if p.is_file() and p.suffix.lower() == '.sql'
                    and p.name.casefold() not in excluded),
                   key=lambda p: p.relative_to(root).as_posix().casefold())
    if not files:
        raise ValueError(f'Nessun file SQL da eseguire in {root}')
    prepared = []
    for path in files:
        try:
            chunks = list(batches(path.read_text(encoding=config.get('encoding', 'utf-8-sig'))))
        except (ValueError, UnicodeError) as exc:
            raise ValueError(f'{path.name}: {exc}') from exc
        if not chunks:
            raise ValueError(f'File SQL vuoto: {path}')
        prepared.append((path, chunks))
    return root, prepared


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--config', type=Path, default=Path(__file__).with_name('config.json'))
    parser.add_argument('--cartella', help='Sostituisce cartella_sql del config')
    parser.add_argument('--dry-run', action='store_true', help='Elenca e valida senza collegarsi al DB')
    args = parser.parse_args()
    connection = None
    completed = 0
    active = None
    commit_started = False
    try:
        config_path = args.config.resolve()
        config = json.loads(config_path.read_text(encoding='utf-8-sig'))
        root, prepared = prepare(config, config_path, args.cartella)
        for path, chunks in prepared:
            print(f'{path.relative_to(root)} ({len(chunks)} batch)', flush=True)
        print(f'Totale: {len(prepared)} file; esegui_tutti.sql escluso.', flush=True)
        if args.dry_run:
            print('Controllo completato: nessuna connessione o query eseguita.')
            return 0
        connstr = connection_string(config)
        try:
            import pyodbc
        except ImportError:
            raise ValueError('Installare la dipendenza: python -m pip install pyodbc') from None
        connection = pyodbc.connect(connstr, autocommit=False,
                                    timeout=int(config.get('timeout_connessione', 15)))
        connection.timeout = int(config.get('timeout_query', 120))
        for active, chunks in prepared:
            cursor = connection.cursor()
            try:
                cursor.execute('SET XACT_ABORT ON; SET NOCOUNT ON;')
                for chunk in chunks:
                    cursor.execute(chunk)
                    while cursor.nextset():
                        pass
                completed += 1
                print(f'OK {active.relative_to(root)} - in attesa del commit globale', flush=True)
            finally:
                cursor.close()
        commit_started = True
        connection.commit()
        print(f'Commit globale completato: {completed} file salvati.')
        return 0
    except (Exception, KeyboardInterrupt) as exc:
        print(f'ERRORE: {exc}', file=sys.stderr)
        if connection is not None:
            try:
                connection.rollback()
                print('Rollback globale completato.', file=sys.stderr)
            except Exception:
                print('Rollback non confermato: verificare lo stato sul database.', file=sys.stderr)
        if active:
            print(f'File interrotto: {active}', file=sys.stderr)
        if commit_started:
            print('Errore durante il commit: verificare sul server l’esito prima di riprovare.', file=sys.stderr)
        else:
            print(f'File elaborati prima dell’errore: {completed}; nessun commit eseguito. Nessun retry automatico.', file=sys.stderr)
        return 1
    finally:
        if connection is not None:
            connection.close()


if __name__ == '__main__':
    sys.exit(main())
