from pathlib import Path
from urllib.parse import urlsplit, unquote
import argparse
import csv
import re
import requests
from openpyxl import load_workbook

BASE = Path(__file__).resolve().parent


def limpar(texto):
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]', '-', str(texto or '')).strip(' .')


def main():
    parser = argparse.ArgumentParser(description='Download attachments from a Pipefy Excel export.')
    parser.add_argument('spreadsheet', type=Path)
    parser.add_argument('--sheet', default='Report')
    parser.add_argument('--output', type=Path, default=BASE / 'downloads')
    parser.add_argument('--attachment-columns', type=int, nargs='+', default=[10, 11, 12])
    parser.add_argument('--reference-column', type=int, default=2)
    parser.add_argument('--id-column', type=int, default=13)
    parser.add_argument('--title-column', type=int, default=14)
    args = parser.parse_args()
    columns = args.attachment_columns + [args.reference_column, args.id_column, args.title_column]
    if min(columns) < 1:
        parser.error('Column numbers must be positive.')
    PASTA = args.output
    PASTA.mkdir(parents=True, exist_ok=True)
    aba = load_workbook(args.spreadsheet, data_only=True)[args.sheet]
    if max(columns) > aba.max_column:
        parser.error('Configured column exceeds worksheet width.')
    tipos = {col - 1: f'Attachment-{col}' for col in args.attachment_columns}
    total = sucesso = falhas = 0
    with requests.Session() as sessao, (PASTA / 'log_downloads.csv').open('w', encoding='utf-8-sig', newline='') as log:
        relatorio = csv.writer(log, delimiter=';')
        relatorio.writerow(['Linha', 'Código', 'Tipo', 'Arquivo', 'Status'])
        for linha, dados in enumerate(aba.iter_rows(min_row=2, values_only=True), 2):
            contrato = limpar(dados[args.reference_column - 1] or 'Sem referência')
            titulo = limpar(dados[args.title_column - 1] or 'Sem título')
            codigo = limpar(dados[args.id_column - 1] or linha)[:40]
            for coluna, tipo in tipos.items():
                links = re.findall(r'https?://[^\s,]+', str(dados[coluna] or ''))
                for numero, url in enumerate(links, 1):
                    total += 1
                    ext = Path(unquote(urlsplit(url).path)).suffix
                    ext = ext if re.fullmatch(r'\.[A-Za-z0-9]{1,12}', ext) else '.bin'
                    nome = f'{total:03d} - {titulo} - {contrato}'[:150].rstrip(' .')
                    nome += f' - {tipo}_{numero:02d} - {codigo}{ext.lower()}'
                    destino = PASTA / nome
                    temporario = destino.with_suffix(destino.suffix + '.part')
                    try:
                        if destino.exists() and destino.stat().st_size > 0:
                            status = 'Já existente'
                        else:
                            with sessao.get(url, stream=True, timeout=(15, 120)) as resposta:
                                resposta.raise_for_status()
                                if 'text/html' in resposta.headers.get('Content-Type', '').lower():
                                    raise ValueError('Servidor retornou HTML, não um anexo')
                                with temporario.open('wb') as arquivo:
                                    for bloco in resposta.iter_content(chunk_size=65536):
                                        arquivo.write(bloco)
                            if not temporario.stat().st_size:
                                raise ValueError('Arquivo vazio')
                            temporario.replace(destino)
                            status = 'Baixado'
                        sucesso += 1
                    except Exception as erro:
                        temporario.unlink(missing_ok=True)
                        falhas += 1
                        # Nao registrar URLs assinadas ou tokens no log.
                        if isinstance(erro, requests.HTTPError):
                            status = f'Erro HTTP {erro.response.status_code}'
                        elif isinstance(erro, ValueError):
                            status = str(erro)
                        else:
                            status = f'Erro: {type(erro).__name__}'
                    print(f'[{total}] {status}: {nome}')
                    relatorio.writerow([linha, codigo, tipo, nome, status])
                    log.flush()
    print(f'\nTotal: {total} | OK: {sucesso} | Falhas: {falhas}')
    print(f'Pasta: {PASTA}')


if __name__ == '__main__':
    main()
