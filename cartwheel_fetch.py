"""
Recorre 'CARTWHEEL FLETE.xlsx', consulta el endpoint de Cartwheel para cada
EXTERNAL JOB ID y completa las columnas FLETE (driver.dsp.name) y
FLETE FEE (dsp.delivery_fee) en un nuevo archivo de salida.

Uso:
    python cartwheel_fetch.py
    python cartwheel_fetch.py --force                # re-consulta todo, incluso filas ya completas
    python cartwheel_fetch.py --limit 5              # solo procesa 5 filas pendientes (pruebas)
    python cartwheel_fetch.py --cookie "JSESSIONID=XXXX"   # actualizar cookie de sesion vencida
"""

import argparse
import random
import sys
import time
from datetime import datetime
from pathlib import Path

import openpyxl
import requests

BASE_URL = "https://app2.cartwheel.tech/app-portal/dynamic/motoclick/jobs/{job_id}"
DEFAULT_AUTH = "Basic bW90b2NsaWNrOm5oJEdIVDR5dSQ="
DEFAULT_COOKIE = "JSESSIONID=EDC435C627D67D0B38BC1B94A3CFC9FE"

DEFAULT_INPUT = "CARTWHEEL FLETE.xlsx"
DEFAULT_OUTPUT = "CARTWHEEL FLETE_actualizado.xlsx"
ERROR_LOG = "cartwheel_fetch_errors.log"

# Columnas (1-indexed): A=ID TCC, B=EXTERNAL JOB ID, C=DSP, D=FLETE, E=FLETE FEE
COL_ID_TCC = 1
COL_JOB_ID = 2
COL_DSP = 3
COL_FLETE = 4
COL_FLETE_FEE = 5


def log_error(message: str) -> None:
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{timestamp}] {message}"
    print(line)
    with open(ERROR_LOG, "a", encoding="utf-8") as f:
        f.write(line + "\n")


def fetch_job(session: requests.Session, job_id: str, timeout: int = 20) -> dict:
    url = BASE_URL.format(job_id=job_id)
    response = session.get(url, timeout=timeout)
    response.raise_for_status()
    return response.json()


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", default=DEFAULT_INPUT, help="Excel de entrada")
    parser.add_argument("--output", default=DEFAULT_OUTPUT, help="Excel de salida (checkpoint)")
    parser.add_argument("--delay-min", type=float, default=2.0, help="Espera minima entre peticiones (s)")
    parser.add_argument("--delay-max", type=float, default=3.0, help="Espera maxima entre peticiones (s)")
    parser.add_argument("--force", action="store_true", help="Re-consultar incluso filas que ya tienen FLETE")
    parser.add_argument("--limit", type=int, default=None, help="Procesar como maximo N filas pendientes")
    parser.add_argument("--auth", default=DEFAULT_AUTH, help="Header Authorization completo (Basic ...)")
    parser.add_argument("--cookie", default=DEFAULT_COOKIE, help="Header Cookie (ej: JSESSIONID=...)")
    args = parser.parse_args()

    if args.delay_min < 2.0:
        print("Por seguridad, --delay-min no puede ser menor a 2 segundos.")
        return 1
    if args.delay_max < args.delay_min:
        args.delay_max = args.delay_min

    input_path = Path(args.input)
    output_path = Path(args.output)

    # Si ya existe un checkpoint previo, retomamos desde ahi.
    source_path = output_path if output_path.exists() else input_path
    if not source_path.exists():
        print(f"No se encontro el archivo de entrada: {source_path}")
        return 1

    print(f"Cargando datos desde: {source_path}")
    wb = openpyxl.load_workbook(source_path)
    ws = wb.active

    headers = {
        "Authorization": args.auth,
        "Cookie": args.cookie,
    }
    session = requests.Session()
    session.headers.update(headers)

    total_rows = ws.max_row - 1  # sin header
    processed = 0
    skipped = 0
    success = 0
    errors = 0

    for row_idx in range(2, ws.max_row + 1):
        id_tcc = ws.cell(row=row_idx, column=COL_ID_TCC).value
        job_id = ws.cell(row=row_idx, column=COL_JOB_ID).value
        flete_cell = ws.cell(row=row_idx, column=COL_FLETE)

        if not job_id:
            log_error(f"Fila {row_idx} (ID TCC={id_tcc}): EXTERNAL JOB ID vacio, se omite.")
            continue

        already_done = flete_cell.value not in (None, "")
        if already_done and not args.force:
            skipped += 1
            continue

        if args.limit is not None and processed >= args.limit:
            print(f"Limite de {args.limit} filas alcanzado, deteniendo.")
            break

        try:
            data = fetch_job(session, job_id)
        except requests.exceptions.HTTPError as exc:
            status = exc.response.status_code if exc.response is not None else None
            if status in (401, 403):
                log_error(
                    f"Fila {row_idx} (job_id={job_id}): HTTP {status} - sesion/credenciales invalidas. "
                    f"Renueva la cookie JSESSIONID y vuelve a correr el script (retomara desde aqui)."
                )
                wb.save(output_path)
                return 1
            log_error(f"Fila {row_idx} (job_id={job_id}): error HTTP {status} - {exc}")
            errors += 1
            processed += 1
            time.sleep(random.uniform(args.delay_min, args.delay_max))
            continue
        except requests.exceptions.RequestException as exc:
            log_error(f"Fila {row_idx} (job_id={job_id}): error de red - {exc}")
            errors += 1
            processed += 1
            time.sleep(random.uniform(args.delay_min, args.delay_max))
            continue

        try:
            flete_fee = data["dsp"]["delivery_fee"]
            flete = data["driver"]["dsp"]["name"]
        except (KeyError, TypeError) as exc:
            log_error(f"Fila {row_idx} (job_id={job_id}): respuesta sin campos esperados ({exc})")
            errors += 1
            processed += 1
            time.sleep(random.uniform(args.delay_min, args.delay_max))
            continue

        ws.cell(row=row_idx, column=COL_FLETE, value=flete)
        ws.cell(row=row_idx, column=COL_FLETE_FEE, value=flete_fee)
        wb.save(output_path)

        success += 1
        processed += 1
        print(f"[{processed}/{total_rows}] fila {row_idx} job_id={job_id} -> FLETE={flete!r} FLETE FEE={flete_fee!r}")

        time.sleep(random.uniform(args.delay_min, args.delay_max))

    wb.save(output_path)
    print("\nResumen:")
    print(f"  Total filas (sin encabezado): {total_rows}")
    print(f"  Procesadas en esta corrida:   {processed}")
    print(f"  Exitosas:                     {success}")
    print(f"  Con error:                    {errors}")
    print(f"  Omitidas (ya completas):      {skipped}")
    print(f"  Archivo de salida: {output_path.resolve()}")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        print("\nInterrumpido por el usuario. El progreso ya guardado quedo en el archivo de salida.")
        sys.exit(130)
