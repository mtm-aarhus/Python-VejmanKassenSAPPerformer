"""This module contains the main process of the robot."""

from OpenOrchestrator.orchestrator_connection.connection import OrchestratorConnection
from OpenOrchestrator.database.queues import QueueElement
import pyodbc
from datetime import datetime
import json
import os

from create_invoices import run_zfi_fakturagrundlag, generate_csv, create_debitors
from generate_invoice_csv import generate_invoice_csv
from send_invoices import send_invoice
from update_vejman import update_case
from pez_client import PEZClient


# pylint: disable-next=unused-argument
def process(orchestrator_connection: OrchestratorConnection, queue_element: QueueElement | None = None) -> None:
    """Do the primary process of the robot."""
    vejmantoken = orchestrator_connection.get_credential("VejmanToken").password

    sql_server = orchestrator_connection.get_constant("SqlServer").value
    conn_string = "DRIVER={SQL Server};"+f"SERVER={sql_server};DATABASE=VejmanKassen;Trusted_Connection=yes;"
    conn = pyodbc.connect(conn_string)
    cursor = conn.cursor()
    
    faktura = json.loads(queue_element.data)
    sql_id = faktura.get("ID")
    vejmanid = faktura.get("VejmanID")
    orchestrator_connection.log_info(f"Running for SQL row with ID: {sql_id} - {vejmanid}")

    cursor.execute("""
        SELECT *
        FROM [VejmanKassen].[dbo].[VejmanFakturering]
        WHERE ID = ? AND FakturaStatus = 'TilFakturering'
    """, sql_id)
    row = cursor.fetchone()
    fakturafil = generate_invoice_csv(orchestrator_connection, conn, cursor, row)

    ordernumber = None

    success, debitorsororder = run_zfi_fakturagrundlag(fakturafil, orchestrator_connection)
    # Output file name based on date
    if not success:
        orchestrator_connection.log_info(f"Debitor ikke oprettet for SQL række: {sql_id}, forsøger at oprette")
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:-3]  # remove last 3 digits → milliseconds
        filename = f"{sql_id}_Debitorer_CSV_{timestamp}.csv"
        debitor_csv = generate_csv(debitorsororder, filename)
        create_debitors(debitor_csv, orchestrator_connection)
        os.remove(debitor_csv)
        success, debitorsororder = run_zfi_fakturagrundlag(fakturafil, orchestrator_connection)
    if success:
        orchestrator_connection.log_info("Debitor oprettet")
        if len(debitorsororder) == 1:
            ordernumber = debitorsororder[0]  # Extract the only item
        else:
            raise RuntimeError("Flere ordrenumre fundet, der burde kun være et.")
    else:
        raise RuntimeError("Fejlede indlæsning efter debitoroprettelse")

    orchestrator_connection.log_info(f"Afsender faktura for {sql_id} med ordrenummer {ordernumber}")       
    send_invoice(orchestrator_connection)
    cursor.execute("""
        UPDATE [VejmanKassen].[dbo].[VejmanFakturering]
        SET FakturaStatus = 'Faktureret',
            FakturaDato        = CAST(GETDATE() AS date),
            Ordrenummer        = ?
        WHERE ID = ?
    """, ordernumber, sql_id)
    conn.commit()
    os.remove(fakturafil)
    if not vejmanid == "Henstilling":
        update_case(vejmanid, vejmantoken)
    else:
        # Extract fields from SQL row
        pez_uuid = row.PEZUUID
        tilladelsestype = row.TilladelsesType
        totalpris = row.TotalPris
        startdato = row.Startdato
        slutdato = row.Slutdato
        antal_dage = row.AntalDage

        # --- PEZ comment if case came from PEZ ---
        if pez_uuid:
            pez_cred = orchestrator_connection.get_credential("PEZUI")
            pez_totp_secret = orchestrator_connection.get_credential("PEZUISecret").password
            pez_client = PEZClient(pez_cred.username, pez_cred.password, totp_secret=pez_totp_secret)

            orchestrator_connection.log_info(f"Sending PEZ comment for UUID {pez_uuid}")

            comment = pez_client.format_faktura_comment(
                order_number=ordernumber,
                tilladelsestype=tilladelsestype,
                totalpris=totalpris,
                startdato=startdato,
                slutdato=slutdato,
                antal_dage=antal_dage
            )

            pez_client.add_internal_comment(pez_uuid, comment)

            orchestrator_connection.log_info("PEZ comment added successfully")
