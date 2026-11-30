# -*- coding: utf-8 -*-
"""Send today's ENMA Market Monitor report after team review."""

from datetime import datetime as dt
from pathlib import Path
import sys


REPORTS_DIR = Path.home() / (
    r"Eni\ENMA Global Portfolio-Market Analysis - Documenti"
    r"\Market Analysis\Report ENMA Market Monitor\daily_reports"
)
LOGO_PATH = REPORTS_DIR.parent.parent / (
    r"Report Flash Dati Mercato\images\plenitude_logo.png"
)
TEST_TO = "lorenzo.villa@eniplenitude.com"
TEST_CC = (
    "laura.vaccarone@eniplenitude.com;"
    "giuliafiorile.acciarini@eniplenitude.com;"
    "mattia.morale@eniplenitude.com"
)
# Replace these recipients when the definitive distribution list is ready.
FINAL_TO = "lorenzo.villa@eniplenitude.com"
FINAL_CC = (
    "laura.vaccarone@eniplenitude.com;"
    "giuliafiorile.acciarini@eniplenitude.com;"
    "mattia.morale@eniplenitude.com"
)


def create_mail(outlook, subject, to_whom, cc_whom, body, report_path):
    mail = outlook.CreateItem(0)
    mail.Subject = subject
    mail.To = to_whom
    mail.CC = cc_whom
    logo = mail.Attachments.Add(str(LOGO_PATH))
    logo.PropertyAccessor.SetProperty(
        "http://schemas.microsoft.com/mapi/proptag/0x3712001F", "logo"
    )
    mail.HTMLBody = body
    mail.Attachments.Add(str(report_path))
    return mail


def ask_send_confirmation():
    while True:
        response = input(
            "Dopo aver controllato la mail di prova, confermi l'invio definitivo? (y/n): "
        ).strip().lower()
        if response in ("yes", "y", "si", "s", "ok"):
            return True
        if response in ("no", "n"):
            return False
        print("Inserisci 'y' per confermare oppure 'n' per annullare.")


def main():
    import pywintypes
    import win32com.client as win32

    try:
        today = dt.today()
        report_path = REPORTS_DIR / (
            today.strftime("%Y%m%d") + "_Plenitude_Market_Report.html"
        )
        if not report_path.is_file():
            raise FileNotFoundError(f"Report di oggi non trovato: {report_path}")
        if not LOGO_PATH.is_file():
            raise FileNotFoundError(f"Logo non trovato: {LOGO_PATH}")

        subject = "ENMA Market Monitor " + today.strftime("%d/%m/%y")
        body = f"""
        Buongiorno,<br><br>
        in allegato il report giornaliero di <b>ENMA Market Monitor</b>
        aggiornato al <b>{today.strftime("%d/%m/%y")}</b>.<br><br>
        Buona giornata,<br>
        <p>
            <span style="color: #000000; font-weight:bold; font-family: 'Source Sans Pro', sans-serif;">Market Analysis Team</span><br>
            <span style="color: #000000; font-family: 'Source Sans Pro', sans-serif;">Energy Management (ENMA)</span><br>
        </p>
        <img src="cid:logo" alt="Plenitude" style="width: 180px; height: auto;">
        """
        outlook = win32.Dispatch("outlook.application")
        mail = create_mail(
            outlook, subject, FINAL_TO, FINAL_CC, body, report_path
        )
        mail_test = create_mail(
            outlook, subject + "_TEST", TEST_TO, TEST_CC, body, report_path
        )
        mail_test.Send()
        print("Mail di prova inviata al team per il controllo.")
        print("Oggetto: " + subject)
        print("Invio definitivo A: " + FINAL_TO)
        print("Invio definitivo CC: " + FINAL_CC)
        print("Allegato: " + str(report_path))

        if not ask_send_confirmation():
            print("Invio definitivo annullato.")
            return 0

        mail.Send()
        print("Mail definitiva inviata.")
        return 0
    except (OSError, ValueError, EOFError, pywintypes.com_error) as error:
        print(f"Errore durante la preparazione o l'invio della mail: {error}", file=sys.stderr)
        return 1
    except KeyboardInterrupt:
        print("\nOperazione interrotta: invio definitivo non confermato.", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())