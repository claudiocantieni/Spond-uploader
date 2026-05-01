"""
Liest ein bestehendes Spond-Event und zeigt alle Felder — zum Prüfen der Reminder-Struktur.
Starten: python3 check_event.py
"""
import asyncio, json
from spond import spond as spond_lib

GRUPPE_ID = "149BE93397F74BE3A7688A448AAEF326"  # EN Test
EMAIL    = input("Spond E-Mail: ")
PASSWORT = input("Spond Passwort: ")

async def main():
    s = spond_lib.Spond(username=EMAIL, password=PASSWORT)
    events = await s.get_events(group_id=GRUPPE_ID)
    if not events:
        print("Keine Events gefunden.")
        return
    # Zuletzt erstelltes Event zuerst
    events.sort(key=lambda x: x.get("createdTime", ""), reverse=True)
    e = events[0]
    print(f"\nEvent: {e.get('heading')} — {e.get('startTimestamp')}")
    print(json.dumps(e, indent=2, ensure_ascii=False))
    await s.clientsession.close()

asyncio.run(main())
