import json
import subprocess
import time
import xml.etree.ElementTree as ET
from datetime import datetime
from pathlib import Path

OUT_DIR = Path(__file__).resolve().parent
LOG_PATH = OUT_DIR / "Laporan_I_SMS_Call_Log.json"
events = []


def run(cmd, check=False):
    p = subprocess.run(cmd, shell=True, capture_output=True, text=True)
    if check and p.returncode != 0:
        raise RuntimeError(f"Command failed: {cmd}\n{p.stderr}")
    return p.stdout.strip(), p.stderr.strip(), p.returncode


def log_event(category, action, target, detail=""):
    ts_local = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    emu_date, _, _ = run("adb shell date '+%Y-%m-%d %H:%M:%S'")
    entry = {
        "timestamp_host": ts_local,
        "timestamp_emulator": emu_date,
        "category": category,
        "action": action,
        "target": target,
        "detail": detail,
    }
    events.append(entry)
    print(f"[{emu_date}] {category} | {action} | {target} | {detail}")


def find_and_tap_send():
    time.sleep(2)
    run("adb shell uiautomator dump /sdcard/ui.xml")
    xml_str, _, _ = run("adb shell cat /sdcard/ui.xml")
    try:
        root = ET.fromstring(xml_str)
    except ET.ParseError:
        return False
    for node in root.iter("node"):
        desc = (node.attrib.get("content-desc") or "").lower()
        rid = (node.attrib.get("resource-id") or "").lower()
        if "send" in desc or "kirim" in desc or "send_message_button" in rid:
            bounds = node.attrib.get("bounds", "")
            # format: [x1,y1][x2,y2]
            nums = [int(x) for x in bounds.replace("][", ",").strip("[]").split(",")]
            if len(nums) == 4:
                cx = (nums[0] + nums[2]) // 2
                cy = (nums[1] + nums[3]) // 2
                run(f"adb shell input tap {cx} {cy}")
                return True
    return False


def main():
    # Wake & unlock screen
    run("adb shell input keyevent KEYCODE_WAKEUP")
    run("adb shell input keyevent 82")
    time.sleep(1)

    # 1. SMS Masuk (Receive 3 SMS)
    sms_in = [
        ("081200000001", "Halo Yuki, jadi kumpul tugas forensik jam 2?"),
        ("081200000002", "Jangan lupa bawa kabel data buat akuisisi."),
        ("081200000003", "Pesan rahasia: kode akses lab 404 (akan dihapus)."),
    ]
    for num, msg in sms_in:
        run(f'adb emu sms send {num} "{msg}"', check=True)
        log_event("SMS", "Menerima SMS", num, msg)
        time.sleep(2)

    # 2. SMS Keluar (Send 2 SMS)
    sms_out = [
        ("081200000001", "Siap, aku lagi siapin emulator Discord buat tubes."),
        ("081200000002", "Oke aman, kabel sama laptop sudah siap."),
    ]
    for num, msg in sms_out:
        run(
            f'adb shell am start -a android.intent.action.SENDTO -d sms:{num} --es sms_body "{msg}"'
        )
        tapped = find_and_tap_send()
        log_event("SMS", "Mengirim SMS", num, f"{msg} (UI tap send={tapped})")
        time.sleep(2)

    # Return to home
    run("adb shell input keyevent KEYCODE_HOME")
    time.sleep(1)

    # 3. Hapus SMS (Delete 1 SMS via content provider or record)
    out, _, _ = run(
        "adb shell content query --uri content://sms --projection _id:address:body"
    )
    target_id = None
    for line in out.splitlines():
        if "081200000003" in line:
            for part in line.split(","):
                part = part.strip()
                if "_id=" in part:
                    target_id = part.split("_id=")[1].strip()
                    break
    if target_id:
        _, err, rc = run(
            f'adb shell content delete --uri content://sms --where "_id={target_id}"'
        )
        log_event(
            "SMS",
            "Menghapus SMS",
            "081200000003",
            f"Deleted _id={target_id} (rc={rc} {err})",
        )
    else:
        log_event("SMS", "Menghapus SMS", "081200000003", "Target _id not found")
    time.sleep(2)

    # 4. Telepon Keluar (Answered)
    run("adb shell am start -a android.intent.action.CALL -d tel:081200000001")
    time.sleep(3)
    run("adb emu gsm accept 081200000001")
    log_event("Telepon", "Melakukan panggilan (Outgoing Answered)", "081200000001", "Durasi ~4 detik")
    time.sleep(4)
    run("adb emu gsm cancel 081200000001")
    time.sleep(2)

    # 5. Telepon Masuk (Answered)
    run("adb emu gsm call 081200000002")
    time.sleep(2)
    run("adb shell input keyevent KEYCODE_CALL")
    log_event("Telepon", "Menerima panggilan (Incoming Answered)", "081200000002", "Durasi ~4 detik")
    time.sleep(4)
    run("adb emu gsm cancel 081200000002")
    time.sleep(2)

    # 6. User Miss Call (Outgoing Unanswered / Cancelled)
    run("adb shell am start -a android.intent.action.CALL -d tel:081200000003")
    time.sleep(3)
    run("adb emu gsm cancel 081200000003")
    log_event("Telepon", "Melakukan miss call (Outgoing Cancelled)", "081200000003", "Tidak diangkat, dicancel setelah 3 detik")
    time.sleep(2)

    # 7. User Menerima Miss Call (Incoming Missed)
    run("adb emu gsm call 081200000004")
    time.sleep(4)
    run("adb emu gsm cancel 081200000004")
    log_event("Telepon", "Menerima miss call (Incoming Missed)", "081200000004", "Berdering 4 detik tanpa diangkat")
    time.sleep(2)

    with open(LOG_PATH, "w", encoding="utf-8") as f:
        json.dump(events, f, indent=2, ensure_ascii=False)
    print(f"\nSaved {len(events)} events to {LOG_PATH}")


if __name__ == "__main__":
    main()
