import os
import re
import json
import random
import threading
from io import BytesIO
from flask import Flask, render_template, jsonify, send_file
from flask_socketio import SocketIO, emit
import openpyxl
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle

app = Flask(__name__)
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", "ipl2027-draft-secret")

ASYNC_MODE = os.environ.get("SOCKETIO_ASYNC_MODE", "threading")
socketio = SocketIO(app, cors_allowed_origins="*", async_mode=ASYNC_MODE)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_FILE = os.path.join(BASE_DIR, "draft-source.xlsx")
STATE_FILE = os.path.join(BASE_DIR, "draft_state.json")

lock = threading.Lock()


def norm_url_or_asset(val, prefix):
    raw = str(val or "").strip()
    if not raw:
        return ""

    # Convert common Google Drive share URLs to direct view URLs if present
    m = re.search(r"drive\.google\.com/file/d/([^/]+)", raw)
    if m:
        return f"https://drive.google.com/uc?export=view&id={m.group(1)}"

    lower = raw.lower()
    if lower.startswith("https://"):
        return raw
    if lower.startswith("http://"):
        return ""

    if raw.startswith("/"):
        return raw
    raw = raw.lstrip("./").replace("static/", "", 1)
    return f"/static/{prefix}/{raw}"


def resolve_player_photo(val):
    return norm_url_or_asset(val, "players")


def read_sheet_rows(wb, sheet_name):
    if sheet_name not in wb.sheetnames:
        return []
    ws = wb[sheet_name]
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []
    headers = [str(h or "").strip() for h in rows[0]]
    result = []
    for r in rows[1:]:
        if all(cell is None or str(cell).strip() == "" for cell in r):
            continue
        item = {}
        for i, h in enumerate(headers):
            if h:
                item[h] = r[i] if i < len(r) and r[i] is not None else ""
        result.append(item)
    return result


def load_from_excel():
    if not os.path.exists(EXCEL_FILE):
        return {
            "settings": {"name": "IPL 2027 Friends Wheel Draft", "maxRounds": 3},
            "friends": [],
            "ipl_teams": [],
            "players": [],
            "drafted_player_ids": [],
            "squad_roster": {},
            "round": 1,
            "phase": "COMPLETED",
            "wheel_friend_ids": [],
            "picked_friend_ids_this_round": [],
            "last_spun_friend_id": None,
            "active_picker_friend_id": None,
            "last_pick": None,
            "history": [],
        }

    wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)

    settings_rows = read_sheet_rows(wb, "Settings")
    s0 = settings_rows[0] if settings_rows else {}
    try:
        max_rounds = int(s0.get("maxRounds") or 3)
    except (TypeError, ValueError):
        max_rounds = 3

    settings = {
        "name": str(s0.get("name") or "IPL 2027 Friends Wheel Draft").strip(),
        "maxRounds": max(1, max_rounds),
    }

    friends = []
    for idx, r in enumerate(read_sheet_rows(wb, "Friends")):
        fid = str(r.get("id") or f"f{idx + 1}").strip()
        fname = str(r.get("name") or f"Friend {idx + 1}").strip()
        role = str(r.get("role") or "player").strip().lower()
        friends.append({
            "id": fid,
            "name": fname,
            "squadName": str(r.get("squadName") or r.get("teamName") or fname).strip(),
            "role": "host" if role == "host" else "player",
            "logo": norm_url_or_asset(r.get("logo"), "logos"),
        })

    ipl_teams = []
    for r in read_sheet_rows(wb, "IPLTeams"):
        code = str(r.get("code") or r.get("id") or "").strip().upper()
        if not code:
            continue
        ipl_teams.append({
            "code": code,
            "name": str(r.get("name") or code).strip(),
            "logo": norm_url_or_asset(r.get("logo"), "logos"),
        })

    seen_codes = {t["code"] for t in ipl_teams}
    players = []
    for idx, r in enumerate(read_sheet_rows(wb, "Players")):
        pid = str(r.get("id") or f"p{idx + 1}").strip()
        pname = str(r.get("name") or "").strip()
        if not pname:
            continue
        code = str(r.get("iplTeam") or r.get("team") or "IPL").strip().upper()
        if code not in seen_codes:
            seen_codes.add(code)
            ipl_teams.append({"code": code, "name": code, "logo": ""})
        players.append({
            "id": pid,
            "name": pname,
            "iplTeam": code,
            "role": str(r.get("role") or "").strip().upper(),
            "photo": resolve_player_photo(r.get("photo")),
        })

    friend_ids = [f["id"] for f in friends]
    return {
        "settings": settings,
        "friends": friends,
        "ipl_teams": ipl_teams,
        "players": players,
        "drafted_player_ids": [],
        "squad_roster": {fid: [] for fid in friend_ids},
        "round": 1,
        "phase": "IDLE" if friend_ids and players else "COMPLETED",
        "wheel_friend_ids": list(friend_ids),
        "picked_friend_ids_this_round": [],
        "last_spun_friend_id": None,
        "active_picker_friend_id": None,
        "last_pick": None,
        "history": [],
    }


def save_state(st):
    tmp = STATE_FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(st, f, indent=2)
    os.replace(tmp, STATE_FILE)


def is_valid_draft_state(st):
    return (
        isinstance(st, dict)
        and isinstance(st.get("friends"), list)
        and isinstance(st.get("ipl_teams"), list)
        and isinstance(st.get("players"), list)
        and isinstance(st.get("wheel_friend_ids"), list)
        and "phase" in st
    )


def load_state():
    if os.path.exists(STATE_FILE):
        try:
            with open(STATE_FILE, "r", encoding="utf-8") as f:
                loaded = json.load(f)
            if is_valid_draft_state(loaded):
                return loaded
        except Exception:
            pass
    st = load_from_excel()
    save_state(st)
    return st


state = load_state()


def broadcast():
    socketio.emit("state_sync", state)


def find_friend(fid):
    return next((f for f in state["friends"] if f["id"] == fid), None)


def find_player(pid):
    return next((p for p in state["players"] if p["id"] == pid), None)


def available_players_count():
    drafted = set(state["drafted_player_ids"])
    return sum(1 for p in state["players"] if p["id"] not in drafted)


def commit_player_pick(friend_id, player_id, actor="host"):
    if state["phase"] != "PICKING":
        return False, "Current phase is not PICKING."
    if friend_id != state["active_picker_friend_id"]:
        return False, "Only the active wheel winner can pick right now."

    friend = find_friend(friend_id)
    player = find_player(player_id)
    if not friend or not player:
        return False, "Invalid friend or player."

    drafted = set(state["drafted_player_ids"])
    if player_id in drafted:
        return False, f"{player['name']} is already drafted."

    drafted.add(player_id)
    state["drafted_player_ids"] = list(drafted)

    entry = {
        **player,
        "round": state["round"],
        "spinNumber": len(state["picked_friend_ids_this_round"]),
        "pickedBy": actor,
    }
    state["squad_roster"].setdefault(friend_id, []).append(entry)

    record = {
        "round": state["round"],
        "spinNumber": len(state["picked_friend_ids_this_round"]),
        "friendId": friend["id"],
        "friendName": friend["name"],
        "squadName": friend["squadName"],
        "playerId": player["id"],
        "playerName": player["name"],
        "iplTeam": player["iplTeam"],
        "role": player["role"],
        "pickedBy": actor,
    }
    state["last_pick"] = record
    state["history"].insert(0, record)
    state["active_picker_friend_id"] = None

    if available_players_count() == 0:
        state["phase"] = "COMPLETED"
    elif len(state["wheel_friend_ids"]) == 0:
        if state["round"] >= state["settings"]["maxRounds"]:
            state["phase"] = "COMPLETED"
        else:
            state["phase"] = "ROUND_COMPLETE"
    else:
        state["phase"] = "IDLE"

    save_state(state)
    broadcast()
    return True, "OK"


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/state")
def api_state():
    return jsonify(state)


@app.route("/api/export-squads-pdf")
def export_squads_pdf():
    with lock:
        draft_name = state.get("settings", {}).get("name", "IPL 2027 Friends Wheel Draft")
        friends = list(state.get("friends", []))
        roster_map = {k: list(v) for k, v in (state.get("squad_roster", {}) or {}).items()}

    buf = BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=landscape(A4),
        leftMargin=20,
        rightMargin=20,
        topMargin=22,
        bottomMargin=20,
    )
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "TitleStyle",
        parent=styles["Heading1"],
        fontSize=15,
        textColor=colors.HexColor("#0f172a"),
        spaceAfter=10,
    )
    cell_head = ParagraphStyle(
        "CellHead",
        parent=styles["Normal"],
        fontSize=9,
        leading=11,
        textColor=colors.white,
        fontName="Helvetica-Bold",
    )
    cell_body = ParagraphStyle(
        "CellBody",
        parent=styles["Normal"],
        fontSize=8,
        leading=10.5,
        textColor=colors.HexColor("#1e293b"),
    )

    elements = [
        Paragraph(f"{draft_name} — Final Squads", title_style),
        Spacer(1, 6),
    ]

    def build_friend_card(f):
        fid = f["id"]
        squad = f.get("squadName", f["name"])
        fname = f.get("name", fid)
        players = roster_map.get(fid, [])
        header = Paragraph(f"{squad} ({fname}) — {len(players)} Players", cell_head)

        if not players:
            body_html = "<i>No players drafted</i>"
        else:
            lines = [
                f"{idx + 1}. <b>{p.get('name', '')}</b> ({p.get('iplTeam', '')} • {p.get('role', 'PLAYER')})"
                for idx, p in enumerate(players)
            ]
            body_html = "<br/>".join(lines)

        card_tbl = Table([[header], [Paragraph(body_html, cell_body)]], colWidths=[385])
        card_tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1e3a8a")),
            ("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#f8fafc")),
            ("BOX", (0, 0), (-1, -1), 0.75, colors.HexColor("#94a3b8")),
            ("LEFTPADDING", (0, 0), (-1, -1), 8),
            ("RIGHTPADDING", (0, 0), (-1, -1), 8),
            ("TOPPADDING", (0, 0), (-1, 0), 5),
            ("BOTTOMPADDING", (0, 0), (-1, 0), 5),
            ("TOPPADDING", (0, 1), (-1, 1), 6),
            ("BOTTOMPADDING", (0, 1), (-1, 1), 6),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ]))
        return card_tbl

    grid_rows = []
    for i in range(0, len(friends), 2):
        left_card = build_friend_card(friends[i])
        right_card = build_friend_card(friends[i + 1]) if i + 1 < len(friends) else ""
        grid_rows.append([left_card, right_card])

    if grid_rows:
        outer = Table(grid_rows, colWidths=[398, 398], spaceBefore=2, spaceAfter=4)
        outer.setStyle(TableStyle([
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]))
        elements.append(outer)

    doc.build(elements)
    buf.seek(0)
    return send_file(
        buf,
        mimetype="application/pdf",
        as_attachment=True,
        download_name="IPL_2027_Final_Squads.pdf",
    )


@socketio.on("connect")
def on_connect():
    emit("state_sync", state)


@socketio.on("host_spin_wheel")
def on_spin_wheel():
    with lock:
        if state["phase"] != "IDLE":
            emit("draft_error", {"message": "Finish the active pick before spinning again."})
            return
        if not state["wheel_friend_ids"]:
            state["phase"] = "ROUND_COMPLETE" if state["round"] < state["settings"]["maxRounds"] else "COMPLETED"
            save_state(state)
            broadcast()
            return
        if available_players_count() == 0:
            state["phase"] = "COMPLETED"
            save_state(state)
            broadcast()
            return

        chosen_fid = random.choice(state["wheel_friend_ids"])
        state["wheel_friend_ids"] = [fid for fid in state["wheel_friend_ids"] if fid != chosen_fid]
        state["picked_friend_ids_this_round"].append(chosen_fid)
        state["last_spun_friend_id"] = chosen_fid
        state["active_picker_friend_id"] = chosen_fid
        state["phase"] = "PICKING"

        save_state(state)
        broadcast()


@socketio.on("friend_pick_player")
def on_friend_pick(data):
    data = data or {}
    friend_id = str(data.get("friendId") or "").strip()
    player_id = str(data.get("playerId") or "").strip()
    with lock:
        ok, msg = commit_player_pick(friend_id, player_id, actor=f"friend:{friend_id}")
        if not ok:
            emit("draft_error", {"message": msg})


@socketio.on("host_pick_player")
def on_host_pick(data):
    data = data or {}
    player_id = str(data.get("playerId") or "").strip()
    with lock:
        active_fid = str(data.get("friendId") or state.get("active_picker_friend_id") or "").strip()
        ok, msg = commit_player_pick(active_fid, player_id, actor="host")
        if not ok:
            emit("draft_error", {"message": msg})


@socketio.on("host_next_round")
def on_next_round():
    with lock:
        if state["phase"] != "ROUND_COMPLETE":
            emit("draft_error", {"message": "Current 10-spin round is not complete yet."})
            return
        if state["round"] >= state["settings"]["maxRounds"] or available_players_count() == 0:
            state["phase"] = "COMPLETED"
            save_state(state)
            broadcast()
            return

        state["round"] += 1
        state["wheel_friend_ids"] = [f["id"] for f in state["friends"]]
        state["picked_friend_ids_this_round"] = []
        state["last_spun_friend_id"] = None
        state["active_picker_friend_id"] = None
        state["phase"] = "IDLE"

        save_state(state)
        broadcast()


@socketio.on("host_undo_last_pick")
def on_undo_last_pick():
    with lock:
        if not state["history"]:
            emit("draft_error", {"message": "Nothing to undo."})
            return

        last = state["history"].pop(0)
        fid = last["friendId"]
        pid = last["playerId"]

        roster = state["squad_roster"].get(fid, [])
        for i in range(len(roster) - 1, -1, -1):
            if roster[i].get("id") == pid:
                roster.pop(i)
                break
        state["squad_roster"][fid] = roster
        state["drafted_player_ids"] = [x for x in state["drafted_player_ids"] if x != pid]

        if fid in state["picked_friend_ids_this_round"]:
            state["picked_friend_ids_this_round"].remove(fid)
        if fid not in state["wheel_friend_ids"]:
            state["wheel_friend_ids"].append(fid)

        state["last_spun_friend_id"] = fid
        state["active_picker_friend_id"] = fid
        state["last_pick"] = state["history"][0] if state["history"] else None
        state["phase"] = "PICKING"

        save_state(state)
        broadcast()


@socketio.on("host_reset_excel")
def on_reset_excel():
    global state
    with lock:
        state = load_from_excel()
        save_state(state)
        broadcast()


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    print(f"Starting IPL 2027 Friends Wheel Draft on http://127.0.0.1:{port} (async_mode={ASYNC_MODE})", flush=True)
    socketio.run(
        app,
        host="0.0.0.0",
        port=port,
        debug=False,
        allow_unsafe_werkzeug=True,
    )