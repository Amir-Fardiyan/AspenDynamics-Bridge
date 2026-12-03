"""
Thin utility layer around Aspen Modeler (ACM) for discovering variables and exporting
dynamic simulation results to Excel, SQLite, or InfluxDB — plus a helper to feed
pre-generated noise CSVs (t,C,F) into the model and record outputs step-by-step.

Key additions in this version:
- SimulationVariables.feed_noises_to_simulation(...): read noise CSVs and drive Aspen
- SimulationVariables.run_export_to_influxdb(...): pure "write-a-point" logger
- NEW: per-variable series mode ("long") with metadata tags parsed from variable names:
       equipment / tray / component (e.g., OH).

Noise CSV format expected by feed_noises_to_simulation:
  header: t,C,F
  rows  : time, feed_concentration, feed_flow
The 't' unit is set via time_unit={"seconds","minutes","hours"}.

NOTE: Requires Windows with Aspen Modeler + COM (comtypes) and influxdb-client package.
"""

import os
import comtypes.client
from comtypes import CLSCTX_LOCAL_SERVER 
from comtypes import automation 
import subprocess
import time
import logging
from math import isfinite
import numpy as np
from dataclasses import dataclass, field
from typing import List, Optional, Iterable, Dict, Tuple
import sqlite3
from datetime import datetime, timezone, timedelta
try:
    from zoneinfo import ZoneInfo  # Python 3.9+
except Exception:
    ZoneInfo = None
import openpyxl
from influxdb_client import InfluxDBClient, Point, WritePrecision
from influxdb_client.client.write_api import WriteOptions
import re

__all__ = ["Variable", "ScheduleVar", "scheduleVar", "SimulationVariables"]

# ---------- Logging ----------
_LOG = logging.getLogger("sim_bridge")
if not _LOG.handlers:
    handler = logging.StreamHandler()
    formatter = logging.Formatter("[%(levelname)s] %(message)s")
    handler.setFormatter(formatter)
    _LOG.addHandler(handler)
    _LOG.setLevel(logging.INFO)

# ---------- Data containers ----------
@dataclass
class Variable:
    """Holds a user-facing name and a bound ACM variable object."""
    name: str
    sim_obj: object | None = None
    # NEW: optional metadata to aid tag extraction (e.g., equipment='STRIPPER')
    meta: Dict[str, str] = field(default_factory=dict)

@dataclass
class ScheduleVar:
    """(Kept for backward compatibility; not used by the noise replayer in this version)."""
    var_name: str
    noise_import_time: float
    change_percentage_value: float

# Backward-compat alias (original code used `scheduleVar`)
scheduleVar = ScheduleVar

# ---------- Main wrapper ----------
class SimulationVariables:
    """
    Convenience wrapper around Aspen Modeler (ACM) COM for:
    - Launching/connecting to a model
    - Discovering variables of interest
    - Exporting dynamic results to Excel, SQLite
    - Logging arbitrary fields to InfluxDB
    - Replaying noise CSVs (t,C,F) into the model and logging outputs
    """

    def __init__(self, Simulation_PATH: str, *, aspen_exe_path: Optional[str] = None, connect_timeout_s: float = 30.0):
        self.simulation = self._connect_sim(Simulation_PATH, aspen_exe_path, connect_timeout_s)
        self.variables: List[Variable] = self._init_variables()
        self.var_dict = {var.name: var for var in self.variables}

    # ----- Aspen connection -----
    def _connect_sim(self, Simulation_PATH: str, aspen_exe_path: Optional[str], timeout_s: float):
        AD_path = aspen_exe_path or r"C:\Program Files\AspenTech\AMSystem V14.0\Bin\AspenModeler.exe"
        model_path = os.path.abspath(Simulation_PATH)

        _LOG.info("Starting ACM via CreateObject...")
        last_err: Optional[Exception] = None
        app = None
        for progid in ("ACM Application", "ACM Application 4000"):
            try:
                app = comtypes.client.CreateObject(progid, clsctx=CLSCTX_LOCAL_SERVER)
                break
            except Exception as e:
                last_err = e
        if app is None:
            raise RuntimeError("Failed to CreateObject for ACM Application") from last_err

        # Optional: show UI (helps debugging)
        try:
            app.Visible = False
        except Exception:
            pass

        # Give a tiny moment for the app to finish bootstrapping
        time.sleep(1.0)

        # Explicitly open the document using Invoke to avoid late-binding ambiguities
        try:
            self.invoke(app, "OpenDocument", model_path)
        except Exception as e:
            # Fallback: if OpenDocument failed, try launching exe then re-try
            _LOG.warning("OpenDocument via CreateObject failed; trying to launch exe then re-open: %s", e)
            subprocess.Popen([AD_path, model_path])
            # wait a bit and retry against the same app
            time.sleep(2.0)
            self.invoke(app, "OpenDocument", model_path)

        try:
            app.PrintToMessageWindow("connected to simulation successfully")
        except Exception:
            pass

        AD_Simulation = app.Simulation
        _LOG.info("Connected to Aspen simulation.")
        return AD_Simulation

    # ----- Invoke helper -----
    def invoke(self, obj, name: str, *args):
        """Force-call a COM IDispatch method (METHOD flag), bypassing dynamic late-binding quirks."""
        disp = getattr(obj, "_comobj", obj)
        dispid, = disp.GetIDsOfNames(name)
        return disp.Invoke(dispid, *args, _invkind=automation.DISPATCH_METHOD)

    # ----- States helper using Invoke -----
    def states(self, block_name: str,
            pat1: str="~", pat2: str="~", prefix: str="",
            include_hidden: bool=False, exact: bool=False,
            include_inputs: bool=True, include_outputs: bool=False):
        """Return list[Variable] for all matches in the block (always a Python list)."""
        out = []
        block = self.simulation.Flowsheet.blocks.item(block_name)
        res = self.invoke(block, "FindMatchingVariables",
                        pat1, pat2, prefix, include_hidden, exact, include_inputs, include_outputs)
        if res is None:
            return out
        try:
            cnt = int(getattr(res, "Count"))
        except Exception:
            cnt = 0
        if cnt > 0:
            for j in range(1, cnt + 1):
                try:
                    v = self.invoke(res, "Item", j)
                except Exception:
                    v = res.Item(j)
                name = getattr(v, "Name", None) or f"Var{j}"
                out.append(Variable(name=f"{block_name}.{name}", sim_obj=v, meta={"equipment": block_name}))
        else:
            name = getattr(res, "Name", None) or "Var"
            out.append(Variable(name=f"{block_name}.{name}", sim_obj=res, meta={"equipment": block_name}))
        return out

    def flooding_factor(self, column_name: str) -> List[Variable]:
        """Return Flood_fac for all stages of a column block using METHOD-invoke throughout."""
        b = self.invoke(self.simulation.Flowsheet.blocks, "Item", column_name)   # blocks.Item(column_name)
        try:
            b = comtypes.client.GetBestInterface(b)
        except Exception:
            pass
        n = int(comtypes.client.GetBestInterface(self.invoke(b, "Resolve", "nstage")).value)  # Resolve("nstage").value
        out = []
        for i in range(1, n + 1):
            st = self.invoke(self.invoke(b, "Resolve", f"stage({i})"), "Resolve", "Flood_fac")  # stage(i).Resolve("Flood_fac")
            try:
                sv = comtypes.client.GetBestInterface(st)
            except Exception:
                sv = st
            name = getattr(sv, "Name", None) or getattr(sv, "name", None) or f"stage{i}.Flood_fac"
            out.append(Variable(name=name, sim_obj=st, meta={"equipment": column_name, "tray": str(i)}))
        return out

    # ----- Variable discovery -----
    def _init_variables(self) -> List[Variable]:
        """
        Bind a curated set of variables. Adjust lists below to your flowsheet naming.
        """
        var_map = [
            ("Feed_Flow", "FEED_FC", "PV"),
            ("Feed_Flow_SPs", "FEED_FC", "SP"),
            ("Abs_SLevel", "ABSORBER_SumpLC", "PV"),
            ("STR_SLevel", "STRIPPER_SumpLC", "PV"),
            ("CO2_in_Treated_GAS", "CC", "PV"),
            ("MUT_Level", "MUTANK_LC", "PV"),
            ("KReb_Level", "KETLEREB_LC", "PV"),
            ("STR_Stage5_Temp", "STRIPPER_TC", "PV"),
            ("RFLXD_Level", "RFLXDRUM_LC", "PV"),
            ("RFLXD_Press", "RFLXDRUM_PC", "PV"),
            ("Condenser_Temp", "CONDENS_TC", "PV"),
            ("SolCool_Temp", "SOLCOOL_TC", "PV"),
        ]
        var_map2 = [
            ("CO2_CONC_FEED", "FLUEGAS", "CO2"),
            ("O2_CONC_FEED", "FLUEGAS", "O2"),
        ]
        result: List[Variable] = []
        for name, block_name, tag in var_map:
            obj = self.simulation.Flowsheet.blocks.item(block_name).resolve(tag)
            result.append(Variable(name=name, sim_obj=obj, meta={"equipment": block_name}))
        for name, block_name, tag in var_map2:
            obj = self.simulation.Flowsheet.Streams.item(block_name).resolve(f'ZR("{tag}")')
            result.append(Variable(name=name, sim_obj=obj, meta={"equipment": f"STREAM:{block_name}", "component": tag}))
        return result

    def get_variables(self) -> List[Variable]:
        """Return the pre-bound variable list."""
        return self.variables

    # ----- Utilities -----
    def set_variable_value(self, name: str, new_value: float):
        """Safely set an ACM variable by the friendly name you defined."""
        if name in self.var_dict and self.var_dict[name].sim_obj:
            self.var_dict[name].sim_obj.value = new_value
        else:
            raise ValueError(f"Variable '{name}' not found")

    @staticmethod
    def sanitize_column_name(name: str) -> str:
        name = name.replace("+", "plus").replace("-", "negative")
        return re.sub(r"[^\w]", "_", name)

    @staticmethod
    def _sanitize_tag_value(s: str) -> str:
        """Make tag values safe and compact (keep significant tokens)."""
        s = str(s).replace('"', '').replace("'", "").strip()
        s = re.sub(r"\s+", "_", s)
        return s

    def _extract_tags_from_var(self, v: Variable) -> Dict[str, str]:
        """
        NEW:
        Try to infer per-variable tags from (a) provided meta, (b) friendly name,
        (c) ACM object's Name/spec strings.
        Extracts: equipment, tray, component (if found).
        """
        tags: Dict[str, str] = {}
        # 1) meta (explicit hints win)
        for k in ("equipment", "tray", "component"):
            if k in (v.meta or {}):
                tags[k] = v.meta[k]

        # 2) compose a search corpus
        friendly = v.name or ""
        raw_name = ""
        raw_spec = ""
        try:
            raw_name = getattr(v.sim_obj, "Name", "") or ""
        except Exception:
            pass
        try:
            raw_spec = getattr(v.sim_obj, "spec", "") or ""
        except Exception:
            pass
        corpus = " | ".join([friendly, raw_name, raw_spec])

        # equipment (fallbacks)
        if "equipment" not in tags:
            m = re.match(r"^([A-Za-z0-9]+)[\._]", friendly)
            if m:
                tags["equipment"] = m.group(1)
            else:
                m = re.match(r"^([A-Z]{3,})_", friendly)
                if m:
                    tags["equipment"] = m.group(1)

        # tray/stage
        if "tray" not in tags:
            for pat in (r"[Ss]tage\((\d+)\)", r"[Tt]ray\((\d+)\)", r"\bS(?:tage)?[_\- ]?(\d+)\b", r"\bTRAY[_\- ]?(\d+)\b", r"\bTR(\d+)\b"):
                m = re.search(pat, corpus)
                if m:
                    tags["tray"] = m.group(1)
                    break

        # component
        if "component" not in tags:
            for pat in (r'ZR\("([^"]+)"\)', r'COMP\("([^"]+)"\)', r'ZR\[([^\]]+)\]', r'Z\("([^"]+)"\)', r'\bcomp[_\s:]*([A-Za-z0-9\+\-]+)\b'):
                m = re.search(pat, corpus, flags=re.IGNORECASE)
                if m:
                    tags["component"] = m.group(1)
                    break

        # sanitize
        for k in list(tags):
            tags[k] = self._sanitize_tag_value(tags[k])

        return tags

    # ----- Excel export -----
    def run_export_to_excel(self, variables: List[Variable], schedule: List[ScheduleVar],
                            file_name: str, end_time: float = 10, step: float = 0.2):
        if openpyxl is None:
            raise RuntimeError("openpyxl is not installed. `pip install openpyxl` to enable Excel export.")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Simulation Data"
        ws.cell(row=1, column=1, value="Simulation time")
        for col, v in enumerate(variables, start=2):
            ws.cell(row=1, column=col, value=v.name)
            ws.cell(row=2, column=col, value=getattr(v.sim_obj, "units", ""))
            ws.cell(row=3, column=col, value=getattr(v.sim_obj, "spec", ""))
        self.simulation.RunMode = "Dynamic"
        self.simulation.Restart(True)
        row = 4
        applied: set[tuple[str, float]] = set()
        while self.simulation.Time < end_time:
            self.simulation.RunMode = "Dynamic"
            self.simulation.EndTime = round(self.simulation.Time + step, 3)
            self.simulation.Run(False)
            while self.simulation.State == "Running":
                time.sleep(1)
            for s in schedule:
                key = (s.var_name, s.noise_import_time)
                if key not in applied and round(float(self.simulation.Time), 6) >= round(s.noise_import_time, 6):
                    var = self.var_dict.get(s.var_name)
                    if var:
                        new_val = var.sim_obj.value * (1 + s.change_percentage_value / 100)
                        self.set_variable_value(s.var_name, new_val)
                    applied.add(key)
            ws.cell(row=row, column=1, value=float(self.simulation.Time))
            for col, v in enumerate(variables, start=2):
                ws.cell(row=row, column=col, value=float(v.sim_obj.value))
            os.makedirs(os.path.dirname(os.path.abspath(file_name)) or ".", exist_ok=True)
            wb.save(f"{file_name}.xlsx")
            row += 1
        wb.save(f"{file_name}.xlsx")
        _LOG.info("Data saved to Excel: %s.xlsx", file_name)

    # ----- SQLite export -----
    def run_export_to_sqlite(self, variables: List[Variable], schedule: List[ScheduleVar],
                             db_path: str, table_name: str = "simulation_data",
                             end_time: float = 10.0, step: float = 0.2):
        os.makedirs(os.path.dirname(os.path.abspath(db_path)) or ".", exist_ok=True)
        conn = sqlite3.connect(db_path)
        cursor = conn.cursor()
        cursor.execute(f'DROP TABLE IF EXISTS "{table_name}"')
        conn.commit()
        sanitized_names = [self.sanitize_column_name(v.name) for v in variables]
        columns_sql = ", ".join([f'"{name}" REAL' for name in sanitized_names])
        create_table_sql = f"""
        CREATE TABLE IF NOT EXISTS "{table_name}" (
            time REAL,
            {columns_sql}
        )"""
        cursor.execute(create_table_sql)
        conn.commit()
        self.simulation.RunMode = "Dynamic"
        self.simulation.Restart(True)
        applied: set[tuple[str, float]] = set()
        while self.simulation.Time < end_time:
            self.simulation.RunMode = "Dynamic"
            self.simulation.EndTime = round(self.simulation.Time + step, 3)
            self.simulation.Run(False)
            while self.simulation.State == "Running":
                time.sleep(2)
            for s in schedule:
                key = (s.var_name, s.noise_import_time)
                if key not in applied and round(float(self.simulation.Time), 6) >= round(s.noise_import_time, 6):
                    var = self.var_dict.get(s.var_name)
                    if var:
                        new_val = var.sim_obj.value * (1 + s.change_percentage_value / 100)
                        self.set_variable_value(s.var_name, new_val)
                    applied.add(key)
            values = [float(self.simulation.Time)] + [float(v.sim_obj.value) for v in variables]
            all_columns = ["time"] + sanitized_names
            column_str = ", ".join([f'"{col}"' for col in all_columns])
            placeholders = ", ".join(["?"] * len(values))
            cursor.execute(f'INSERT INTO "{table_name}" ({column_str}) VALUES ({placeholders})', values)
            conn.commit()
        conn.close()
        _LOG.info("Data saved to SQLite database: %s (table=%s)", db_path, table_name)

    @staticmethod
    def _scan_noise_files(noise_dir: str, pattern: str = r"noise_\d+__.+\.csv") -> List[str]:
        files: List[str] = []
        for root, _, fnames in os.walk(noise_dir):
            for fn in fnames:
                if re.fullmatch(pattern, fn):
                    files.append(os.path.join(root, fn))
        files.sort()
        if not files:
            raise FileNotFoundError(f"No noise files matching '{pattern}' under: {noise_dir}")
        return files

    @staticmethod
    def _read_noise_csv(path: str) -> Tuple[np.ndarray, np.ndarray, np.ndarray, Optional[np.ndarray]]:
        # Detect header
        with open(path, "r", encoding="utf-8", errors="ignore") as f:
            first = f.readline()
        has_header = ("t" in first) and ("C" in first) and ("F" in first)

        # Load data
        data = np.genfromtxt(path, delimiter=",", skip_header=1 if has_header else 0)
        if isinstance(data, float) and np.isnan(data):
            empty = np.array([], float)
            return empty, empty, empty, None
        if data.ndim == 1:
            data = data.reshape(1, -1)
        if data.shape[1] < 3:
            raise ValueError(f"{path}: expected 3 columns 't,C,F', got shape={data.shape}")

        # Required columns
        t = np.asarray(data[:, 0], dtype=float)
        C = np.asarray(data[:, 1], dtype=float)
        F = np.asarray(data[:, 2], dtype=float)

        # Optional 4th column (dC0_plus_O2init or similar); None if absent
        d_opt = np.asarray(data[:, 3], dtype=float) if data.shape[1] >= 4 else None

        # Keep strictly increasing time
        if t.size == 0:
            return t, C, F, d_opt
        keep = [0]
        for i in range(1, len(t)):
            if t[i] > t[keep[-1]]:
                keep.append(i)

        keep = np.asarray(keep, dtype=int)
        t, C, F = t[keep], C[keep], F[keep]
        if d_opt is not None:
            d_opt = d_opt[keep]

        return t, C, F, d_opt

    @staticmethod
    def _infer_tags_from_path(path: str) -> Dict[str, str]:
        tags: Dict[str, str] = {}
        parent = os.path.basename(os.path.dirname(path))
        if parent in ("a", "b"):
            tags["split"] = parent
        m_base = re.search(r"(?:^|/)base_(\d+)(?:/|$)", path.replace("\\", "/"))
        if m_base:
            tags["base_id"] = m_base.group(1)
        bn = os.path.basename(path)
        m = re.match(r"noise_(\d+)__([^.]+)\.csv$", bn)
        if m:
            tags["run_index"] = m.group(1)
            tags["noise_type"] = m.group(2)
        tags["noise_file"] = bn
        return tags

    def run_export_to_influxdb(
        self,
        *,
        # --- File inputs ---
        noise_dir: Optional[str] = None,
        noise_files: Optional[Iterable[str]] = None,

        # --- Manual tags (per parallel script) ---
        base_id: int,                # e.g., 1..4
        split: str,                  # 'a' or 'b'

        # --- Map CSV inputs to sim variables ---
        flow_var_name: str = "Feed_Flow_SPs",   # CSV F -> this var
        conc_var_name: str = "CO2_CONC_FEED",   # CSV C -> this var
        conc_var_name_o2: str = "O2_CONC_FEED", # CSV O2 (REQUIRED 4th column) -> this var

        # --- Which outputs to log ---
        variables_to_log: Optional[Iterable] = None,  # names or Variable objects

        # --- InfluxDB target ---
        influx_url: str,
        influx_token: str,
        influx_org: str,
        influx_bucket: str,
        measurement: str = "carbon_capture_simulation",

        # --- Runtime ---
        poll_seconds: float = 1.0,

        # --- Time: hours with 0.01 h precision (36 s) ---
        time_precision_h: float = 0.01,

        # --- NEW: client-side batching con trols ---
        batch_points: int = 250,       # how many points to collect before flushing
        flush_interval_s: float = 1.0, # max seconds to wait before forcing a flush

        # --- NEW: series layout + parsed tags ---
        series_mode: str = "wide",     # "wide" (legacy, many fields per point) or "long" (one field per point)
        add_parsed_tags: bool = True   # only effective when series_mode="long"
    ):
        """
        Replay noise CSVs and write results to InfluxDB.

        REQUIRED CSV format (4 columns):
        header: t,C,F,O2
        rows  : time[h], feed_concentration, feed_flow, feed_O2_concentration

        Time axis:
        - Fixed epoch: 2000-01-01T00:00:00Z (UTC).
        - Units are hours; timestamps are quantized to 'time_precision_h' (default 0.01 h = 36 s).
        - Each file restarts t at 0 (no inter-file offset).

        Tags per series (always):
        - base_id (manual), split ('a' or 'b'), noise_type, noise_index

        NEW:
        - If series_mode="long": each variable is a separate point with field 'value'.
          When add_parsed_tags=True, we parse and attach: equipment / tray / component
          based on variable/friendly names (and any meta hints). In "wide" mode, tags
          are shared per point so per-variable tags are not attached.
        """
        # ---- Validate manual tags ----
        split_lc = str(split).lower().strip()
        if split_lc not in {"a", "b", "c", "d", "e", "f"}:
            raise ValueError("split must be 'a' or 'b'.")
        try:
            base_id_int = int(base_id)
        except Exception:
            raise ValueError("base_id must be an integer (e.g., 1..4).")

        # Clamp polling period to avoid busy-wait
        try:
            poll_seconds = max(0.01, float(poll_seconds))
        except Exception:
            poll_seconds = 1.0

        # ---- Resolve file list ----
        if noise_files:
            files = [os.path.abspath(p) for p in noise_files]
        else:
            if not noise_dir:
                raise ValueError("Provide either 'noise_files' or 'noise_dir'.")
            files = self._scan_noise_files(noise_dir)  # uses existing helper

        # ---- Prepare variables map ----
        all_vars = self.get_variables()
        vmap = {v.name: v for v in all_vars}

        def _normalize_vars(selection):
            if selection is None:
                return list(vmap.values())
            chosen, missing = [], []
            for item in selection:
                if isinstance(item, Variable):
                    chosen.append(item); continue
                name = str(item)
                (chosen.append(vmap[name]) if name in vmap else missing.append(name))
            if missing:
                raise KeyError(f"Unknown variable names: {missing}")
            return chosen

        chosen = _normalize_vars(variables_to_log)

        # Required mapped inputs present?
        for need in (flow_var_name, conc_var_name, conc_var_name_o2):
            if need not in vmap:
                raise KeyError(f"Mapped variable not found: '{need}'")

        # ---- InfluxDB session (gzip + write batching) ----
        client = InfluxDBClient(url=influx_url, token=influx_token, org=influx_org, enable_gzip=True)
        write_api = client.write_api(write_options=WriteOptions(
            batch_size=max(1000, int(batch_points*2)),           # background batch size
            flush_interval=int(max(0.2, flush_interval_s)*1000), # ms
            jitter_interval=250,                                  # ms
            retry_interval=5000,                                  # ms
            max_retries=6,
            max_retry_delay=30000,
            exponential_base=2
        ))

        # ---- Fixed epoch & quantization (hours -> seconds; 0.01 h = 36 s) ----
        epoch_utc = datetime(2000, 1, 1, tzinfo=timezone.utc)
        step_s = max(1, int(round(time_precision_h * 3600)))  # quantization step in seconds
        write_precision = WritePrecision.S                    # store timestamps at seconds precision

        allowed_noise_types = {"step", "sine", "ramp", "stair_dither", "amp_ramp_sine"}

        def _parse_noise_tags_from_filename(basename: str) -> Tuple[str, str]:
            """
            Expect: noise_<index>__<noise_type>.(csv|txt)
            Returns (noise_index, noise_type_lowercase).
            """
            m = re.match(r"noise_(\d+)__([A-Za-z_]+)\.(?:csv|txt)$", basename, re.IGNORECASE)
            if not m:
                raise ValueError(f"Invalid filename: {basename} (expected: noise_<index>__<type>.csv)")
            return m.group(1), m.group(2).lower()

        # ---- Simple client-side point buffer to minimize Python→SDK calls ----
        buffer_points: list[Point] = []
        _last_flush = time.monotonic()

        def _maybe_flush(force: bool = False):
            """Flush local buffer to the SDK (which will batch and send)."""
            nonlocal buffer_points, _last_flush
            if force or len(buffer_points) >= batch_points or (time.monotonic() - _last_flush) >= flush_interval_s:
                if buffer_points:
                    write_api.write(bucket=influx_bucket, org=influx_org, record=buffer_points)
                    buffer_points.clear()
                    _last_flush = time.monotonic()

        try:
            # ---- Iterate files ----
            for path in files:
                bn = os.path.basename(path)

                # Parse tags from filename
                noise_index, noise_type = _parse_noise_tags_from_filename(bn)
                if noise_type not in allowed_noise_types:
                    _LOG.warning("Unknown noise_type '%s' in %s; proceeding anyway.", noise_type, bn)
                _LOG.info("Parsed file tags | noise_type=%s | noise_index=%s", noise_type, noise_index)

                # Read CSV (t, C, F, REQUIRED O2 as 4th column)
                t, C, F, dO2 = self._read_noise_csv(path)
                if len(t) == 0:
                    _LOG.warning("%s: empty/invalid file; skipping.", bn)
                    continue
                if dO2 is None:
                    raise ValueError(f"{bn}: missing REQUIRED 4th column for O2 concentration.")

                # Restart sim and prime first values
                self.simulation.RunMode = "Dynamic"
                self.simulation.Restart(True)
                self.set_variable_value(conc_var_name, float(C[0]))
                self.set_variable_value(flow_var_name, float(F[0]))
                self.set_variable_value(conc_var_name_o2, float(dO2[0]))

                # Static tags for this run/file
                file_tags = {
                    "base_id": str(base_id_int),
                    "split": split_lc,
                    "noise_type": noise_type,
                    "noise_index": str(noise_index),
                }

                _LOG.info(
                    "Replaying %s | base_%d_%s | type=%s | index=%s | points=%d",
                    bn, base_id_int, split_lc, noise_type, noise_index, len(t),
                )

                n = len(t)
                for i in range(n - 1):
                    t_end_h = float(t[i + 1])  # hour

                    # 1) hold inputs for this interval
                    self.set_variable_value(conc_var_name, float(C[i]))
                    self.set_variable_value(flow_var_name, float(F[i]))
                    self.set_variable_value(conc_var_name_o2, float(dO2[i]))

                    # 2) advance simulation to the end of the interval
                    self.simulation.RunMode = "Dynamic"
                    self.simulation.EndTime = t_end_h
                    _LOG.info("End time has been changed to: %s", t_end_h)
                    self.simulation.Run(False)
                    while self.simulation.State == "Running":
                        time.sleep(poll_seconds)

                    # Quantized timestamp at 0.01 h (36 s) resolution
                    sim_sec = int(round((t_end_h * 3600) / step_s)) * step_s
                    ts = epoch_utc + timedelta(seconds=sim_sec)

                    # 3) collect outputs
                    if series_mode.lower() == "wide":
                        # legacy: one point with many fields (no per-variable tags possible)
                        fields = {}
                        for v in chosen:
                            try:
                                fields[v.name] = float(v.sim_obj.value)
                            except Exception:
                                pass
                        fields["FeedConc_set"] = float(C[i])
                        fields["FeedFlow_set"] = float(F[i])
                        fields["O2Conc_set"] = float(dO2[i])
                        fields["sim_t_h"] = round(t_end_h, 2)

                        point = Point(measurement).time(ts, write_precision)
                        for k, v in file_tags.items():
                            point = point.tag(str(k), str(v))
                        for k, v in fields.items():
                            if isinstance(v, (int, float)) and isfinite(v):
                                point = point.field(self.sanitize_column_name(k), float(v))
                        buffer_points.append(point)

                    else:
                        # NEW: "long" mode — one point per variable with parsed tags
                        for v in chosen:
                            try:
                                val = float(v.sim_obj.value)
                            except Exception:
                                continue
                            point = Point(measurement).time(ts, write_precision)

                            # base/file-level tags
                            for k, vv in file_tags.items():
                                point = point.tag(str(k), str(vv))

                            # per-variable identity
                            point = point.tag("var", self._sanitize_tag_value(v.name))

                            # parsed tags from variable name/object
                            if add_parsed_tags:
                                vt = self._extract_tags_from_var(v)
                                for k, vv in vt.items():
                                    point = point.tag(k, vv)

                            # fields
                            point = point.field("value", float(val))
                            point = point.field("sim_t_h", round(t_end_h, 2))
                            point = point.field("FeedConc_set", float(C[i]))
                            point = point.field("FeedFlow_set", float(F[i]))
                            point = point.field("O2Conc_set", float(dO2[i]))

                            buffer_points.append(point)

                    _maybe_flush(False)  # size/time-based flush

                # ensure flushing leftovers of this file
                _maybe_flush(True)

            _LOG.info("Noise replay finished successfully.")
        except KeyboardInterrupt:
            _LOG.warning("Interrupted by user; already-buffered points will be flushed if possible.")
            _maybe_flush(True)
        finally:
            # final safety flush + close
            _maybe_flush(True)
            client.close()
