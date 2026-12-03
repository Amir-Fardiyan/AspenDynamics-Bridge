"""Open and run Aspen Plus Dynamics models through the ACM COM interface."""

import csv
import logging
import os
import re
import subprocess
import time
import warnings
import winreg
from collections.abc import Callable, Iterable
from dataclasses import dataclass, field
from functools import cached_property
from pathlib import Path

import comtypes.client
from comtypes import CLSCTX_LOCAL_SERVER, automation

__all__ = ["Variable", "ScheduleVar", "scheduleVar", "SimulationVariables"]

_LOG = logging.getLogger(__name__)


def _registered_executable(progid: str) -> str | None:
    try:
        clsid = winreg.QueryValue(winreg.HKEY_CLASSES_ROOT, rf"{progid}\CLSID")
        command = winreg.QueryValue(winreg.HKEY_CLASSES_ROOT, rf"CLSID\{clsid}\LocalServer32")
    except OSError:
        return None
    # Aspen's registration can leave the path unquoted even when it contains spaces.
    match = re.match(r'\s*"?(.+?\.exe)(?:"|\s|$)', os.path.expandvars(command), re.IGNORECASE)
    if match is None:
        return None
    path = os.path.normpath(match.group(1))
    return path if os.path.isfile(path) else None


@dataclass
class Variable:
    """An Aspen variable and the name used for it in Python."""

    name: str
    sim_obj: object | None = None
    meta: dict[str, str] = field(default_factory=dict)


@dataclass
class ScheduleVar:
    """Change a variable by a percentage of its current value at a given model time."""

    var_name: str
    noise_import_time: float
    change_percentage_value: float


# Older notebooks import this name with a lowercase s.
scheduleVar = ScheduleVar


class SimulationVariables:
    """Open an Aspen model and expose its COM object as bridge.simulation."""

    def __init__(
        self,
        Simulation_PATH: str,
        *,
        aspen_exe_path: str | None = None,
        connect_timeout_s: float = 30.0,
    ) -> None:
        model_path = os.path.abspath(Simulation_PATH)
        if not os.path.isfile(model_path):
            raise FileNotFoundError(f"Aspen model file not found: {model_path}")

        for progid in ("ACM Application", "ACM Application 4000"):
            try:
                app = comtypes.client.CreateObject(progid, clsctx=CLSCTX_LOCAL_SERVER)
                break
            except Exception as exc:
                last_error = exc
        else:
            raise RuntimeError("Could not start the Aspen COM server.") from last_error

        try:
            app.Visible = False
        except Exception:
            pass

        # The COM server can start accepting calls before it is ready to open a file.
        time.sleep(1.0)
        try:
            self.invoke(app, "OpenDocument", model_path)
        except Exception:
            executable = aspen_exe_path or _registered_executable(progid)
            if executable is None:
                raise
            _LOG.warning("Retrying %s through %s", model_path, executable)
            subprocess.Popen([executable, model_path])
            time.sleep(2.0)
            self.invoke(app, "OpenDocument", model_path)

        # Keep Aspen alive while this bridge is using the model.
        self._application = app
        deadline = time.monotonic() + connect_timeout_s
        last_error = None
        while True:
            try:
                simulation = app.Simulation
                if simulation is not None:
                    self.simulation = simulation
                    _LOG.info("Opened Aspen model %s", model_path)
                    break
            except Exception as exc:
                last_error = exc
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                raise TimeoutError(f"Timed out waiting for Aspen to open {model_path}") from last_error
            time.sleep(min(0.2, remaining))

    def invoke(self, obj, name: str, *args):
        """Call an Aspen method with the COM method flag to avoid a property lookup."""
        dispatch = getattr(obj, "_comobj", obj)
        dispid, = dispatch.GetIDsOfNames(name)
        return dispatch.Invoke(dispid, *args, _invkind=automation.DISPATCH_METHOD)

    def states(
        self,
        block_name: str,
        pat1: str = "~",
        pat2: str = "~",
        prefix: str = "",
        include_hidden: bool = False,
        exact: bool = False,
        include_inputs: bool = True,
        include_outputs: bool = False,
    ) -> list[Variable]:
        """Find the variables in a block that match Aspen's search filters."""
        block = self.simulation.Flowsheet.blocks.item(block_name)
        matches = self.invoke(
            block, "FindMatchingVariables", pat1, pat2, prefix,
            include_hidden, exact, include_inputs, include_outputs,
        )
        if matches is None:
            return []
        try:
            count = int(matches.Count)
        except Exception:
            # Aspen can return a single variable directly.
            name = getattr(matches, "Name", None) or "Var"
            return [Variable(f"{block_name}.{name}", matches, {"equipment": block_name})]

        variables = []
        for index in range(1, count + 1):
            try:
                obj = self.invoke(matches, "Item", index)
            except Exception:
                obj = matches.Item(index)
            name = getattr(obj, "Name", None) or f"Var{index}"
            variables.append(Variable(f"{block_name}.{name}", obj, {"equipment": block_name}))
        return variables

    def flooding_factor(self, column_name: str) -> list[Variable]:
        """Find the flooding factor on each stage of a column."""

        def as_interface(obj):
            try:
                return comtypes.client.GetBestInterface(obj)
            except Exception:
                return obj

        blocks = self.simulation.Flowsheet.blocks
        column = as_interface(self.invoke(blocks, "Item", column_name))
        stage_count = int(as_interface(self.invoke(column, "Resolve", "nstage")).value)
        variables = []
        for number in range(1, stage_count + 1):
            stage = self.invoke(column, "Resolve", f"stage({number})")
            obj = self.invoke(stage, "Resolve", "Flood_fac")
            variable = as_interface(obj)
            name = (
                getattr(variable, "Name", None) or getattr(variable, "name", None)
                or f"stage{number}.Flood_fac"
            )
            variables.append(Variable(name, obj, {"equipment": column_name, "tray": str(number)}))
        return variables

    @cached_property
    def variables(self) -> list[Variable]:
        """Look up the carbon-capture flowsheet's variables on first use."""
        blocks = self.simulation.Flowsheet.blocks
        block_tags = (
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
        )
        variables = []
        for name, block, tag in block_tags:
            obj = blocks.item(block).resolve(tag)
            variables.append(Variable(name, obj, {"equipment": block}))

        feed = self.simulation.Flowsheet.Streams.item("FLUEGAS")
        for component in ("CO2", "O2"):
            obj = feed.resolve(f'ZR("{component}")')
            meta = {"equipment": "STREAM:FLUEGAS", "component": component}
            variables.append(Variable(f"{component}_CONC_FEED", obj, meta))
        return variables

    @cached_property
    def var_dict(self) -> dict[str, Variable]:
        return {variable.name: variable for variable in self.variables}

    def get_variables(self) -> list[Variable]:
        return self.variables

    def set_variable_value(self, name: str, new_value: float) -> None:
        """Set a flowsheet variable by its Python name."""
        variable = self.var_dict.get(name)
        if variable is None or variable.sim_obj is None:
            raise ValueError(f"Variable '{name}' not found")
        variable.sim_obj.value = new_value

    def run_until(self, end_time: float, *, poll_seconds: float = 1.0) -> None:
        """Advance the current simulation to an absolute model time and wait for Aspen."""
        try:
            poll_seconds = max(0.01, float(poll_seconds))
        except (TypeError, ValueError):
            poll_seconds = 1.0
        self.simulation.RunMode = "Dynamic"
        self.simulation.EndTime = end_time
        self.simulation.Run(False)
        while self.simulation.State == "Running":
            time.sleep(poll_seconds)

    def run_schedule(
        self,
        schedule: Iterable[ScheduleVar],
        end_time: float = 10.0,
        step: float = 0.2,
        *,
        on_step: Callable[[float], None] | None = None,
    ) -> None:
        """Take fixed steps until the model reaches or passes end_time.

        Each change takes effect at the end of the first step that reaches its scheduled time.
        """
        if step <= 0:
            raise ValueError("step must be positive")
        schedule = tuple(schedule)
        applied = set()
        self.simulation.RunMode = "Dynamic"
        self.simulation.Restart(True)
        current_time = float(self.simulation.Time)
        while current_time < end_time:
            target = round(current_time + step, 3)
            if target <= current_time:
                raise ValueError("step is too small to advance the model at this time precision")
            self.run_until(target)
            next_time = float(self.simulation.Time)
            if next_time <= current_time:
                raise RuntimeError(f"Aspen stopped without advancing past {current_time}")
            current_time = next_time
            for change in schedule:
                key = (change.var_name, change.noise_import_time)
                if key in applied or round(current_time, 6) < round(change.noise_import_time, 6):
                    continue
                variable = self.var_dict.get(change.var_name)
                if variable is not None:
                    new_value = variable.sim_obj.value * (1 + change.change_percentage_value / 100)
                    self.set_variable_value(change.var_name, new_value)
                applied.add(key)
            if on_step is not None:
                on_step(current_time)

    def run_export_to_excel(
        self,
        variables: list[Variable],
        schedule: Iterable[ScheduleVar],
        file_name: str,
        end_time: float = 10.0,
        step: float = 0.2,
    ) -> None:
        """Run a schedule and write one row per model step to file_name.xlsx."""
        from openpyxl import Workbook

        path = Path(f"{file_name}.xlsx")
        path.parent.mkdir(parents=True, exist_ok=True)
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Simulation Data"
        sheet.append(["Simulation time", *(var.name for var in variables)])
        sheet.append([None, *(getattr(var.sim_obj, "units", "") for var in variables)])
        sheet.append([None, *(getattr(var.sim_obj, "spec", "") for var in variables)])

        def save_step(model_time):
            sheet.append([model_time, *(float(var.sim_obj.value) for var in variables)])
            # Long runs can be interrupted. Keep the last completed step on disk.
            workbook.save(path)

        try:
            self.run_schedule(schedule, end_time, step, on_step=save_step)
            if sheet.max_row == 3:
                workbook.save(path)
        finally:
            workbook.close()

    @staticmethod
    def _read_noise_csv(path: Path) -> list[tuple[float, float, float, float]]:
        samples = []
        with path.open(newline="", encoding="utf-8-sig") as source:
            rows = csv.reader(line.partition("#")[0] for line in source)
            for row in rows:
                if not row or (len(row) == 1 and not row[0].strip()):
                    continue
                if not samples and row[0].strip().lower().startswith("t"):
                    header = ",".join(row).lower()
                    if "c" in header and "f" in header:
                        continue
                try:
                    t, co2, flow, oxygen = (float(value) for value in row[:4])
                except ValueError as exc:
                    raise ValueError(
                        f"{path}, line {rows.line_num}: expected numeric t, C, F and O2 values"
                    ) from exc
                # A duplicate or earlier timestamp cannot start a new interval.
                if not samples or t > samples[-1][0]:
                    samples.append((t, co2, flow, oxygen))
        return samples

    def replay_noise_files(
        self,
        *,
        noise_dir: str | None = None,
        noise_files: Iterable[str] | None = None,
        flow_var_name: str = "Feed_Flow_SPs",
        conc_var_name: str = "CO2_CONC_FEED",
        conc_var_name_o2: str = "O2_CONC_FEED",
        variables_to_log: Iterable[str | Variable] | None = None,
        poll_seconds: float = 1.0,
        on_sample: Callable[[str, float, dict[str, float]], None] | None = None,
    ) -> None:
        """Restart Aspen for each feed CSV and hold each row's inputs until the next timestamp.

        The columns are time in hours, CO2 concentration, feed flow, and O2 concentration.
        To collect readings, pass on_sample(path, time_h, values). The values include
        the selected variables and the three feed settings used for that interval.
        """
        if noise_files:
            paths = [Path(name).absolute() for name in noise_files]
        elif noise_dir:
            paths = sorted(
                path for path in Path(noise_dir).rglob("*.csv")
                if path.is_file() and re.fullmatch(r"noise_\d+__.+\.csv", path.name)
            )
        else:
            raise ValueError("Provide noise_files or noise_dir")
        if not paths:
            raise FileNotFoundError("No matching noise CSV files found")

        inputs = (conc_var_name, flow_var_name, conc_var_name_o2)
        for name in inputs:
            if name not in self.var_dict:
                raise KeyError(f"Mapped variable not found: '{name}'")
        if variables_to_log is None:
            measured = self.get_variables()
        else:
            measured = [
                var if isinstance(var, Variable) else self.var_dict[var] for var in variables_to_log
            ]

        def apply_feed(sample):
            for name, value in zip(inputs, sample[1:]):
                self.set_variable_value(name, value)

        for path in paths:
            samples = self._read_noise_csv(path)
            if not samples:
                _LOG.warning("Skipping empty noise file %s", path)
                continue
            self.simulation.RunMode = "Dynamic"
            self.simulation.Restart(True)
            apply_feed(samples[0])
            for index in range(1, len(samples)):
                time_h = samples[index][0]
                self.run_until(time_h, poll_seconds=poll_seconds)
                if on_sample is not None:
                    values = {}
                    for var in measured:
                        try:
                            values[var.name] = float(var.sim_obj.value)
                        except Exception:
                            continue
                    _, co2, flow, oxygen = samples[index - 1]
                    values.update(FeedConc_set=co2, FeedFlow_set=flow, O2Conc_set=oxygen)
                    on_sample(str(path), time_h, values)
                if index + 1 < len(samples):
                    apply_feed(samples[index])

    def run_export_to_influxdb(self, **options):
        """Run CSV replay for notebooks that still call the old export method."""
        warnings.warn(
            "Database export was removed. Use replay_noise_files() to run the same inputs in Aspen.",
            FutureWarning,
            stacklevel=2,
        )
        for key in (
            "base_id", "split", "influx_url", "influx_token", "influx_org", "influx_bucket",
            "measurement", "time_precision_h", "batch_points", "flush_interval_s", "series_mode",
            "add_parsed_tags",
        ):
            options.pop(key, None)
        return self.replay_noise_files(**options)
