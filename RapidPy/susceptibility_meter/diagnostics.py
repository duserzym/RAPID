"""Raw, single-port serial diagnostics for the MS2 commissioning panel."""
from collections.abc import Callable, Iterator
from contextlib import contextmanager
from threading import Event
from time import monotonic

from serial import Serial

from rapid_main.susceptibility_transport import SusceptibilityTransportConfig
from rapidpy_common.bartington import ms2_command, prepare_ms2_serial, write_ms2_bytes
from .port_probe import diagnostic_connection


LOOPBACK_PAYLOAD = b"RAPID MS2 loopback\r\n"
MODEM_INPUTS = ("CTS", "DSR", "DCD", "RI")
ModemState = tuple[bool, bool, bool, bool]
POLL_INTERVAL_S = 0.02


class MeterDiagnostics:
    def __init__(self, config: SusceptibilityTransportConfig, *, dtr: bool, rts: bool,
                 raw_trace: Callable[[str, bytes], None], stop: Event | None = None) -> None:
        config.validate()
        self.config = config
        self.dtr = dtr
        self.rts = rts
        self._trace = raw_trace
        self._stop = stop if stop is not None else Event()

    @contextmanager
    def _connection(self) -> Iterator[Serial]:
        config = self.config
        transport = prepare_ms2_serial(
            config.port, dtr=self.dtr, rts=self.rts,
            baudrate=config.baud, bytesize=config.bytesize, parity=config.parity.upper(),
            stopbits=config.stopbits, timeout=0, write_timeout=config.read_timeout_s,
            xonxoff=False, rtscts=False, dsrdtr=False,
        )
        with diagnostic_connection(transport) as connected:
            yield connected

    def _receive(self, transport: Serial) -> bytes:
        data = transport.read(min(transport.in_waiting, 256))
        if data:
            self._trace("RX", data)
        return data

    def listen(self, stop: Event, show_modem: Callable[[ModemState], None]) -> None:
        """Read bytes and report modem state changes until the operator stops."""
        if stop.is_set():
            return
        with self._connection() as transport:
            previous = None
            while not stop.is_set():
                states = (transport.cts, transport.dsr, transport.cd, transport.ri)
                if states != previous:
                    show_modem(states)
                    previous = states
                if not self._receive(transport):
                    stop.wait(POLL_INTERVAL_S)

    def loopback(self) -> bool:
        """Send the fixed payload once after the caller confirms the pin short."""
        return self._exchange(LOOPBACK_PAYLOAD, timeout_s=1.0) == LOOPBACK_PAYLOAD

    def probe(self, command: str, terminator: bytes, *, timeout_s: float) -> bytes:
        """Send exactly one M or Z and capture the raw reply window."""
        return self._exchange(ms2_command(command, terminator), timeout_s=timeout_s)

    def _exchange(self, payload: bytes, *, timeout_s: float) -> bytes:
        response = bytearray()
        if self._stop.is_set():
            return b""
        with self._connection() as transport:
            if self._stop.is_set():
                return b""
            write_ms2_bytes(transport, payload, self._trace)
            deadline = monotonic() + timeout_s
            while not self._stop.is_set() and monotonic() < deadline:
                data = self._receive(transport)
                if data:
                    response.extend(data)
                else:
                    self._stop.wait(POLL_INTERVAL_S)
        return bytes(response)
