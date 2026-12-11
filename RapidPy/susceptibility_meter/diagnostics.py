"""Raw, single-port serial diagnostics for the MS2 commissioning panel."""
from collections.abc import Callable, Iterator
from contextlib import closing, contextmanager
from threading import Event
from time import monotonic, sleep

from serial import Serial

from rapid_main.susceptibility_transport import (
    SusceptibilityTransportConfig, SusceptibilityTransportError, prepare_susceptibility_serial,
)


LOOPBACK_PAYLOAD = b"RAPID MS2 loopback\r\n"
MODEM_INPUTS = ("CTS", "DSR", "DCD", "RI")
ModemState = tuple[bool, bool, bool, bool]
POLL_INTERVAL_S = 0.02


class MeterDiagnostics:
    def __init__(self, config: SusceptibilityTransportConfig, *, dtr: bool, rts: bool,
                 raw_trace: Callable[[str, bytes], None]) -> None:
        config.validate()
        self.config = config
        self.dtr = dtr
        self.rts = rts
        self._trace = raw_trace

    @contextmanager
    def _connection(self) -> Iterator[Serial]:
        config = self.config
        transport = prepare_susceptibility_serial(
            config.port, dtr=self.dtr, rts=self.rts,
            baudrate=config.baud, bytesize=config.bytesize, parity=config.parity.upper(),
            stopbits=config.stopbits, timeout=0, write_timeout=config.read_timeout_s,
            xonxoff=False, rtscts=False, dsrdtr=False,
        )
        with closing(transport):
            transport.open()
            yield transport

    def _receive(self, transport: Serial) -> bytes:
        data = transport.read(min(transport.in_waiting, 256))
        if data:
            self._trace("RX", data)
        return data

    def listen(self, stop: Event, show_modem: Callable[[ModemState], None]) -> None:
        """Read bytes and report modem state changes until the operator stops."""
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
        if command not in {"M", "Z"} or terminator not in (b"\r", b"\r\n"):
            raise ValueError("Choose M or Z with a CR or CRLF terminator.")
        return self._exchange(command.encode("ascii") + terminator, timeout_s=timeout_s)

    def _exchange(self, payload: bytes, *, timeout_s: float) -> bytes:
        response = bytearray()
        with self._connection() as transport:
            written = transport.write(payload)
            if written:
                self._trace("TX", payload[:written])
            if written != len(payload):
                raise SusceptibilityTransportError(f"Short diagnostic write ({written}/{len(payload)} bytes).")
            deadline = monotonic() + timeout_s
            while monotonic() < deadline:
                data = self._receive(transport)
                if data:
                    response.extend(data)
                else:
                    sleep(POLL_INTERVAL_S)
        return bytes(response)
