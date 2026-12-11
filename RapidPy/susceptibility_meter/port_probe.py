"""MS2 bench probes with cancellation and a retryable serial close."""

from contextlib import contextmanager
import re
from time import monotonic

from rapidpy_common.bartington import (
    MS2_COMMAND_END, MS2_FRAMINGS, MS2_REPLY_TIMEOUT_S, MS2ProbeResult,
    ms2_command, prepare_ms2_serial, write_ms2_bytes,
)


class DiagnosticReleaseError(RuntimeError):
    def __init__(self, transport):
        super().__init__(f"Could not close the diagnostic port {transport.port}.")
        self.transport = transport

    def retry(self):
        self.transport.close()
        if self.transport.is_open:
            raise RuntimeError("The diagnostic port is still open.")


@contextmanager
def diagnostic_connection(transport):
    try:
        transport.open()
        yield transport
    finally:
        release = DiagnosticReleaseError(transport)
        try:
            release.retry()
        except Exception as exc:
            raise release from exc


def probe_ms2(port, *, preferred="", raw_trace=None, stop_requested=lambda: False):
    """Send the shared MS2 measure command in each configured framing."""
    if stop_requested():
        return None
    framings = sorted(MS2_FRAMINGS, key=lambda framing: framing != preferred)
    baud, parity, bits, stops = framings[0].split(",")
    transport = prepare_ms2_serial(
        port, dtr=True, rts=False, baudrate=int(baud), bytesize=int(bits), parity=parity,
        stopbits=int(stops), timeout=0.1, write_timeout=1,
    )
    with diagnostic_connection(transport) as line:
        for framing in framings:
            if stop_requested():
                break
            baud, _, bits, _ = framing.split(",")
            line.baudrate = int(baud)
            line.bytesize = int(bits)
            line.reset_input_buffer()
            write_ms2_bytes(line, ms2_command("M"), raw_trace)
            deadline = monotonic() + MS2_REPLY_TIMEOUT_S
            reply = bytearray()
            while monotonic() < deadline and len(reply) < 64 and not stop_requested():
                byte = line.read(1)
                reply.extend(byte)
                if byte == MS2_COMMAND_END:
                    break
            if reply and raw_trace:
                raw_trace("RX", bytes(reply))
            if re.fullmatch(rb"[+-][0-9]{4}\r", reply):
                return MS2ProbeResult(framing, bytes(reply))
    return None
