"""Enter native backend ownership on the worker that performs all stage I/O."""
from contextlib import nullcontext
from inspect import getattr_static

QUEUE_COOLER_OFF_MESSAGE = 'The queue cooler is OFF for the rest of this run. Later AF steps require a new run.'


def worker_claim(backend):
    # Only use a declared capability, never one invented by dynamic proxies.
    declared = getattr_static(backend, 'queue_worker_claim', None)
    claim = getattr(backend, 'queue_worker_claim', None) if declared is not None else None
    return claim() if callable(claim) else nullcontext()


def stop_queue_cooling(backend):
    if getattr_static(backend, 'stop_queue_cooling', None) is not None:
        return backend.stop_queue_cooling()
