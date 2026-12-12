"""Interactive confirmation for a single native NRM queue admission."""
from PySide6 import QtCore, QtWidgets


def operator_present(window):
    app = QtWidgets.QApplication.instance()
    return (isinstance(app, QtWidgets.QApplication) and app.thread() == QtCore.QThread.currentThread()
            and isinstance(window, QtWidgets.QWidget) and window.isVisible()
            and QtWidgets.QApplication.platformName() not in ('offscreen', 'minimal'))


def confirm_pulse_off(window):
    if not operator_present(window):
        return False
    buttons = QtWidgets.QMessageBox.StandardButton
    answer = QtWidgets.QMessageBox.question(window, 'Confirm pulse IRM supply isolation',
        'NRM-only, pulse IRM disabled. No native pulse cutoff is available.\n\n'
        'Do you confirm that the pulse IRM supply is off / disconnected?',
        buttons.Yes | buttons.No, buttons.No)
    return (answer == buttons.Yes and operator_present(window)
            and window._queue_preparation_cancel_reason is None and not window._shutdown_cleanup_requested)
