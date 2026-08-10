"""Keep tkinter discoverable in the bundled portable Python runtime."""


def pre_find_module_path(hook_api):
    # PyInstaller's automatic Tcl probe does not recognize the bundled Codex
    # Python layout. The spec explicitly packages the verified Tcl/Tk runtime.
    return None
