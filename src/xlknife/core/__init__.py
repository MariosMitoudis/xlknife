"""Pure data-processing logic. Nothing in this package imports Qt.

Every tool is one module with one entry function. The entry function:

* takes input paths, an output path, a frozen ``...Options`` dataclass and an
  optional ``progress(percent, message)`` callback
* raises :class:`~xlknife.core.io.XlknifeError` with a plain-language message
  for anything the user can fix
* returns a result object with ``summary_lines() -> list[str]`` and
  ``outputs: list[Path]``, which is all the UI needs to show the outcome

That keeps every tool testable headless and usable from a script or notebook.
"""
