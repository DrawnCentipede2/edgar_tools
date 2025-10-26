import functools
import time
import logging

VERBOSE_LOGGING = True

def log_calls(level=logging.INFO, message='', verbose_kw='verbose', include_args=False, include_result=False, timeit=True, log_override: logging.Logger | None = None):
    """
    - level: logging level for messages (INFO/DEBUG/etc).
    - message: message to log on entry.
    - verbose_kw: name of the kwarg on the wrapped function that controls verbosity.
    - include_args: log args/kwargs on entry.
    - include_result: log function result on exit (be careful with large data).
    - timeit: measure and log execution time.
    - logger: optional logger to use; defaults to module logger of wrapped fn.
    """
    def decorator(func):
        _log = log_override or logging.getLogger(func.__module__)

        @functools.wraps(func)
        def wrapper(*args, **kwargs):
            is_verbose = bool(kwargs.get(verbose_kw, VERBOSE_LOGGING)) if verbose_kw else VERBOSE_LOGGING
            start = time.perf_counter() if timeit else None

            if is_verbose:
                if message:
                    # Log the static/custom message without attempting formatting with function args
                    _log.log(level, message)
                else:
                    if include_args:
                        _log.log(level, "%s() called | args=%s | kwargs=%s", func.__name__, args, {k: v for k, v in kwargs.items() if k != verbose_kw})
                    else:
                        _log.log(level, "%s() called", func.__name__)

            try:
                result = func(*args, **kwargs)
            except Exception as e:
                _log.exception("%s() raised %s: %s", func.__name__, type(e).__name__, str(e))
                raise

            # Exit
            if is_verbose:
                if timeit and start is not None:
                    _log.log(level, "%s() completed in %.3fs", func.__name__, time.perf_counter() - start)
                if include_result:
                    _log.log(level, "%s() result=%r", func.__name__, result)

            return result

        return wrapper

    return decorator