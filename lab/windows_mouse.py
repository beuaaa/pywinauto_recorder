"""Moves of the mouse that the hooks of Windows see, unlike the ones of SetCursorPos."""
import win32api
import win32con


def move_to(position):
    x, y = position
    width, height = win32api.GetSystemMetrics(0), win32api.GetSystemMetrics(1)
    win32api.mouse_event(
        win32con.MOUSEEVENTF_MOVE | win32con.MOUSEEVENTF_ABSOLUTE,
        int((x + 0.5) * 65536 / width), int((y + 0.5) * 65536 / height), 0, 0)


def description(recorder):
    """What the recorder knows of the mouse."""
    import mouse
    moves = [event for event in recorder.event_list if isinstance(event, mouse.MoveEvent)]
    return "%d mouse moves recorded, the last one at %s, the cursor at %s" % (
        len(moves), (moves[-1].x, moves[-1].y) if moves else None, win32api.GetCursorPos())
