"""What UI Automation gives for the trees of a Qt 6 application."""
import os
import subprocess
import sys
import time
import traceback

import psutil
import win32api
import win32gui
import win32process
import pywinauto
from pywinauto.windows.uia_defines import IUIA
from pywinauto.windows.uia_element_info import UIAElementInfo

here = os.path.dirname(os.path.abspath(__file__))
desktop = pywinauto.Desktop(backend="uia", allow_magic_lookup=False)
iuia = IUIA()
UIA = iuia.UIA_dll


def start(rows, *options, **environment):
	env = dict(os.environ, QT_ACCESSIBILITY="1", **environment)
	process = subprocess.Popen(
		[sys.executable, os.path.join(here, "qt_app.py"), str(rows)] + list(options), stdout=subprocess.PIPE, env=env, text=True)
	print("application:", process.stdout.readline().strip())
	time.sleep(2)
	return process


def rect(r):
	return (r.left, r.top, r.right, r.bottom)


def describe(info, label=""):
	print("   %-28s type=%-12r name=%-22r class=%-22r framework=%r auto_id=%r handle=%r rect=%s" % (
		label, info.control_type, info.name, info.class_name, info.framework_id, info.auto_id, info.handle, rect(info.rectangle)))


PATTERNS = ["Invoke", "Selection", "Value", "RangeValue", "Scroll", "ExpandCollapse", "Grid", "GridItem", "SelectionItem",
            "Table", "TableItem", "Toggle", "ScrollItem", "LegacyIAccessible", "VirtualizedItem"]


def patterns(info):
	found = []
	for name in PATTERNS:
		pattern_id = getattr(UIA, "UIA_%sPatternId" % name)
		try:
			if info.element.GetCurrentPattern(pattern_id):
				found.append(name)
		except Exception as e:
			found.append("%s:%s" % (name, type(e).__name__))
	return found


def pattern(info, name):
	pattern_id = getattr(UIA, "UIA_%sPatternId" % name)
	return info.element.GetCurrentPattern(pattern_id).QueryInterface(getattr(UIA, "IUIAutomation%sPattern" % name))


def cells(tree):
	"""All the children of the tree read in one call."""
	request = iuia.iuia.CreateCacheRequest()
	for name in ("Name", "BoundingRectangle", "ControlType", "IsOffscreen"):
		request.AddProperty(getattr(UIA, "UIA_%sPropertyId" % name))
	t0 = time.perf_counter()
	array = tree.element.FindAllBuildCache(UIA.TreeScope_Children, iuia.true_condition, request)
	result = []
	for i in range(array.Length):
		e = array.GetElement(i)
		r = e.CachedBoundingRectangle
		result.append((iuia.known_control_type_ids.get(e.CachedControlType, e.CachedControlType), e.CachedName,
		               (r.left, r.top, r.right, r.bottom), e.CachedIsOffscreen))
	return result, time.perf_counter() - t0


def point(x, y, label):
	print("  point", (x, y), label)
	try:
		w = desktop.from_point(x, y)
		describe(w.element_info, "element")
		parent = w.element_info.parent
		describe(parent, "parent")
		print("      patterns:", patterns(w.element_info))
		return w.element_info
	except Exception:
		traceback.print_exc(limit=1)


def find(window, control_type, auto_id_end):
	for info in window.element_info.descendants(control_type=control_type):
		if (info.auto_id or "").endswith(auto_id_end):
			return info


def probe(rows, *options, **environment):
	print("=" * 100)
	print("rows", rows, "options", options, environment)
	process = start(rows, *options, **environment)
	try:
		modules = [m.path for m in psutil.Process(process.pid).memory_maps() if "qt6core" in m.path.lower()]
		print("modules:", modules)
		for path in modules[:1]:
			v = win32api.GetFileVersionInfo(path, "\\")
			print("version: %d.%d.%d" % (v["FileVersionMS"] >> 16, v["FileVersionMS"] & 0xFFFF, v["FileVersionLS"] >> 16))
		window = desktop.window(name="Qt tree test").find()
		describe(window.element_info, "window")
		trees = window.element_info.descendants(control_type="Tree")
		for t in trees:
			describe(t, "tree")
			chain, p = [], t.parent
			while p is not None and p.control_type not in (None, "Window"):
				chain.append("%s||%s" % (p.name, p.control_type))
				p = p.parent
			print("      ancestors:", chain)
			print("      patterns:", patterns(t))
			try:
				g = pattern(t, "Grid")
				print("      grid: rows", g.CurrentRowCount, "columns", g.CurrentColumnCount)
			except Exception as e:
				print("      grid:", repr(e))
			c, duration = cells(t)
			print("      children: %d in %.1f ms" % (len(c), duration * 1000))
			for cell in c[:16]:
				print("        ", cell)
			if len(c) > 16:
				print("         ...", c[-1])
		if rows > 200:
			return
		view, option_tree = trees[0], trees[1]
		if "Option" in str(cells(view)[0]):
			view, option_tree = option_tree, view
		c = [cell for cell in cells(view)[0] if cell[0] == "TreeItem"]
		by_name = {}
		for cell in c:
			by_name.setdefault(cell[1], cell[2])
		for name in ("Project", "Weather", "Scene"):
			l, t_, r, b = by_name[name]
			info = point((l + r) // 2, (t_ + b) // 2, "center of " + name)
			try:
				g = pattern(info, "GridItem")
				print("      grid item: row", g.CurrentRow, "column", g.CurrentColumn)
				describe(UIAElementInfo(g.CurrentContainingGrid), "containing grid")
			except Exception as e:
				print("      grid item:", repr(e))
		l, t_, r, b = by_name["Scene"]
		point(l - 10, (t_ + b) // 2, "arrow of Scene")
		point(l + 3, (t_ + b) // 2, "left of the text of Scene")
		point(r - 3, (t_ + b) // 2, "right end of the row of Scene")
		v = view.rectangle
		point((v.left + v.right) // 2, v.bottom - 5, "bottom of the tree")
		c2 = [cell for cell in cells(option_tree)[0]]
		print("  option tree cells:", c2)
		for kind, name, (l, t_, r, b), _ in c2:
			if name in ("Alpha", "1", "Option", "Child of Alpha"):
				info = point((l + r) // 2, (t_ + b) // 2, "center of %r" % name)
				try:
					g = pattern(info, "GridItem")
					print("      grid item: row", g.CurrentRow, "column", g.CurrentColumn)
				except Exception as e:
					print("      grid item:", repr(e))
			if name == "Alpha":
				info = point(l + 8, (t_ + b) // 2, "check box of Alpha")
				try:
					print("      toggle state:", pattern(info, "Toggle").CurrentToggleState)
				except Exception as e:
					print("      toggle:", repr(e))
		# Cells by row and column
		g = pattern(view, "Grid")
		t0 = time.perf_counter()
		print("  cells by row:", [UIAElementInfo(g.GetItem(r, 0)).name for r in range(g.CurrentRowCount)],
		      "%.1f ms" % ((time.perf_counter() - t0) * 1000))
		# Expand with UIA
		scene = None
		for info in view.children():
			if info.name == "Scene":
				scene = info
		try:
			e = pattern(scene, "ExpandCollapse")
			print("  state of Scene:", e.CurrentExpandCollapseState)
			e.Expand()
			time.sleep(0.5)
			print("  after Expand:", e.CurrentExpandCollapseState, [cell[1] for cell in cells(view)[0]][:20])
		except Exception as e:
			print("  ExpandCollapse:", repr(e))
	except Exception:
		traceback.print_exc()
	finally:
		process.kill()
		process.wait()


probe(50)
probe(50, "expand")
probe(1000, "expand")
probe(50, "expand", QT_SCALE_FACTOR="1.5")
