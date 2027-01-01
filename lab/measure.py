# encoding: utf-8
"""
Measures item= on the test application.

"""

import time
from pywinauto_recorder import qt_trees
from pywinauto_recorder.items import recorded_item_path
from pywinauto_recorder.player import *

PLACE = "RegEx: Qt test app.*||Window->Explorer"
PARENT = r"*\Scene\Car"
ITEM = PARENT + r"\Part list\Wheel"


def measure(label, action):
	start = time.time()
	result = action()
	print("%-30s %6.2f s" % (label, time.time() - start), flush=True)
	return result


with UIPath(PLACE):
	tree = measure("Search of the tree", lambda: find("||Tree"))
	rows = measure("Lecture des lignes", lambda: qt_trees._DisplayedTree(tree.element_info).rows())
	last_item = recorded_item_path(rows, len(rows.rows))
	print("   %d lignes affichées, la dernière est %s" % (len(rows.rows), last_item), flush=True)
	measure("Item affiché", lambda: move("||Tree", item=ITEM, duration=0))
	measure("Replier Car (charge la DLL)", lambda: find("||Tree", item=PARENT).collapse())
	measure("Item replié", lambda: move("||Tree", item=ITEM, duration=0))
	measure("Dernière ligne", lambda: move("||Tree", item=last_item, duration=0))
