"""Prints the log of the tests that failed: python drag_report.py log_file"""
import sys

sys.stdout.reconfigure(encoding="utf-8")
tests, current = [], []
for line in open(sys.argv[1], encoding="utf-8"):
    if " TEST " in line:
        current = []
        tests.append(current)
    current.append(line.rstrip())
drags = [test for test in tests if "drag_and_drop" in test[0]]
failed = [(i, test) for i, test in enumerate(tests) if any(" RESULT " in line and line.endswith("FAILED") for line in test)]
print("DRAG AND DROP TESTS: %d, FAILED TESTS: %d" % (len(drags), len(failed)))
for i, test in failed:
    t0 = float(test[0].split()[0])
    print("======== failed test, after: %s" % (tests[i - 1][-1] if i else None))
    for line in test:
        t, text = line.split(" ", 1)
        print("  %7.3f %s" % (float(t) - t0, text))
# the delays of the tests that passed
for test in drags:
    press = next((float(line.split()[0]) for line in test if "PLAYER PRESS" in line), None)
    release = next((float(line.split()[0]) for line in test if "PLAYER RELEASE" in line), None)
    enter = next((float(line.split()[0]) for line in test if " dragEnter " in line), None)
    if press and release and enter:
        margin = release - enter
        if margin < 0.4:
            print("small margin: dragEnter %.3f, release %.3f" % (enter - press, release - press))
