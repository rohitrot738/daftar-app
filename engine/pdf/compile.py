"""Runs Common/js/make.py of ONLYOFFICE core, which compiles one file after the other, with as many at a time as there are processors.
usage, in core/Common/js: python <this file> <a project for make.py, like drawingfile.json>"""
import os
import runpy
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor

sys.path.insert(0, '../../../build_tools/scripts')
sys.path.insert(0, '.')
import base  # noqa: E402


def run_as_bat(lines, is_no_errors=False):
    [_, start, *work] = lines  # the first one is #!/bin/bash, the second one makes the compiler known

    def run(line):
        subprocess.run(['bash', '-c', f'{start} > /dev/null 2>&1; {line}'], check=True)

    files = [line for line in work if ' -c ' in line]
    run(files[0])  # makes what all others share
    with ThreadPoolExecutor(os.cpu_count()) as pool:
        list(pool.map(run, files[1:]))
    for line in work:
        if line not in files:
            run(line)


base.run_as_bat = run_as_bat
sys.argv = ['make.py', *sys.argv[1:]]
runpy.run_path('make.py', run_name='__main__')
