"""Fetches the presentations that python-pptx and Apache POI test themselves with: made by many programs, whole and broken.
They are other people's files, so they are not kept in this repository. usage: python3 -I real-files.py <new folder>"""
import hashlib
import io
import os
import sys
import tarfile
import urllib.request

SOURCES = {
    'python-pptx': ('https://files.pythonhosted.org/packages/52/a9/0c0db8d37b2b8a645666f7fd8accea4c6224e013c42b1d5c17c93590cd06/python_pptx-1.0.2.tar.gz',
                    '479a8af0eaf0f0d76b6f00b0887732874ad2e3188230315290cd1f9dd9cc7095'),
    'poi': ('https://archive.apache.org/dist/poi/release/src/poi-src-5.2.5-20231118.tgz',
            '7e85dc8b90260db05033f51c617e4e25e55ef5d6adc6c02bc7126951b71148c6'),
}

folder = sys.argv[1]
os.makedirs(folder)
seen = set()
for source, (address, expected) in SOURCES.items():
    with urllib.request.urlopen(address) as answer:
        archive = answer.read()
    if hashlib.sha256(archive).hexdigest() != expected:
        sys.exit(f'{address} is not what it was.')
    with tarfile.open(fileobj=io.BytesIO(archive)) as files:
        for member in files:
            if not (member.isfile() and member.name.endswith('.pptx')):
                continue
            content = files.extractfile(member).read()
            if content and content not in seen:
                seen.add(content)
                name = ''.join(c if c.isalnum() or c in '-_.' else '_' for c in os.path.basename(member.name))
                with open(os.path.join(folder, f'{source}-{len(seen):03}-{name}'), 'xb') as file:
                    file.write(content)
print(len(seen), 'presentations')
