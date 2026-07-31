import sys
with open('detalhe.py', 'r') as f:
    content = f.read()

content = content.replace('    parser.add_argument(\n    )\n', '')

with open('detalhe.py', 'w') as f:
    f.write(content)
