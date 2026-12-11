import io, sys
BAR = '# ' + '=' * 86
def read(name):
    return io.open('builds/%s.py' % name, encoding='utf-8').read()

z = read('_tu_partZ')
split = z.index(BAR + '\n# Session assembly')
z_helpers, z_main = z[:split], z[split:]

lesson_parts = sys.argv[1:] or ['_tu_partB', '_tu_partC']
configs = [p for p in lesson_parts if p.startswith('_tu_cfg')]
lessons = [p for p in lesson_parts if not p.startswith('_tu_cfg')]

out = read('_tu_partA') + ''.join(read(p) for p in lessons) + z_helpers \
    + ''.join(read(p) for p in configs) + z_main
io.open('builds/build_catch_time_unit.py', 'w', encoding='utf-8').write(out)
print('assembled: %d lesson parts, %d config parts' % (len(lessons), len(configs)))
