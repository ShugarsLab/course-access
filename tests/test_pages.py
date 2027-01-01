'''Tests of the repository's own pages: every link between them leads somewhere, headings included,
and the version is the same wherever it is given.

Run from the repository's top folder: python3 -m unittest discover tests
They need no packages.'''
import os, re, unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
HERE_ON_GITHUB = re.compile(r'https://github\.com/ShugarsLab/course-access/(?:blob|tree)/main/')


def read(*path):
    with open(os.path.join(ROOT, *path), encoding='utf-8') as fh:
        return fh.read()


def pages():
    '''Every Markdown page, as a path from the top folder. Folders whose names start with a dot or
    an underscore are skipped, apart from .github.'''
    for folder, dirs, names in os.walk(ROOT):
        dirs[:] = [d for d in dirs if d == '.github' or d[0] not in '._']
        for name in names:
            if name.endswith('.md') and name != 'REVIEW.md':
                yield os.path.relpath(os.path.join(folder, name), ROOT)


def without_blocks(text):
    return re.sub(r'(?ms)^ *```.*?^ *```', '', text)


def anchors(text):
    '''The link targets on a page: its headings, as GitHub names them, and any <a id="...">.'''
    found, seen = set(re.findall(r'<a (?:id|name)="([^"]+)"', text)), {}
    for heading in re.findall(r'(?m)^#{1,6} +(.+?) *#*$', without_blocks(text)):
        words = re.sub(r'\[([^\]]*)\]\([^)]*\)', r'\1', heading)
        words = re.sub(r'[*`]|<[^>]+>', '', words).strip().lower()
        name = re.sub(r'[^\w\- ]', '', words).replace(' ', '-')
        seen[name] = seen.get(name, -1) + 1
        found.add(f'{name}-{seen[name]}' if seen[name] else name)
    return found


class Links(unittest.TestCase):
    def test_links_between_pages(self):
        broken = []
        for page in pages():
            text = re.sub(r'`[^`\n]*`', '', without_blocks(read(page)))
            for link in re.findall(r'\]\(([^)\s]+)\)', text):
                target, _, heading = link.partition('#')
                if HERE_ON_GITHUB.match(target):
                    target = HERE_ON_GITHUB.sub('', target)
                elif re.match(r'[a-z]+:', target):
                    continue                                # another site, or an email address
                else:
                    target = os.path.join(os.path.dirname(page), target) if target else page
                target = os.path.normpath(target)
                if not os.path.exists(os.path.join(ROOT, target)):
                    broken.append(f'{page}: {link} (no such file)')
                elif heading and target.endswith('.md') and heading not in anchors(read(target)):
                    broken.append(f'{page}: {link} (no such heading)')
        self.assertEqual(broken, [])


class Version(unittest.TestCase):
    def test_one_version_and_year(self):
        '''CITATION.cff, the README's citation and top line, and the changelog's newest entry
        agree. The top line gives the month too, without the last part of the version (1.0).'''
        cff = read('CITATION.cff')
        version = re.search(r"(?m)^version: '([^']+)'", cff).group(1)
        year = re.search(r"(?m)^date-released: '(\d{4})-", cff).group(1)
        cited = re.search(r'\((\d{4})\)\. \*course-access.*?\(Version ([\d.]+)\)',
                          read('README.md'))
        self.assertEqual(cited.groups(), (year, version))
        newest = re.search(r'(?m)^## (\d[\d.]*) \(\w+ \d+, (\d{4})\)', read('CHANGELOG.md'))
        self.assertEqual(newest.groups(), (version, year))
        month = re.search(r'(?m)^## [\d.]+ \((\w+) ', read('CHANGELOG.md')).group(1)
        self.assertIn(f'**Version {version.rsplit(".", 1)[0]}, {month} {year}.**',
                      read('README.md'))


if __name__ == '__main__':
    unittest.main()
