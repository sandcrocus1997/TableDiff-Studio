"""Source release hygiene. Policy fingerprints avoid shipping the forbidden text."""
import hashlib
from pathlib import Path
import re
import unicodedata
import unittest

ROOT=Path(__file__).resolve().parents[1]
POLICY={2: ['0baf3cd8af566a81dfe301e190944efda670b30ec49274398b4cf51bf64da499'], 3: ['a9610857ba6c322acc82f9b2888af27d18ee9e7756ab1635c2328a799374bd9a', '332f51634cc4359409dcc16c1fd7faa2a8791ff09a8e4c08563d8025ce904d01'], 6: ['321200346873275700e5b2494a39d5b5a8d65b9ac758cd973d5fe09d2a905cc3'], 7: ['eaa948fa7f37a9cf34a1dae321bd316418c61aba6250c1d3cfff143fcdc017f3', '5b52af3cdcd1b18b3b431efa3b34ea5514dbbf2b122e9bb5e4a59709187126a8'], 8: ['b725e40760738d6836496bbf7aadb68a33e07d3beffc25286cb4c95688dbe655', 'fe125725168e287d2154b9e63205dc0ce081ed2dc64ca4abbfe3284af26ce5d3'], 9: ['b1ae2ac14f4fab8ab948d05c9e624050d9c105356c543661f6a62c8a77abbcc2', 'edf2efc45a83f9ea39edc90282f6096ad78141d349171d50d2c5180833d0e4ae'], 11: ['fd226dd23cc8580163bd4fcadfbe7489fc57b2f644725ccebe98afd866cebfc8'], 12: ['2fb35c737a9ef75be09a39c218d6a2abc6f5d77e7cdcd256d515d68d0dd8184e'], 14: ['9bdf445e34561fe2edb15f8461fb863a0b6bd5ae33e6f0aeba8649bb40b6de08']}


def forbidden(text):
    normalized=unicodedata.normalize("NFKC",text).casefold()
    for length, hashes in POLICY.items():
        windows={normalized[i:i+length] for i in range(max(0,len(normalized)-length+1))}
        yield from (s for s in windows if hashlib.sha256(s.encode()).hexdigest() in hashes)


class ReleaseHygiene(unittest.TestCase):
    def test_public_tree_has_no_private_terms_or_machine_paths(self):
        for p in ROOT.rglob("*"):
            rel=p.relative_to(ROOT)
            if any(part in {".git","__pycache__",".pytest_cache",".venv","dist","build"} or part.endswith(".egg-info") for part in rel.parts):
                continue
            self.assertFalse(p.is_symlink(),str(rel))
            if not p.is_file():
                continue
            if rel.as_posix() == "docs/studio.png":
                import struct
                data=p.read_bytes()
                self.assertEqual(data[:8], bytes.fromhex("89504e470d0a1a0a"))
                offset=8
                while offset < len(data):
                    size,kind=struct.unpack_from(">I4s",data,offset)
                    self.assertIn(kind,{b"IHDR",b"IDAT",b"IEND"})
                    offset+=size+12
                    if kind==b"IEND":
                        break
                self.assertEqual(offset,len(data))
                continue
            text=p.read_text(encoding="utf-8-sig")
            self.assertNotRegex(text, r"(?i)(?:\b[a-z]:[\\/]|/(?:Users|home)/)[^\s\x22\x27<>]+")
            self.assertFalse(any(forbidden(rel.as_posix()+"\n"+text)),str(rel))
            self.assertNotRegex(text,r"(?i)[a-z]:[\\/](?:users|projects)[\\/]")
            self.assertNotRegex(text,r"(?i)[\w.+-]+@[a-z0-9-]+(?:\.[a-z0-9-]+)+\b")

    def test_hygiene_matcher_detects_a_positive_control(self):
        example="private control"
        key=len(example)
        original=POLICY.get(key)
        POLICY[key]=[hashlib.sha256(example.encode()).hexdigest()]
        try:
            self.assertEqual(list(forbidden("A PRIVATE CONTROL example")),[example])
        finally:
            if original is not None:
                POLICY[key]=original
            else:
                del POLICY[key]
