#!/usr/bin/env python3
"""
DOCX Merge Tool
===============
Merges tracked changes (insertions/deletions) and comments from multiple
edited copies of a Word document back into the master copy.

Usage:
    python docx_merger.py master.docx edited1.docx edited2.docx ... -o merged.docx

    # Or merge all .docx files in a folder (excluding master):
    python docx_merger.py master.docx --folder ./edits/ -o merged.docx

Requirements:
    pip install lxml
"""

import argparse
import copy
import glob
import os
import re
import sys
import zipfile
from lxml import etree

NS_W   = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS_W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
W   = "{%s}" % NS_W
W14 = "{%s}" % NS_W14


def read_zip(path):
    data = {}
    with zipfile.ZipFile(path, "r") as z:
        for name in z.namelist():
            data[name] = z.read(name)
    return data


def write_zip(path, data):
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, content in data.items():
            z.writestr(name, content)


def parse_xml(raw):
    return etree.fromstring(raw)


def serialize_xml(root):
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def find_max_id(root, tag_local):
    max_id = -1
    for el in root.iter():
        if etree.QName(el).localname == tag_local:
            try:
                val = int(el.get(W + "id", -1))
                if val > max_id:
                    max_id = val
            except (ValueError, TypeError):
                pass
    return max_id


def para_base_text(p):
    parts = []
    for el in p.iter():
        tag = etree.QName(el).localname
        if tag == "delText":
            parts.append(el.text or "")
        elif tag == "t":
            ancestors = [etree.QName(a).localname for a in el.iterancestors()]
            if "ins" not in ancestors:
                parts.append(el.text or "")
    return "".join(parts).strip()


def reassign_para_ids(fragment, used_ids):
    counter = [len(used_ids)]
    for el in fragment.iter():
        for attr in (W14 + "paraId", W14 + "textId"):
            v = el.get(attr)
            if v is not None:
                while True:
                    counter[0] += 1
                    new_id = "%08X" % (counter[0] + 0xA0000000)
                    if new_id not in used_ids:
                        break
                used_ids.add(new_id)
                el.set(attr, new_id)


class DocxMerger:

    def __init__(self, master_path, edited_paths, output_path):
        self.master_path  = master_path
        self.edited_paths = edited_paths
        self.output_path  = output_path

        self.master_data     = read_zip(master_path)
        self.master_doc_root = parse_xml(self.master_data["word/document.xml"])

        self._next_comment_id = find_max_id(self.master_doc_root, "comment") + 1
        self._next_tc_id = max(
            find_max_id(self.master_doc_root, "ins"),
            find_max_id(self.master_doc_root, "del"),
        ) + 1

        self._used_para_ids = set()
        for el in self.master_doc_root.iter():
            for attr in (W14 + "paraId", W14 + "textId"):
                v = el.get(attr)
                if v:
                    self._used_para_ids.add(v)

        self._comments_root            = None
        self._comments_extended_root   = None
        self._comments_ids_root        = None
        self._comments_extensible_root = None

        if "word/comments.xml" in self.master_data:
            self._comments_root = parse_xml(self.master_data["word/comments.xml"])
            self._next_comment_id = find_max_id(self._comments_root, "comment") + 1

        for fname, attr in [
            ("word/commentsExtended.xml",  "_comments_extended_root"),
            ("word/commentsIds.xml",        "_comments_ids_root"),
            ("word/commentsExtensible.xml", "_comments_extensible_root"),
        ]:
            if fname in self.master_data:
                setattr(self, attr, parse_xml(self.master_data[fname]))

        self.auto_comment = True  # Generate comments for tracked changes
        self._pending_auto_comments = []  # queued until _comments_root is ready
        self._pending_groups = []  # collected groups for proximity merging within a file
        # Use a full Word namespace map so reviewer comment elements (which carry
        # extra namespaces like w14) don't get silently dropped by lxml serialization.
        self._comments_nsmap = {
            "wpc": "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas",
            "mc":  "http://schemas.openxmlformats.org/markup-compatibility/2006",
            "r":   "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
            "w":   NS_W,
            "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
            "w15": "http://schemas.microsoft.com/office/word/2012/wordml",
            "w16": "http://schemas.microsoft.com/office/word/2018/wordml",
            "w16cid": "http://schemas.microsoft.com/office/word/2016/wordml/cid",
            "w16se": "http://schemas.microsoft.com/office/word/2015/wordml/symex",
        }
        if "word/comments.xml" in self.master_data:
            _cr = parse_xml(self.master_data["word/comments.xml"])
            self._comments_nsmap = _cr.nsmap

    def merge(self):
        stats = {"files": 0, "tracked_changes": 0, "comments": 0, "errors": 0}

        for path in self.edited_paths:
            fname = os.path.basename(path)
            try:
                tc, cm = self._merge_one(path)
                stats["files"]           += 1
                stats["tracked_changes"] += tc
                stats["comments"]        += cm
                print(f"  OK  {fname}  ->  {tc} tracked change(s), {cm} comment(s)")
            except Exception as e:
                stats["errors"] += 1
                import traceback
                traceback.print_exc()
                print(f"  ERR {fname}  ->  {e}", file=sys.stderr)

        self._write_output()
        print()
        print("=" * 60)
        print(f"Merge complete  ->  {self.output_path}")
        print(f"  Files merged         : {stats['files']}")
        print(f"  Tracked changes added: {stats['tracked_changes']}")
        print(f"  Comments added       : {stats['comments']}")
        if stats["errors"]:
            print(f"  Errors               : {stats['errors']}")
        print("=" * 60)

    def _merge_one(self, edited_path):
        edited_data     = read_zip(edited_path)
        edited_doc_root = parse_xml(edited_data["word/document.xml"])
        self._current_edited_path = edited_path  # used for fallback dept name

        # Build reviewer id_map FIRST so embedded commentReferences inside tracked
        # changes get remapped consistently. Then advance _next_comment_id past the
        # reserved reviewer slots so auto-comments get distinct IDs.
        id_map = self._build_comment_id_map(edited_data)
        if id_map:
            self._next_comment_id = max(id_map.values()) + 1
        tc_count = self._merge_tracked_changes(edited_doc_root, id_map)
        cm_count = self._merge_comments(edited_data, edited_doc_root, id_map)
        return tc_count, cm_count

    def _build_comment_id_map(self, edited_data):
        """Pre-build old->new comment ID map WITHOUT yet modifying master state."""
        if "word/comments.xml" not in edited_data:
            return {}
        edited_comments_root = parse_xml(edited_data["word/comments.xml"])
        comment_elements = edited_comments_root.findall(W + "comment")
        id_map = {}
        next_id = self._next_comment_id
        for ce in comment_elements:
            old_id = int(ce.get(W + "id", 0))
            id_map[old_id] = next_id
            next_id += 1
        return id_map

    # --- Tracked changes ---

    def _merge_tracked_changes(self, edited_root, id_map=None):
        master_body = self.master_doc_root.find(f".//{W}body")
        edited_body = edited_root.find(f".//{W}body")
        if master_body is None or edited_body is None:
            return 0

        master_map = {}
        for mp in master_body.findall(f".//{W}p"):
            txt = para_base_text(mp)
            master_map.setdefault(txt, []).append(mp)

        # Pre-compute cumulative char offsets for each edited paragraph (for proximity merge)
        edited_para_offsets = {}
        cumulative = 0
        for ep in edited_body.findall(f".//{W}p"):
            edited_para_offsets[id(ep)] = cumulative
            cumulative += len("".join(t.text or "" for t in ep.iter(f"{W}t")))
            cumulative += len("".join(t.text or "" for t in ep.iter(f"{W}delText")))

        count = 0
        for ep in edited_body.findall(f".//{W}p"):
            if ep.find(f".//{W}ins") is None and ep.find(f".//{W}del") is None:
                continue

            base_txt   = para_base_text(ep)
            candidates = master_map.get(base_txt, [])
            if not candidates:
                for txt, mps in master_map.items():
                    if base_txt and len(base_txt) > 20 and base_txt[:40] in txt:
                        candidates = mps
                        break
            if not candidates:
                continue

            master_para = candidates[0]
            self._apply_tc_to_para(master_para, ep, id_map=id_map)
            n_ins = len(ep.findall(f".//{W}ins"))
            n_del = len(ep.findall(f".//{W}del"))
            count += n_ins + n_del

            # Collect per-paragraph groups for proximity merging across paragraphs
            if self.auto_comment:
                self._collect_auto_comment_groups(master_para, ep,
                    para_char_offset=edited_para_offsets.get(id(ep), 0))

        # After all paragraphs are processed, merge nearby groups and emit comments
        if self.auto_comment:
            self._emit_auto_comments_with_proximity_merge()

        self._fix_tc_ids()
        return count

    def _apply_tc_to_para(self, master_para, edited_para, id_map=None):
        """Replace master para runs with edited para runs (tracked changes preserved).

        Existing comment markers from previous merges are PRESERVED by saving them
        before clearing and re-appending them after the new content is applied.
        Comment range markers from the edited para are stripped (re-injected by
        _inject_comment_markers with correct IDs).
        """
        COMMENT_TAGS   = {W + "commentRangeStart", W + "commentRangeEnd"}
        KEEP_TAGS      = {W + "pPr", W + "bookmarkStart", W + "bookmarkEnd"}
        W_r            = W + "r"
        W_commentRef   = W + "commentReference"

        def is_ref_only_run(r):
            return r.find(W_commentRef) is not None and r.find(W + "t") is None

        # 1. Save any comment markers already in master para from previous merges
        saved_comment_els = []
        for ch in list(master_para):
            if ch.tag in COMMENT_TAGS or (ch.tag == W_r and is_ref_only_run(ch)):
                saved_comment_els.append(copy.deepcopy(ch))

        # 2. Clear non-structural content
        for child in list(master_para):
            if child.tag not in KEEP_TAGS:
                master_para.remove(child)

        # 3. Apply edited para content (stripping comment markers - will re-inject)
        for child in edited_para:
            if child.tag == W + "pPr":
                continue
            if child.tag in COMMENT_TAGS:
                continue
            if child.tag == W_r and is_ref_only_run(child):
                continue
            cloned = copy.deepcopy(child)
            if id_map:
                self._remap_comment_ids_in_subtree(cloned, id_map)
            reassign_para_ids(cloned, self._used_para_ids)
            master_para.append(cloned)

        # 4. Re-append previously saved comment markers at the end
        for saved in saved_comment_els:
            master_para.append(saved)

    def _remap_comment_ids_in_subtree(self, el, id_map):
        """Remap w:id on comment-related elements anywhere in the subtree."""
        COMMENT_TAGS = {
            W + "commentRangeStart",
            W + "commentRangeEnd",
            W + "commentReference",
        }
        for desc in el.iter():
            if desc.tag in COMMENT_TAGS:
                raw = desc.get(W + "id")
                if raw is not None:
                    try:
                        desc.set(W + "id", str(id_map.get(int(raw), int(raw))))
                    except ValueError:
                        pass

    def _collect_auto_comment_groups(self, master_para, edited_para, para_char_offset=0):
        """
        Scan master_para for ins/del elements and collect contiguous same-author
        same-type groups into self._pending_groups for proximity merging.

        para_char_offset: cumulative character count of all text before this paragraph
                          in the edited file, used to measure cross-paragraph proximity.
        """
        W_ins = W + "ins"
        W_del = W + "del"
        W_r   = W + "r"
        W_t   = W + "t"

        def run_is_whitespace_only(el):
            if el.tag != W_r:
                return False
            return "".join(t.text or "" for t in el.findall(W_t)).strip() == ""

        offset = para_char_offset

        children = list(master_para)
        i = 0
        while i < len(children):
            el  = children[i]
            tag = el.tag
            if tag not in (W_ins, W_del):
                i += 1
                continue

            author    = el.get(W + "author", "Unknown")
            group_els = [el]
            j = i + 1

            while j < len(children):
                nxt = children[j]
                if nxt.tag == tag and nxt.get(W + "author") == author:
                    group_els.append(nxt)
                    j += 1
                elif run_is_whitespace_only(nxt):
                    k = j + 1
                    while k < len(children) and run_is_whitespace_only(children[k]):
                        k += 1
                    if k < len(children) and children[k].tag == tag and                        children[k].get(W + "author") == author:
                        group_els.extend(children[j:k])
                        j = k
                    else:
                        break
                else:
                    break

            # Estimate char position of this group within the paragraph
            chars_before_group = sum(
                len("".join(t.text or "" for t in children[k].iter(W_t)))
                for k in range(i) if children[k].tag == W_r
            )
            group_offset = offset + chars_before_group

            self._pending_groups.append({
                "author":   author,
                "first_el": group_els[0],
                "last_el":  group_els[-1],
                "para":     master_para,
                "offset":   group_offset,
            })
            i = j

    def _emit_auto_comments_with_proximity_merge(self, proximity=150):
        """
        Take all collected groups, merge same-author groups that are within
        `proximity` characters of each other, then emit one auto-comment per
        merged super-group.
        """
        import re as _re
        from datetime import datetime, timezone

        if not self._pending_groups:
            return

        W_r      = W + "r"
        W_t      = W + "t"
        W_rpr    = W + "rPr"
        W_crs    = W + "commentRangeStart"
        W_cre    = W + "commentRangeEnd"
        W_crf    = W + "commentReference"
        W_rStyle = W + "rStyle"
        now      = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

        def dept_from_author(author):
            # Always use the filename as the segment label so comments are correctly
            # attributed to their source file regardless of the author's dept tag.
            return os.path.splitext(os.path.basename(self._current_edited_path))[0]

        def ensure_comments_root():
            if self._comments_root is None:
                self._comments_root = etree.Element(
                    "{%s}comments" % NS_W, nsmap=self._comments_nsmap)

        def make_comment_el(comment_id, author, text):
            ensure_comments_root()
            cm = etree.Element(W + "comment", nsmap=self._comments_nsmap)
            cm.set(W + "id",       str(comment_id))
            cm.set(W + "author",   "RCD")
            cm.set(W + "date",     now)
            cm.set(W + "initials", "RC")
            p_el   = etree.SubElement(cm, W + "p")
            pPr    = etree.SubElement(p_el, W + "pPr")
            pStyle = etree.SubElement(pPr, W + "pStyle")
            pStyle.set(W + "val", "CommentText")
            run  = etree.SubElement(p_el, W + "r")
            rPr  = etree.SubElement(run, W + "rPr")
            rSty = etree.SubElement(rPr, W_rStyle)
            rSty.set(W + "val", "CommentReference")
            ref  = etree.SubElement(run, W_crf)
            ref.set(W + "id", str(comment_id))
            run2 = etree.SubElement(p_el, W + "r")
            t_el = etree.SubElement(run2, W_t)
            t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            t_el.text = text
            return cm

        def inject_anchor(comment_id, first_el, last_el):
            crs = etree.Element(W_crs)
            crs.set(W + "id", str(comment_id))
            first_el.addprevious(crs)
            cre = etree.Element(W_cre)
            cre.set(W + "id", str(comment_id))
            last_el.addnext(cre)
            ref_run = etree.Element(W_r)
            rPr  = etree.SubElement(ref_run, W_rpr)
            rSty = etree.SubElement(rPr, W_rStyle)
            rSty.set(W + "val", "CommentReference")
            cref = etree.SubElement(ref_run, W_crf)
            cref.set(W + "id", str(comment_id))
            cre.addnext(ref_run)

        # --- Proximity merge ---
        # Sort groups by author then by offset for easy proximity checking
        # Process in document order, grouping by author
        groups = self._pending_groups

        # Build super-groups: for each group, merge with the previous group from
        # the same author if the gap between them is <= proximity characters.
        # We process in document order (groups are already in order of paragraphs).

        # Collect per-author chains
        from collections import defaultdict
        author_chains = defaultdict(list)  # author -> list of groups in doc order
        for g in groups:
            author_chains[g["author"]].append(g)

        super_groups = []  # list of lists-of-groups to merge
        for author, chain in author_chains.items():
            current_super = [chain[0]]
            for i in range(1, len(chain)):
                prev = chain[i - 1]
                curr = chain[i]
                gap  = curr["offset"] - prev["offset"]
                if gap <= proximity:
                    current_super.append(curr)
                else:
                    super_groups.append(current_super)
                    current_super = [curr]
            super_groups.append(current_super)

        # Emit one comment per super-group
        ensure_comments_root()
        for sg in super_groups:
            author       = sg[0]["author"]
            dept         = dept_from_author(author)
            comment_text = f"[{dept}] Revision"
            new_id       = self._next_comment_id
            self._next_comment_id += 1

            cm_el = make_comment_el(new_id, author, comment_text)
            self._comments_root.append(cm_el)

            # Anchor spans from first element of first group to last element of last group
            inject_anchor(new_id, sg[0]["first_el"], sg[-1]["last_el"])

        # Clear for next file
        self._pending_groups = []


    def _flush_pending_auto_comments(self):
        """No-op: auto-comments are now created immediately in _add_auto_comments_for_para."""
        self._pending_auto_comments = []


    def _fix_tc_ids(self):
        seen    = set()
        next_id = [self._next_tc_id]
        change_tags = {"ins", "del", "rPrChange", "pPrChange", "sectPrChange",
                       "tblPrChange", "trPrChange", "tcPrChange"}
        for el in self.master_doc_root.iter():
            if etree.QName(el).localname in change_tags:
                current = el.get(W + "id")
                if current is not None:
                    try:
                        cid = int(current)
                        if cid in seen:
                            el.set(W + "id", str(next_id[0]))
                            seen.add(next_id[0])
                            next_id[0] += 1
                        else:
                            seen.add(cid)
                    except ValueError:
                        el.set(W + "id", str(next_id[0]))
                        seen.add(next_id[0])
                        next_id[0] += 1
        self._next_tc_id = next_id[0]

    # --- Comments ---

    def _merge_comments(self, edited_data, edited_doc_root, id_map=None):
        if "word/comments.xml" not in edited_data:
            return 0

        edited_comments_root = parse_xml(edited_data["word/comments.xml"])
        comment_elements     = edited_comments_root.findall(W + "comment")
        if not comment_elements:
            return 0

        if self._comments_root is None:
            self._comments_root = copy.deepcopy(edited_comments_root)
            for c in list(self._comments_root):
                self._comments_root.remove(c)
            self._next_comment_id = 0

        if id_map is None:
            id_map = {}

        self._flush_pending_auto_comments()

        # Derive segment label from the source filename (e.g. "SCA.docx" -> "SCA")
        segment = os.path.splitext(os.path.basename(self._current_edited_path))[0]

        for ce in comment_elements:
            old_id = int(ce.get(W + "id", 0))
            new_id = id_map.get(old_id, self._next_comment_id)
            if old_id not in id_map:
                id_map[old_id] = new_id
            cloned = copy.deepcopy(ce)
            cloned.set(W + "id", str(new_id))
            reassign_para_ids(cloned, self._used_para_ids)
            # Re-parse through bytes to strip the source tree's namespace context.
            clean = etree.fromstring(etree.tostring(cloned))

            # Prepend "[Segment] " to the first real text run in the comment
            # (skip the commentReference run which has no w:t content)
            prefix_added = False
            for t_el in clean.iter(W + "t"):
                if t_el.text and t_el.text.strip():
                    t_el.text = f"[{segment}] {t_el.text}"
                    t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    prefix_added = True
                    break
            # If no text found yet (e.g. first run is empty), add prefix to first t element
            if not prefix_added:
                for t_el in clean.iter(W + "t"):
                    t_el.text = f"[{segment}] {t_el.text or ''}"
                    t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    break

            # Overwrite author with RCD so all comments show a consistent reviewer name
            clean.set(W + "author",   "RCD")
            clean.set(W + "initials", "RC")
            self._comments_root.append(clean)

        # Advance next_comment_id past ALL used IDs (both reviewer and auto-comment)
        if id_map:
            self._next_comment_id = max(self._next_comment_id, max(id_map.values()) + 1)

        for fname, attr in [
            ("word/commentsExtended.xml",  "_comments_extended_root"),
            ("word/commentsIds.xml",        "_comments_ids_root"),
            ("word/commentsExtensible.xml", "_comments_extensible_root"),
        ]:
            if fname in edited_data:
                self._merge_companion_xml(edited_data[fname], attr)

        self._inject_comment_markers(edited_doc_root, id_map)
        return len(id_map)

    def _merge_companion_xml(self, raw, attr):
        root = parse_xml(raw)
        if getattr(self, attr) is None:
            base = copy.deepcopy(root)
            for c in list(base):
                base.remove(c)
            setattr(self, attr, base)
        target = getattr(self, attr)
        for el in root:
            target.append(copy.deepcopy(el))

    def _inject_comment_markers(self, edited_doc_root, id_map):
        master_body = self.master_doc_root.find(f".//{W}body")
        edited_body = edited_doc_root.find(f".//{W}body")
        if master_body is None or edited_body is None:
            return

        MARKER_TAGS = {W + "commentRangeStart", W + "commentRangeEnd"}

        master_map = {}
        for mp in master_body.findall(f".//{W}p"):
            txt = para_base_text(mp)
            master_map.setdefault(txt, []).append(mp)

        for ep in edited_body.findall(f".//{W}p"):
            has_markers = any(c.tag in MARKER_TAGS for c in ep)
            has_ref     = ep.find(f".//{W}commentReference") is not None
            if not (has_markers or has_ref):
                continue

            ep_text    = para_base_text(ep)
            candidates = master_map.get(ep_text, [])
            if not candidates:
                for txt, mps in master_map.items():
                    if ep_text and len(ep_text) > 20 and ep_text[:40] in txt:
                        candidates = mps
                        break
            if not candidates:
                continue

            self._inject_into_para(candidates[0], ep, id_map)

    def _inject_into_para(self, master_para, edited_para, id_map):
        """
        Inject comment markers from edited_para into master_para.
        Strategy: all commentRangeStart go before first text run,
        all commentRangeEnd + commentReference runs go at end of paragraph.
        This handles multiple editors commenting on the same paragraph.
        """
        W_r   = W + "r"
        W_crs = W + "commentRangeStart"
        W_cre = W + "commentRangeEnd"
        W_crf = W + "commentReference"
        W_rpr = W + "rPr"

        def remap_id(el):
            c = copy.deepcopy(el)
            raw_id = c.get(W + "id")
            if raw_id is not None:
                try:
                    c.set(W + "id", str(id_map.get(int(raw_id), int(raw_id))))
                except ValueError:
                    pass
            return c

        def is_text_run(r):
            # A text run has at least one <w:t> child
            return r.find(W + "t") is not None

        def is_ref_run(r):
            # A reference-only run has commentReference and no <w:t>
            return r.find(W_crf) is not None and r.find(W + "t") is None

        def first_text_run(para):
            for ch in para:
                if ch.tag == W_r and is_text_run(ch):
                    return ch
            return None

        # Collect what to inject
        starts = []
        ends_and_refs = []

        for child in edited_para:
            if child.tag == W_crs:
                starts.append(remap_id(child))
            elif child.tag == W_cre:
                ends_and_refs.append(remap_id(child))
            elif child.tag == W_r and is_ref_run(child):
                cloned = copy.deepcopy(child)
                for cr in cloned.findall(W_crf):
                    raw_id = cr.get(W + "id")
                    if raw_id is not None:
                        try:
                            cr.set(W + "id", str(id_map.get(int(raw_id), int(raw_id))))
                        except ValueError:
                            pass
                ends_and_refs.append(cloned)

        # Insert starts before first text run
        anchor = first_text_run(master_para)
        for s in starts:
            if anchor is not None:
                anchor.addprevious(s)
            else:
                master_para.append(s)

        # Append ends and refs at the very end
        for el in ends_and_refs:
            master_para.append(el)

    # --- Output ---

    def _write_output(self):
        output_data = dict(self.master_data)
        output_data["word/document.xml"] = serialize_xml(self.master_doc_root)

        # Flush any remaining auto-comments (e.g. from files with no comments.xml)
        if self._pending_auto_comments:
            if self._comments_root is None:
                self._comments_root = etree.Element(
                    "{%s}comments" % NS_W, nsmap=self._comments_nsmap)
            self._flush_pending_auto_comments()

        if self._comments_root is not None:
            output_data["word/comments.xml"] = serialize_xml(self._comments_root)
            self._ensure_rel(output_data,
                             "http://schemas.openxmlformats.org/officeDocument/"
                             "2006/relationships/comments",
                             "comments.xml")
            self._ensure_ct(output_data, "comments.xml",
                            "application/vnd.openxmlformats-officedocument."
                            "wordprocessingml.comments+xml")

        for root_attr, fname in [
            ("_comments_extended_root",   "word/commentsExtended.xml"),
            ("_comments_ids_root",         "word/commentsIds.xml"),
            ("_comments_extensible_root",  "word/commentsExtensible.xml"),
        ]:
            root = getattr(self, root_attr)
            if root is not None:
                output_data[fname] = serialize_xml(root)

        write_zip(self.output_path, output_data)

    def _ensure_rel(self, data, rel_type, target):
        rels_raw = data.get("word/_rels/document.xml.rels", b"")
        rels_str = rels_raw.decode("utf-8")
        if target not in rels_str:
            existing = re.findall(r'Id="(rId\d+)"', rels_str)
            max_rid  = max((int(r[3:]) for r in existing), default=0)
            new_rid  = f"rId{max_rid + 1}"
            entry = (f'<Relationship Id="{new_rid}" '
                     f'Type="{rel_type}" Target="{target}"/>')
            rels_str = rels_str.replace("</Relationships>", entry + "</Relationships>")
            data["word/_rels/document.xml.rels"] = rels_str.encode("utf-8")

    def _ensure_ct(self, data, filename, ct):
        ct_raw = data.get("[Content_Types].xml", b"")
        ct_str = ct_raw.decode("utf-8")
        if filename not in ct_str:
            entry  = f'<Override PartName="/word/{filename}" ContentType="{ct}"/>'
            ct_str = ct_str.replace("</Types>", entry + "</Types>")
            data["[Content_Types].xml"] = ct_str.encode("utf-8")


def main():
    parser = argparse.ArgumentParser(
        description="Merge tracked changes and comments from edited DOCX copies into the master.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    parser.add_argument("master", help="Path to the master .docx file")
    parser.add_argument("edited", nargs="*", help="Edited .docx files to merge")
    parser.add_argument("--folder", "-f",
                        help="Folder of edited .docx files (master is excluded automatically)")
    parser.add_argument("--output", "-o", default="merged_output.docx",
                        help="Output path (default: merged_output.docx)")
    args = parser.parse_args()

    edited_paths = list(args.edited)
    if args.folder:
        folder_docx = glob.glob(os.path.join(args.folder, "*.docx"))
        master_abs  = os.path.abspath(args.master)
        folder_docx = [p for p in folder_docx if os.path.abspath(p) != master_abs]
        edited_paths.extend(folder_docx)

    if not edited_paths:
        parser.error("No edited files specified. Use positional args or --folder.")

    seen, unique_paths = set(), []
    for p in edited_paths:
        ap = os.path.abspath(p)
        if ap not in seen:
            seen.add(ap)
            unique_paths.append(p)

    print(f"\nMaster : {args.master}")
    print(f"Edited files ({len(unique_paths)}):")
    for p in unique_paths:
        print(f"  - {os.path.basename(p)}")
    print(f"Output : {args.output}\n")

    DocxMerger(args.master, unique_paths, args.output).merge()


if __name__ == "__main__":
    main()
