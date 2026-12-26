"""LibreOffice UNO component: PPT Merge & Compress menu for Impress.

Menu actions (see Addons.xcu) trigger this job executor with one of:
    merge / compress / clean          -> file picker dialogs
    merge:in1.pptx|in2.pptx|out.pptx  -> direct, for scripting/tests
    compress:in.pptx|out.pptx
    clean:in.pptx|out.pptx

All processing is local (see pptx_tools.py); no file leaves the computer.
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import uno
import unohelper
from com.sun.star.task import XJobExecutor

import pptx_tools

SERVICE = "org.aippt.PptMergeCompress"


class PptTools(unohelper.Base, XJobExecutor):
    def __init__(self, ctx):
        self.ctx = ctx

    # -- helpers ---------------------------------------------------------
    def _desktop(self):
        smgr = self.ctx.ServiceManager
        return smgr.createInstanceWithContext(
            "com.sun.star.frame.Desktop", self.ctx)

    def _message(self, text, title="PPT Merge & Compress"):
        try:
            desktop = self._desktop()
            frame = desktop.getCurrentFrame()
            window = frame.getContainerWindow() if frame else None
            toolkit = self.ctx.ServiceManager.createInstanceWithContext(
                "com.sun.star.awt.Toolkit", self.ctx)
            box = toolkit.createMessageBox(
                window, uno.Enum("com.sun.star.awt.MessageBoxType", "INFOBOX"),
                1, title, text)
            box.execute()
            box.dispose()
        except Exception:
            pass  # headless: nothing to show

    def _pick_files(self, title, multi=False):
        smgr = self.ctx.ServiceManager
        picker = smgr.createInstanceWithContext(
            "com.sun.star.ui.dialogs.FilePicker", self.ctx)
        picker.setTitle(title)
        picker.setMultiSelectionMode(multi)
        picker.appendFilter("PowerPoint presentations (*.pptx)", "*.pptx")
        picker.setCurrentFilter("PowerPoint presentations (*.pptx)")
        if picker.execute() != 1:  # ExecutableDialogResults.OK
            return []
        return [uno.fileUrlToSystemPath(u) for u in picker.getSelectedFiles()]

    @staticmethod
    def _derived_path(src, suffix):
        folder, base = os.path.split(src)
        stem = os.path.splitext(base)[0]
        out = os.path.join(folder, stem + suffix + ".pptx")
        n = 2
        while os.path.exists(out):
            out = os.path.join(folder, "%s%s-%d.pptx" % (stem, suffix, n))
            n += 1
        return out

    # -- actions ---------------------------------------------------------
    def _do_merge(self, args):
        if args:
            paths = args.split("|")
            inputs, output = paths[:-1], paths[-1]
        else:
            inputs = self._pick_files(
                "Select two or more .pptx files to merge (in order)",
                multi=True)
            if len(inputs) < 2:
                if inputs:
                    self._message("Select at least two .pptx files.")
                return
            output = self._derived_path(inputs[0], "_merged")
        stats = pptx_tools.merge_pptx(inputs, output)
        self._message("Merged %d files into %d slides:\n%s"
                      % (stats["files"], stats["slides"], output))

    def _do_compress(self, args):
        if args:
            src, output = args.split("|")[:2]
        else:
            picked = self._pick_files("Select a .pptx file to compress")
            if not picked:
                return
            src = picked[0]
            output = self._derived_path(src, "_compressed")
        stats = pptx_tools.compress_pptx(src, output)
        pct = (100.0 * (stats["before"] - stats["after"])
               / stats["before"]) if stats["before"] else 0
        self._message(
            "Compressed %.1f KB -> %.1f KB (%.0f%% smaller, "
            "%d of %d images reduced):\n%s"
            % (stats["before"] / 1024, stats["after"] / 1024, pct,
               stats["images_shrunk"], stats["images_seen"], output))

    def _do_clean(self, args):
        if args:
            src, output = args.split("|")[:2]
        else:
            picked = self._pick_files(
                "Select a .pptx file to remove hidden slides and notes from")
            if not picked:
                return
            src = picked[0]
            output = self._derived_path(src, "_clean")
        stats = pptx_tools.clean_pptx(src, output)
        self._message(
            "Removed %d hidden slide(s) and %d speaker note(s):\n%s"
            % (stats["removed_hidden_slides"], stats["removed_notes"],
               output))

    def trigger(self, arg):
        action, _, rest = (arg or "").partition(":")
        try:
            if action == "merge":
                self._do_merge(rest)
            elif action == "compress":
                self._do_compress(rest)
            elif action == "clean":
                self._do_clean(rest)
        except Exception as exc:  # show, never crash Impress
            self._message("Could not finish: %s" % exc)


g_ImplementationHelper = unohelper.ImplementationHelper()
g_ImplementationHelper.addImplementation(
    PptTools, SERVICE, (SERVICE,))
