;;; ==========================================================================
;;; cadai_startup.lsp - Tu dong nap cau noi Cad AI Connect khi mo AutoCAD/ZWCAD
;;; ==========================================================================
(vl-load-com)

(defun cadai:find-dir ( / p)
  (cond
    ((setq p (findfile "cadai_boq_bridge.lsp"))
     (strcat (vl-filename-directory p) "\\"))
    ((findfile "C:\\CAD_AI_CONNECT\\cadai_boq_bridge.lsp")
     "C:\\CAD_AI_CONNECT\\")
    (t nil)))

(defun cadai:init ( / dir f1 f2)
  (setq dir (cadai:find-dir))
  (if dir
    (progn
      (setq f1 (strcat dir "cadai_boq_bridge.lsp")
            f2 (strcat dir "cadai_draw_bridge.lsp"))
      (if (and (not cadai:boq-all) (findfile f1))
        (vl-catch-all-apply 'load (list f1)))
      (if (and (not cadai:draw-ong1) (findfile f2))
        (vl-catch-all-apply 'load (list f2)))
      (princ (strcat "\n[Cad AI Connect] Da san sang tai " dir)))
    (princ "\n[Cad AI Connect] Khong tim thay cadai_boq_bridge.lsp trong Support Path."))
  (princ))

(cadai:init)
(princ)
