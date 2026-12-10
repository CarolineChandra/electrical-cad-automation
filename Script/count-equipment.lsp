;; Count blocks on a specified layer in model space.
(defun count-equipment (layer / ss)
   (setq ss
      (ssget "_X"
         (list
            '(0 . "INSERT")
            (cons 8 layer)
            '(410 . "Model")
         )
      )
   )
   (if ss (sslength ss) 0)
)

;; Display equipment quantities by layer and total count.
(defun c:COUNTALL()
   (princ "\nLights:")
   (princ (count-equipment "light"))

   (princ "\nSockets:")
   (princ (count-equipment "socket"))

   (princ "\nswitches:")
   (princ (count-equipment "switch"))

   (princ "\nExhaust:")
   (princ (count-equipment "exhaust"))

   (princ "\nDB:")
   (princ (count-equipment "db"))

   (princ "\nTotal equipment: ")
   (princ
        (+
           (count-equipment "light")
           (count-equipment "socket")
           (count-equipment "switch")
           (count-equipment "exhaust")
           (count-equipment "db")
        )
   )
   (princ)
)

;; Check whether an entity is a block with attributes.
(defun valid-block (entity / data)
   (setq data (entget entity))
   (and
      (= (cdr (assoc 0 data )) "INSERT")
      (= (cdr (assoc 66 data)) 1)
   )
)

;; Display attributes of the selected equipment block.
(defun c:SHOWATTR (/ obj)
   (setq obj (entsel "\nSelect electrical equipment: "))
   (if obj
      (if (valid-block (car obj))
            (extract-attributes (car obj))
            (princ "\nInvalid selection. Select a block with attributes.")
      )  
            (princ "\nNO object selected.")
   )
            (princ)
)

;; Extract and display attribute tags and values.
(defun extract-attributes (entity / att)
   (setq att (entnext entity))
      (while 
            (and att
               (= 
                  (cdr (assoc 0 (entget att))) "ATTRIB"))

   (princ "\n")
   (princ (cdr (assoc 2 (entget att))))

   (princ ":")
   (princ (cdr (assoc 1 (entget att))))
   (setq att (entnext att))

      )
   (princ)
)

;; Display attributes of all electrical equipment blocks.
(defun c:SHOWALL (/ ss i)
   (setq ss
      (ssget "_X"
         '(
            (0 . "INSERT")
            (8 . "light,socket,switch,exhaust,db")
            (410 . "Model"))
      )
   )
         (if ss
            (progn
               (setq i 0)
                  (while 
                     (< i (sslength ss))
                     (extract-attributes (ssname ss i))
                     (princ "\n----------------")
                     (setq i (+ i 1))
                  )
            )
            (princ "\nNO electrical equipment found.")
         )
            (princ)
)

;; Collect attribute tags and values as an association list.
(defun collect-attributes (entity / att items tag value)
   (setq items nil)
      (setq att (entnext entity))
         (while 
            (and att 
               (= 
                  (cdr (assoc 0 (entget att))) "ATTRIB"))
                     (setq tag (cdr (assoc 2 (entget att))))
                     (setq value (cdr (assoc 1 (entget att))))
                     (setq items (cons (cons tag value) items))
                     (setq att (entnext att))
         )
   (reverse items)
)

;; Retrieve an attribute value or return an empty string.
(defun get-attribute (tag data / value)
   (setq value (cdr (assoc tag data)))
   (if value
      value
      ""
   )
)

;; Escape special characters for CSV formatting.
;; Double internal quotes and enclose special values in quotes.
(defun csv-escape (value / result i ch)
   (if (or (vl-string-search "," value)
           (vl-string-search "\"" value)
           (vl-string-search "\n" value)
           (vl-string-search "\r" value))
      (progn
         (setq result "")
         (setq i 1)
         (while (<= i (strlen value))
            (setq ch (substr value i 1))
            (if (= ch "\"")
               (setq result (strcat result "\"\""))
               (setq result (strcat result ch))
            )
            (setq i (+ i 1))
         )
         (strcat "\"" result "\"")
      )
      value
   )
)

;; Generate a CSV row from equipment attributes.
(defun create-csv-row (data)
   (strcat
      (csv-escape (get-attribute "EQUIPMENT_ID" data))
      ","
      (csv-escape (get-attribute "TYPE" data))
      ","
      (csv-escape (get-attribute "ROOM" data))
      ","
      (csv-escape (get-attribute "POWER_W" data))
      ","
      (csv-escape (get-attribute "VOLTAGE_V" data))
   )
)

;; Replace the CSV while protecting the previous export.
(defun replace-csv (temppath filepath / backuppath)
   (setq backuppath (strcat filepath ".bak"))
   (cond
      ;; Preserve any existing recovery backup.
      ((findfile backuppath)
         (vl-file-delete temppath)
         (princ "\nA backup file already exists: ")
         (princ backuppath)
         (princ "\nCheck it, then move or delete it and export again.")
         (princ "\nequipment.csv was not changed.")
         nil
      )
      ;; Create the CSV if no previous export exists. 
      ((not (findfile filepath))
         (if (vl-file-rename temppath filepath)
            T
            (progn
               (vl-file-delete temppath)
               (princ "\nUnable to create equipment.csv.")
               nil
            )
         )
      )
      ;; Preserve the original CSV if renaming fails.
      ((not (vl-file-rename filepath backuppath))
         (vl-file-delete temppath)
         (princ "\nUnable to replace equipment.csv. Check whether it is open in Excel.")
         (princ "\nequipment.csv was not changed.")
         nil
      )
      ;; Install the new CSV and remove the backup.
      ((vl-file-rename temppath filepath)
         (if (not (vl-file-delete backuppath))
            (progn
               (princ "\nNote: could not delete backup file: ")
               (princ backuppath)
            )
         )
         T
      )
      ;; Restore the previous CSV if replacement fails.
      ((vl-file-rename backuppath filepath)
         (vl-file-delete temppath)
         (princ "\nUnable to save the new equipment.csv.")
         (princ "\nThe previous equipment.csv was restored.")
         nil
      )
      ;; Preserve the backup for manual recovery.
      (T
         (vl-file-delete temppath)
         (princ "\nUnable to save the new equipment.csv or restore the previous one.")
         (princ "\nThe previous CSV is kept as: ")
         (princ backuppath)
         (princ "\nRename it to equipment.csv to recover it.")
         nil
      )
   )
)

;; Export electrical equipment attributes and display a summary.
(defun c:EXPORTCSV (/ *error* ss i file filepath temppath data exported skipped replacing)
;; Handle export errors and protect existing data.
(defun *error* (msg)
   (if file
      (progn
         (close file)
         (setq file nil)
      )
   )
   (princ "\nExport interrupted. Error: ")
   (princ msg)
   (if replacing
      ;; Stopped while files were being renamed: the result is uncertain.
      (progn
         (princ "\nThe export stopped while replacing equipment.csv.")
         (princ "\nCheck which of these files exist in the drawing folder:")
         (princ "\n  ") (princ filepath)
         (princ "\n  ") (princ (strcat filepath ".bak"))
         (princ "\n  ") (princ temppath)
      )
      ;; Stopped before any rename: equipment.csv was never touched.
      (progn
         (if (and temppath (findfile temppath))
            (vl-file-delete temppath)
         )
         (princ "\nequipment.csv was not changed.")
      )
   )
      (princ)
)
   (setq ss
      (ssget "_X"
         '(
            (0 . "INSERT")
            (8 . "light,socket,switch,exhaust,db")
            (410 . "Model"))
   )
)
   (if ss
      (progn
         (setq filepath 
            (strcat (getvar "DWGPREFIX") "equipment.csv")
         )
         (setq temppath
            (strcat (getvar "DWGPREFIX") "equipment.tmp")
         )
      (setq file (open temppath "w"))
   (if file
         (progn 
            (write-line "EQUIPMENT_ID,TYPE,ROOM,POWER_W,VOLTAGE_V" file)
               (setq i 0)
               (setq exported 0)
               (setq skipped 0)
                  (while (< i (sslength ss))
                     (if
                        (valid-block (ssname ss i))
                        (progn
                           (setq data
                              (collect-attributes (ssname ss i))
                           )
                              (write-line (create-csv-row data)file)
                              (setq exported (+ exported 1))
                     )
         (progn
            (setq data (entget (ssname ss i)))
               (princ "\nWarning:Block without attributes skipped")
                  (princ "\nBlock name:")
                  (princ (cdr (assoc 2 data)))
                  (princ "\nLayer:")
                  (princ (cdr (assoc 8 data)))
                  (princ "\nHandle:")
                  (princ (cdr (assoc 5 data)))
                  (princ "\nLocation:")
                  (princ (cdr (assoc 10 data)))
                  (setq skipped (+ skipped 1))
         )
                     )
                     (setq i (+ i 1))
                  )
   (close file)
   (setq file nil)
   (setq replacing T)
   (if (replace-csv temppath filepath)
      (progn
         (princ "\nCsv exported successfully: ")
         (princ filepath)
         (princ "\nBlocks found: ") (princ (sslength ss))
         (princ "\nExported: ")     (princ exported)
         (princ "\nSkipped: ")      (princ skipped)
      )
   )
         )
      (princ "\nUnable to open file.")
   )   
      )
      (princ "\nNo electrical equipment found")
   )
      (princ)
)

