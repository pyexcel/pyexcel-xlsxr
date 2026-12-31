Change log
================================================================================

0.6.3 - 31.12.2026
--------------------------------------------------------------------------------

**Fixed**

#. Keep leading empty cells and implicit cell positions in sparse XLSX rows (#8)
#. Read dates and times from numeric cells with built-in formats or an omitted
   cell type (#4)

0.6.2 - 31.10.2025
--------------------------------------------------------------------------------

**Fixed**

#. Fix freeze when parsing certain corrupt XLSX files
#. Fix reading of files with more than 26 columns

**Updated**

#. Migrated to pytest

0.6.1 - 11.11.2024
--------------------------------------------------------------------------------

**Updated**

#. `#9 <https://github.com/pyexcel/pyexcel-xlsxr/issues/9>`_: Potential fix for
   incorrect reading of data with empty cells when used with pyexcel 

0.6.0 - 10.10.2020
--------------------------------------------------------------------------------

**Updated**

#. New style xlsx plugins, promoted by pyexcel-io v0.6.2.

0.5.3 - 23.06.2020
--------------------------------------------------------------------------------

**Fixed**

#. `#5 <https://github.com/pyexcel/pyexcel-xlsxr/issues/5>`_: AttributeError
   when a cell text is None
#. `#2 <https://github.com/pyexcel/pyexcel-xlsxr/issues/2>`_: unit test failed
   in OpenSuSE

0.5.2 - 15.09.2018
--------------------------------------------------------------------------------

**Updated**

#. Fix python 3 compactibility

0.5.1 - 14.07.2018
--------------------------------------------------------------------------------

**Updated**

#. `#1 <https://github.com/pyexcel/pyexcel-xlsxr/issues/1>`_: fix xml parsing
   problem when the microsoft spreadsheetml 2009 ac name space 'x14ac' made lxml
   an idiot

0.5.0 - 24.11.2017
--------------------------------------------------------------------------------

**Added**

#. Initial release. In order align it with pyexcel 0.5.0 release, its version
   start from 0.5.0
