# Visual Basic Approach

The problem with using python is that it's not user friendly for the technicians. They need to fill a logbook themselves with raw data, which I then use to update my tracker and generate certificates. Why not cut the logbook in the middle and directly update the tracker while generating the certificate?

The solution is to use word's native programming language VBA (Visual Basic for Applications).

The template file "PRD Template.docm" contains the VBA script of the file "Template.vb". It offers multiple assitances:
* Autocompletes related information about a filter from it's ID searching previous tracker.
* Autocompletes required scan time from the filter size.
* Autocompletes Due date of next calibration from the current test date.
* Updates the tracker with information from the document upon saving the file.

The "Template_Beta.vb" file contains script that tries to autocomplete from the new tracker and the previous tracker, therefore with more confidence. The new tracker also contains filter size in it, so scan time and size are also autocompleted just from the ID. However, It's still work in progress.