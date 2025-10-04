## "GERS .docx Catalogue" Parser/Generator ##
© Ruth Ivimey-Cook, 2025
Licensed under the Apache License as defined in the file LICENSE.

## Summary ##

A basic tokeniser for the text stream of the GERS Catalogue which includes the text styling as well as other features
of the document.

## Installation ##

The package is written in python and works with version 3.12 and the python-docx package. See the requirements.txt
file for details.

It is recommended to create a virtualenv within the package directory:

    python3 -mvenv venv

Activate it and install the requirements:

    source venv/bin/activate
    venv/bin/pip3 -r requirements.txt

Run it using: (but see known issues below)

    venv/bin/python3 main.py "docx_filename".docx

The output is a stream of tokens, printed out one per line. Each line contains the token name, a bar (|),
a text style and if any the text associated with the token.

It is, of course, the intention to use these tokens in other ways, e.g. to create an Excel or CSV file.


## Example output ##

The following text is output for the SamplePage.docx file at present. Just for clarity in this readme, literal
non-breaking space characters have been converted to the string &nbsp; which is the HTML equivalent. The tokens
include the text obtained from Word.

    merry-w:gerparsecat ruth$ ./main.py SamplePage
    Token NEWRECORD   | <>               
    Token BOXNO       | <TEXT,BOLD,RED>  E177
    Token ACREF       | <TEXT,BOLD>      1001
    Token DESCTEXT    | <TEXT>           GER Locomotive Diagram Book used by W.D. Craig, Chief Drau
    Token DESCTEXT    | <TEXT>           ghtsman, Stratford Works c1885
    Token DESCTEXT    | <TEXT>           July 1907. Maintained 1888-1898, 30 Diagrams
    Token EOP         | <>               
    Token DESCTEXT    | <TEXT,BOLD,SMALL> P. Proud Bequest [201]
    Token EOP         | <>               
    Token ENDRECORD   | <>               
    Token NEWRECORD   | <>               
    Token BOXNO       | <TEXT,BOLD,YELLOW> E44
    Token ACREF       | <TEXT,BOLD>      1002
    Token DESCTEXT    | <TEXT>           
    Token DESCTEXT    | <TEXT>           Plain buff envelope embossed ‘London & 
    Token DESCTEXT    | <TEXT>           North Eastern
    Token DESCTEXT    | <TEXT>            Railway’ on flap
    Token EOP         | <>               
    Token DESCTEXT    | <TEXT,BOLD,SMALL> Mrs. Rickards via W.O. Skeat [071]
    Token EOP         | <>               
    Token ENDRECORD   | <>               
    Token NEWRECORD   | <>               
    Token BOXNO       | <TEXT,BOLD,YELLOW> E44
    Token ACREF       | <TEXT,BOLD>      1003
    Token DESCTEXT    | <TEXT>           Extracts from the Locomotive Magazine:
    Token EOP         | <>               
    Token ITEMNUM     | <TEXT,SMALL>     1003.01
    Token DESCTEXT    | <TEXT,SMALL>     View of the Erecting Shop, Stratford Works in 1864 (May 1901 edition)
    Token EOP         | <>               
    Token ITEMNUM     | <TEXT,SMALL>     1003.02
    Token DESCTEXT    | <TEXT,SMALL>     GER ‘Moguls’ and ‘Singles’ of the 245 Class, (15th May 1935 edition)
    Token EOP         | <>               
    Token DESCTEXT    | <TEXT,BOLD,SMALL> A. Sandwell [088]
    Token EOP         | <>               
    Token ENDRECORD   | <>               
    Token NEWRECORD   | <>               
    Token BOXNO       | <TEXT,BOLD,RED>  E45
    Token ACREF       | <TEXT,BOLD>      1004
    Token DESCTEXT    | <TEXT>           BR(ER) Working Timetable: Passenger Trains: Section 
    Token DESCTEXT    | <TEXT,BOLD>      A
    Token DESCTEXT    | <TEXT>           : Kings Cross — Doncaster, 10
    Token DESCTEXT    | <TEXT,SUPER>     th
    Token DESCTEXT    | <TEXT>           &nbsp;September&nbsp;
    Token DESCTEXT    | <TEXT>           1962—16th June 1963
    Token EOP         | <>               
    Token DESCTEXT    | <TEXT,BOLD,SMALL> GERS Acquisition
    Token EOP         | <>               
    Token ENDRECORD   | <>               
    Token NEWRECORD   | <>               
    Token BOXNO       | <TEXT,BOLD,RED>  E45
    Token ACREF       | <TEXT,BOLD>      1005
    Token DESCTEXT    | <TEXT>           BR(ER) Working Timetable: Passenger Trains: Section 
    Token DESCTEXT    | <TEXT,BOLD>      B
    Token DESCTEXT    | <TEXT>           : Kings Cross Suburba
    Token DESCTEXT    | <TEXT>           n District; 12
    Token DESCTEXT    | <TEXT,SUPER>     th
    Token DESCTEXT    | <TEXT>           &nbsp;
    Token DESCTEXT    | <TEXT>           September 1960—11th June 1962
    Token EOP         | <>               
    Token DESCTEXT    | <TEXT,BOLD,SMALL> GERS Acquisition
    Token EOP         | <>               
    Token ENDRECORD   | <>               
    Token NEWRECORD   | <>               
    Token BOXNO       | <TEXT,BOLD,RED>  E45
    Token ACREF       | <TEXT,BOLD>      1006
    Token DESCTEXT    | <TEXT>           BR(ER) Working Timetable: Passenger Trains: Section 
    Token DESCTEXT    | <TEXT,BOLD>      B
    Token DESCTEXT    | <TEXT>           : Kin
    Token DESCTEXT    | <TEXT>           gs Cross Suburban District; 9
    Token DESCTEXT    | <TEXT,SUPER>     th
    Token DESCTEXT    | <TEXT>           &nbsp;
    Token DESCTEXT    | <TEXT>           September 1963 — 14th June 1964
    Token EOP         | <>               
    Token DESCTEXT    | <TEXT,BOLD,SMALL> GERS Acquisition
    Token EOP         | <>               
    Token ENDRECORD   | <>               
    Token NEWRECORD   | <>               
    Token BOXNO       | <TEXT,BOLD,RED>  E45
    Token ACREF       | <TEXT,BOLD>      1007
    Token DESCTEXT    | <TEXT>           BR(ER) Working Timetable: Passenger Trains: Section 
    Token DESCTEXT    | <TEXT,BOLD>      B
    Token DESCTEXT    | <TEXT>           : King
    Token DESCTEXT    | <TEXT>           s Cross Suburban District; 18
    Token DESCTEXT    | <TEXT,SUPER>     th
    Token DESCTEXT    | <TEXT>           &nbsp;April&nbsp;
    Token DESCTEXT    | <TEXT>           1966 — 5th March 1967
    Token EOP         | <>               
    Token DESCTEXT    | <TEXT,BOLD,SMALL> GERS Acquisition
    Token EOP         | <>               
    Token ENDRECORD   | <>               
    Token NEWRECORD   | <>               
    Token BOXNO       | <TEXT,BOLD,RED>  E45
    Token ACREF       | <TEXT,BOLD>      1008
    Token DESCTEXT    | <TEXT>           BR(ER) Working Timetable: Passenger Trains: Section 
    Token DESCTEXT    | <TEXT,BOLD>      B
    Token DESCTEXT    | <TEXT>           : Kin
    Token DESCTEXT    | <TEXT>           gs Cross Suburban District; 6
    Token DESCTEXT    | <TEXT,SUPER>     th
    Token DESCTEXT    | <TEXT>           &nbsp;March&nbsp;
    Token DESCTEXT    | <TEXT>           1967 — 5th May 1968
    Token EOP         | <>               
    Token DESCTEXT    | <TEXT,BOLD,SMALL> GERS Acquisition
    Token EOP         | <>               
    Token ENDRECORD   | <>               
    Token NEWRECORD   | <>               
    Token BOXNO       | <TEXT,BOLD,RED>  E45
    Token ACREF       | <TEXT,BOLD>      1009
    Token DESCTEXT    | <TEXT>           BR(ER) Working Timetable: Passenger Trains: Section 
    Token DESCTEXT    | <TEXT,BOLD>      D
    Token DESCTEXT    | <TEXT>           : Lincoln Area; 18 June 1962 —9&nbsp;
    Token DESCTEXT    | <TEXT>           September 1962
    Token EOP         | <>               
    Token DESCTEXT    | <TEXT,BOLD,SMALL> GERS Acquisition
    Token EOP         | <>               
    Token ENDRECORD   | <>               
    Token NEWRECORD   | <>               
    Token BOXNO       | <TEXT,BOLD,RED>  E45
    Token ACREF       | <TEXT,BOLD>      1010
    Token DESCTEXT    | <TEXT>           BR(ER) Working Timetable: Passenger Trains: Section 
    Token DESCTEXT    | <TEXT,BOLD>      D
    Token DESCTEXT    | <TEXT>           : Lincoln Area; 9 September 1963 — 14
    Token DESCTEXT    | <TEXT>           &nbsp;
    Token DESCTEXT    | <TEXT>           June 1964
    Token EOP         | <>               
    Token DESCTEXT    | <TEXT,BOLD,SMALL> GERS Acquisition
    Token EOP         | <>               
    Token ENDRECORD   | <>               
    Token NEWRECORD   | <>               
    Token BOXNO       | <TEXT,BOLD,RED>  E45
    Token ACREF       | <TEXT,BOLD>      1011
    Token DESCTEXT    | <TEXT>           BR(ER) Working Timetable: Passenger Trains: Section 
    Token DESCTEXT    | <TEXT,BOLD>      D
    Token DESCTEXT    | <TEXT>           : 
    Token DESCTEXT    | <TEXT>           Lincoln Area; 18 April 1966 — 5&nbsp;March&nbsp;
    Token DESCTEXT    | <TEXT>           1967
    Token EOP         | <>               
    Token DESCTEXT    | <TEXT,BOLD,SMALL> GERS Acquisition
    Token EOP         | <>               
    Token ENDRECORD   | <>               
    Token NEWRECORD   | <>               
    Token BOXNO       | <TEXT,BOLD,RED>  E45
    Token ACREF       | <TEXT,BOLD>      1012
    Token DESCTEXT    | <TEXT>           BR(ER) Working Timetable: Passenger Trains: Section 
    Token DESCTEXT    | <TEXT,BOLD>      F
    Token DESCTEXT    | <TEXT>           : Cambridge, Ipswich, Norwich & Branches; 17th June 1963 — 14th June 1964
    Token EOP         | <>               
    Token DESCTEXT    | <TEXT,BOLD,SMALL> J. Collins
    Token EOP         | <>               
    Token ENDRECORD   | <>               
    Token NEWRECORD   | <>               
    Token BOXNO       | <TEXT,BOLD,RED>  E45
    Token ACREF       | <TEXT,BOLD>      1013
    Token DESCTEXT    | <TEXT>           BR(ER) Working Timetable: Passenger Trains: Section 
    Token DESCTEXT    | <TEXT,BOLD>      F:
    Token DESCTEXT    | <TEXT>            Cambridge, Ipswich, Norwich & Branches; Supplement No. 3 from 5th September 1966
    Token EOP         | <>               
    Token DESCTEXT    | <TEXT,BOLD,SMALL> GERS Acquisition
    Token EOP         | <>               
    Token ENDRECORD   | <>               
    Token NEWRECORD   | <>               
    Token BOXNO       | <TEXT,BOLD,RED>  E45
    Token ACREF       | <TEXT,BOLD>      1014
    Token DESCTEXT    | <TEXT>           BR(ER) Working Timetable: Passenger Trains: Section 
    Token DESCTEXT    | <TEXT,BOLD>      F
    Token DESCTEXT    | <TEXT>           : Cambridge, Ipswich, Norwich & Branches; 18th April 1966 — 5th March 1967
    Token EOP         | <>               
    Token DESCTEXT    | <TEXT,BOLD,SMALL> GERS Acquisition
    Token EOP         | <>               
    Token ENDRECORD   | <>               
    Token NEWRECORD   | <>               
    Token BOXNO       | <TEXT,BOLD,RED>  E45
    Token ACREF       | <TEXT,BOLD>      1015
    Token DESCTEXT    | <TEXT>           BR(ER) Working Timetable: Passenger Trains: Section 
    Token DESCTEXT    | <TEXT,BOLD>      G
    Token DESCTEXT    | <TEXT>           : Hertford East, Bishops Stortford, Cambridge & Branches: 14th June 1965 — 17th April 1966
                    
    Token EOP         | <>               
    Token DESCTEXT    | <TEXT,BOLD,SMALL> GERS Acquisition
    Token EOP         | <>               
    Token ENDRECORD   | <>               
    Token NEWRECORD   | <>               
    Token BOXNO       | <TEXT,BOLD,RED>  E45
    Token ACREF       | <TEXT,BOLD>      1016
    Token DESCTEXT    | <TEXT>           BR(ER) Working Timetable: Passenger Trains: Section 
    Token DESCTEXT    | <TEXT,BOLD>      G
    Token DESCTEXT    | <TEXT>           : Hertford East, Bishops Stortford, Cambridge & Branches: 18th April 1966 — 5th March 1967
                    
    Token EOP         | <>               
    Token DESCTEXT    | <TEXT,BOLD,SMALL> GERS Acquisition
    Token EOP         | <>               
    Token ENDRECORD   | <>               
    Token NEWRECORD   | <>               
    Token BOXNO       | <TEXT,BOLD,RED>  E45
    Token ACREF       | <TEXT,BOLD>      1017
    Token DESCTEXT    | <TEXT>           BR(ER) Working Timetable: Passenger Trains: Section 
    Token DESCTEXT    | <TEXT,BOLD>      G
    Token DESCTEXT    | <TEXT>           : Hertford East, Bishops Stortford, Cambridge & Branches: Supplement No. 2 from 5th September
                        1966
                    
    Token EOP         | <>               
    Token DESCTEXT    | <TEXT,BOLD,SMALL> GERS Acquisition
    Token EOP         | <>               
    Token EOP         | <>               
    merry-w:gerparsecat ruth$


## Known Issues ##

This is very early code and is only known to do anything useful for the 'Sample Page.docx' file!
