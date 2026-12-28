//! Written by tools/names.py: the names that the program knows.
#![allow(non_camel_case_types)]

macro_rules! names {
    ($t:ident: $($n:ident)*) => {
        #[derive(Clone, Copy, PartialEq, Eq, Debug)]
        #[repr(u16)]
        pub enum $t { $($n,)* other }
        impl $t {
            /// The list is sorted, so half of it goes away with every look.
            pub fn lookup_name(s: &str) -> $t {
                const L: &[(&str, $t)] = &[$((stringify!($n), $t::$n)),*];
                L.binary_search_by(|x| x.0.trim_end_matches('_').cmp(s)).map_or($t::other, |i| L[i].1)
            }
        }
    };
}
names! { N:
    activate activecell activesheet activewindow activeworkbook add add2 addcomment addindent addins address addresslocal
    alertbeforeoverwriting application apply applyfilter areas asktoupdatelinks atendofstream autocorrect autofill autofilter autofiltermode autofit
    automationsecurity bold borderaround borders build buildpath builtindocumentproperties calculate calculatebeforesave calculatefull calculatefullrebuild calculation
    caller caption cells centimeterstopoints characters chartobjects checkcompatibility clear clearcomments clearcontents clearformats clearhyperlinks
    clearnotes clearoutline close codename color colorindex column columns columnwidth commandbars comment comments
    comparemode connections contains convertformula copy copyfile copyobjectswithcells count countlarge createfolder createtextfile currentarray
    currentregion cursor customdocumentproperties customproperties customviews cut cutcopymode databodyrange date1904 decimalseparator defaultfilepath delete
    deletefile description dirty displayalerts displayformat displayformulabar displayfullscreen displayname displaypagebreaks displayscrollbars displaystatusbar enableanimations
    enableautofilter enablecalculation enablecancelkey enableevents enableoutlining enableselection end entirecolumn entirerow err errorcheckingoptions errormessage
    errors errortitle evaluate execute exists exportasfixedformat fileexists fileformat filldown fillleft fillright fillup
    filtermode find findnext findprevious folderexists font fontstyle forcefullcalculation formatconditions formula formula1 formula2
    formula2r1c1 formulaarray formulahidden formulalocal formular1c1 formular1c1local fullname getbasename getextensionname getfilename getopenfilename getparentfoldername
    getsaveasfilename global goto_ group hasarray hasformula hasvbproject_ header headerrowrange height helpcontext helpfile
    hidden horizontalalignment hpagebreaks hwnd hyperlinks id ignoreblank ignorecase incelldropdown inchestopoints indentlevel index
    inputbox inputmessage inputtitle insert interactive interior international intersect italic item items iteration
    key keys lastdllerror left linestyle listcolumns listobject listobjects listrows locked matchcase max
    maxchange maxiterations merge mergearea mergecells min modify move_ multiline name names next
    number numberformat numberformatlocal offset onkey ontime open opentextfile operatingsystem orientation outline outlinefont
    outlinelevel pagebreak pagesetup parent paste pastespecial path pathseparator pattern patterncolor patterncolorindex patternthemecolor
    patterntintandshade phonetic pivottables precisionasdisplayed previous printcommunication printout printpreview protect protectcontents protectstructure querytables
    quit raise range readall readingorder readline readonly ready recentfiles referencestyle refersto referstolocal
    referstorange refreshall remove removeall removeat removeduplicates replace resize reverse row rowheight rows
    run save saveas savecopyas saved savelinkvalues screenupdating scrollarea select selection sendkeys setrange
    shadow shapes sheets sheetsinnewworkbook show showalldata showautofilter showautofilterdropdown showerror showheaders showinput showtablestylerowstripes
    showtotals shrinktofit size sort sortfields sortmethod source speak specialcells speech standardheight standardwidth
    startuppath statusbar strikethrough style styles subscript superscript tab tablestyle test text texttocolumns
    theme themecolor themefont thisworkbook thousandsseparator tintandshade toarray top totalsrowrange transitionexpeval type_ underline
    undo ungroup union unlist unmerge unprotect updatelinks usedrange usercontrol username validation value
    value2 vbe vbproject version verticalalignment visible volatile vpagebreaks wait weight width windows
    windowstate workbooks worksheet worksheetfunction worksheets wraptext write writeblanklines writeline
}
names! { F:
    abs acos address aggregate and areas asin atan atan2 average averagea averageif
    averageifs bin2dec bitand bitor bitxor ceiling ceiling_math char choose clean code column
    columns combin concat concatenate correl cos cosh count counta countblank countif countifs
    date datedif datevalue day days days360 dec2bin dec2hex degrees dollar edate eomonth
    error_type even exact exp fact false_ filter find fixed floor floor_math forecast
    forecast_linear fv gcd geomean hex2dec hlookup hour if_ iferror ifna ifs index
    indirect int intercept ipmt irr isblank iserr iserror iseven islogical isna isnontext
    isnumber isodd isoweeknum isref istext large lcm left len let_ ln log
    log10 lookup lower match_ max maxifs median mid min minifs minute mmult
    mod_ mode mode_sngl month mround n na networkdays norm_dist norm_s_dist norm_s_inv normsdist
    normsinv not now nper npv numbervalue odd offset or percentile percentile_inc permut
    pi pmt power ppmt product proper pv quartile quartile_inc quotient radians rand
    randbetween rank rank_eq rate replace rept right round rounddown roundup row rows
    rsq search second sequence sign sin sinh sln slope small sort sqrt
    stdev stdev_p stdev_s stdevp substitute subtotal sum sumif sumifs sumproduct sumsq switch
    t tan tanh text textjoin time timevalue today transpose trim true_ trunc
    type_ unichar unicode unique upper value var var_p var_s varp vlookup weekday
    weeknum workday xlookup xmatch xnpv xor year yearfrac
}
names! { G:
    abs appactivate array asc ascw atn beep callbyname cbool cbyte ccur cdate
    cdbl cdec chdir chdrive choose chr chrw cint clng clnglng clngptr cos
    createobject csng cstr curdir cvar cvdate cverr date dateadd datediff datepart dateserial
    datevalue day declared dir doevents environ eof error exp filecopy filelen filter
    fix format formatcurrency formatdatetime formatnumber formatpercent freefile getattr getobject hex hour iif
    input inputbox instr instrrev int isarray isdate isempty iserror ismissing isnull isnumeric
    isobject join kill lbound lcase left len lenb loc lof log ltrim
    mid minute mkdir month monthname msgbox name_as now oct qbcolor randomize replace
    rgb right rmdir rnd round rtrim second sendkeys setattr sgn shell sin
    space split sqr str strcomp strconv string strreverse switch tan time timer
    timeserial timevalue trim typename ubound ucase val vartype weekday weekdayname year
}
