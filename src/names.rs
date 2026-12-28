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
    getsaveasfilename global goto_ group hasarray hasformula hasspill hasvbproject_ header headerrowrange height helpcontext
    helpfile hidden horizontalalignment hpagebreaks hwnd hyperlinks id ignoreblank ignorecase incelldropdown inchestopoints indentlevel
    index inputbox inputmessage inputtitle insert interactive interior international intersect italic item items
    iteration key keys lastdllerror left linestyle listcolumns listobject listobjects listrows locked matchcase
    max maxchange maxiterations merge mergearea mergecells min modify move_ multiline name names
    next number numberformat numberformatlocal offset onkey ontime open opentextfile operatingsystem orientation outline
    outlinefont outlinelevel pagebreak pagesetup parent paste pastespecial path pathseparator pattern patterncolor patterncolorindex
    patternthemecolor patterntintandshade phonetic pivottables precisionasdisplayed previous printcommunication printout printpreview protect protectcontents protectstructure
    querytables quit raise range readall readingorder readline readonly ready recentfiles referencestyle refersto
    referstolocal referstorange refreshall remove removeall removeat removeduplicates replace resize reverse row rowheight
    rows run save saveas savecopyas saved savelinkvalues screenupdating scrollarea select selection sendkeys
    setrange shadow shapes sheets sheetsinnewworkbook show showalldata showautofilter showautofilterdropdown showerror showheaders showinput
    showtablestylerowstripes showtotals shrinktofit size sort sortfields sortmethod source speak specialcells speech spillingtorange
    spillparent standardheight standardwidth startuppath statusbar strikethrough style styles subscript superscript tab tablestyle
    test text texttocolumns theme themecolor themefont thisworkbook thousandsseparator tintandshade toarray top totalsrowrange
    transitionexpeval type_ underline undo ungroup union unlist unmerge unprotect updatelinks usedrange usercontrol
    username validation value value2 vbe vbproject version verticalalignment visible volatile vpagebreaks wait
    weight width windows windowstate workbooks worksheet worksheetfunction worksheets wraptext write writeblanklines writeline
}
names! { F:
    abs acos acosh acot acoth address aggregate anchorarray and arabic areas arraytotext
    asin asinh atan atan2 atanh avedev average averagea averageif averageifs base beta_dist
    beta_inv betadist betainv bin2dec bin2hex bin2oct binom_dist binom_dist_range binom_inv binomdist bitand bitlshift
    bitor bitrshift bitxor bycol byrow ceiling ceiling_math ceiling_precise cell char chidist chiinv
    chisq_dist chisq_dist_rt chisq_inv chisq_inv_rt chisq_test chitest choose choosecols chooserows clean code column
    columns combin combina concat concatenate confidence confidence_norm confidence_t convert correl cos cosh
    cot coth count counta countblank countif countifs covar covariance_p covariance_s critbinom csc
    csch cumipmt cumprinc date datedif datevalue daverage day days days360 db dcount
    dcounta ddb dec2bin dec2hex dec2oct decimal degrees delta devsq dget dmax dmin
    dollar dollarde dollarfr dproduct drop dstdev dstdevp dsum dvar dvarp edate effect
    encodeurl eomonth erf erf_precise erfc erfc_precise error_type even exact exp expand expon_dist
    expondist f_dist f_dist_rt f_inv f_inv_rt f_test fact factdouble false_ fdist filter find
    finv fisher fisherinv fixed floor floor_math floor_precise forecast forecast_linear formulatext frequency ftest
    fv fvschedule gamma gamma_dist gamma_inv gammadist gammainv gammaln gammaln_precise gauss gcd geomean
    gestep growth harmean hex2bin hex2dec hex2oct hlookup hour hstack hyperlink hypgeom_dist hypgeomdist
    if_ iferror ifna ifs index indirect int intercept ipmt irr isblank iserr
    iserror iseven isformula islogical isna isnontext isnumber iso_ceiling isodd isomitted isoweeknum ispmt
    isref istext kurt lambda large lcm left len lenb let_ linest ln
    log log10 logest loginv lognorm_dist lognorm_inv lognormdist lookup lower makearray map match_
    max maxa maxifs mdeterm median mid min mina minifs minute minverse mirr
    mmult mod_ mode mode_mult mode_sngl month mround multinomial munit n na negbinom_dist
    negbinomdist networkdays networkdays_intl nominal norm_dist norm_inv norm_s_dist norm_s_inv normdist norminv normsdist normsinv
    not now nper npv numbervalue oct2bin oct2dec oct2hex odd offset or pduration
    pearson percentile percentile_exc percentile_inc percentof percentrank percentrank_exc percentrank_inc permut permutationa phi pi
    pmt poisson poisson_dist power ppmt prob product proper pv quartile quartile_exc quartile_inc
    quotient radians rand randarray randbetween rank rank_avg rank_eq rate reduce regexextract regexreplace
    regextest replace rept right roman round rounddown roundup row rows rri rsq
    scan search sec sech second sequence seriessum sheet sheets sign sin single
    sinh skew skew_p sln slope small sort sortby sqrt sqrtpi standardize stdev
    stdev_p stdev_s stdeva stdevp stdevpa steyx substitute subtotal sum sumif sumifs sumproduct
    sumsq sumx2my2 sumx2py2 sumxmy2 switch syd t t_dist t_dist_2t t_dist_rt t_inv t_inv_2t
    t_test take tan tanh tdist text textafter textbefore textjoin textsplit time timevalue
    tinv tocol today torow transpose trend trim trimmean trimrange true_ trunc ttest
    type_ unichar unicode unique upper value valuetotext var var_p var_s vara varp
    varpa vdb vlookup vstack weekday weeknum weibull weibull_dist workday workday_intl wrapcols wraprows
    xirr xlookup xmatch xnpv xor year yearfrac z_test ztest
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
