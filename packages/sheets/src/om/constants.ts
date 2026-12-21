/** Excel and Office enumeration constants, as VBA sees them (lower-case keys). */
export const XL: Record<string, number> = {
  // alignment
  xlgeneral: 1, xlleft: -4131, xlcenter: -4108, xlright: -4152, xljustify: -4130, xldistributed: -4117, xlfill: 5,
  xlcenteracrossselection: 7, xltop: -4160, xlbottom: -4107, xlhaligngeneral: 1, xlhalignleft: -4131, xlhaligncenter: -4108,
  xlhalignright: -4152, xlvaligntop: -4160, xlvaligncenter: -4108, xlvalignbottom: -4107,
  // borders
  xldiagonaldown: 5, xldiagonalup: 6, xledgeleft: 7, xledgetop: 8, xledgebottom: 9, xledgeright: 10, xlinsidevertical: 11, xlinsidehorizontal: 12,
  xlcontinuous: 1, xldash: -4115, xldashdot: 4, xldashdotdot: 5, xldot: -4118, xldouble: -4119, xllinestylenone: -4142, xlslantdashdot: 13,
  xlhairline: 1, xlthin: 2, xlmedium: -4138, xlthick: 4,
  xlnone: -4142, xlautomatic: -4105, xlsolid: 1, xlcoloridxnone: -4142, xlcoloridxautomatic: -4105,
  // directions / shifts
  xlup: -4162, xldown: -4121, xltoleft: -4159, xltoright: -4161, xlshiftup: -4162, xlshifttoleft: -4159, xlshiftdown: -4121, xlshifttoright: -4161,
  xlformatfromleftorabove: 0, xlformatfromrightorbelow: 1,
  // sheets / windows
  xlsheetvisible: -1, xlsheethidden: 0, xlsheetveryhidden: 2, xlworksheet: -4167, xlnormalview: 1, xlpagebreakpreview: 2, xlpagelayoutview: 3,
  xlmaximized: -4137, xlminimized: -4140, xlnormal: -4143,
  // calculation
  xlcalculationautomatic: -4105, xlcalculationmanual: -4135, xlcalculationsemiautomatic: 2,
  // page setup
  xlportrait: 1, xllandscape: 2, xlpaperletter: 1, xlpaperlegal: 5, xlpapera4: 9, xlpapera3: 8, xlpaper11x17: 17,
  xldownthenover: 1, xloverthendown: 2, xlprintnocomments: -4142,
  // export
  xltypepdf: 0, xltypexps: 1, xlqualitystandard: 0, xlqualityminimum: 1,
  // shapes
  xlmoveandsize: 1, xlmove: 2, xlfreefloating: 3,
  // validation
  xlvalidateinputonly: 0, xlvalidatewholenumber: 1, xlvalidatedecimal: 2, xlvalidatelist: 3, xlvalidatedate: 4, xlvalidatetime: 5,
  xlvalidatetextlength: 6, xlvalidatecustom: 7, xlvalidalertstop: 1, xlvalidalertwarning: 2, xlvalidalertinformation: 3,
  xlbetween: 1, xlnotbetween: 2, xlequal: 3, xlnotequal: 4, xlgreater: 5, xlless: 6, xlgreaterequal: 7, xllessequal: 8,
  // outline
  xlsummaryabove: 0, xlsummarybelow: 1, xlsummaryonleft: -4131, xlsummaryonright: -4152,
  // file formats
  xlopenxmlworkbook: 51, xlopenxmlworkbookmacroenabled: 52, xlworkbookdefault: 51, xlcsv: 6, xlcsvutf8: 62, xlexcel8: 56, xlworkbooknormal: -4143,
  xldelimited: 1, xlfixedwidth: 2, xltextqualifierdoublequote: 1, xltextqualifiernone: -4142, xlwindows: 2, xlmsdos: 3,
  // paste / find / sort
  xlpasteall: -4104, xlpastevalues: -4163, xlpasteformats: -4122, xlpastecolumnwidths: 8, xlpastevaluesandnumberformats: 12,
  xlvalues: -4163, xlformulas: -4123, xlcomments: -4144, xlwhole: 1, xlpart: 2, xlbyrows: 1, xlbycolumns: 2, xlnext: 1, xlprevious: 2,
  xlascending: 1, xldescending: 2, xlyes: 1, xlno: 2, xlguess: 0, xltoptobottom: 1, xllefttoright: 2, xlsortonvalues: 0,
  // special cells
  xlcelltypeblanks: 4, xlcelltypeconstants: 2, xlcelltypeformulas: -4123, xlcelltypelastcell: 11, xlcelltypevisible: 12,
  // underline
  xlunderlinestylenone: -4142, xlunderlinestylesingle: 2, xlunderlinestyledouble: -4119,
  // patterns
  xlpatternnone: -4142, xlpatternsolid: 1, xlgray25: -4124, xlgray50: -4125, xlgray75: -4126,
  // theme colours
  xlthemecolordark1: 1, xlthemecolorlight1: 2, xlthemecolordark2: 3, xlthemecolorlight2: 4,
  xlthemecoloraccent1: 5, xlthemecoloraccent2: 6, xlthemecoloraccent3: 7, xlthemecoloraccent4: 8, xlthemecoloraccent5: 9, xlthemecoloraccent6: 10,
  // misc
  xlwait: 2, xldefault: -4143, xlibeam: 3, xlnorthwestarrow: 1, xlr1c1: -4150, xla1: 1, xlmaxchange: 0,
  // Office (mso) shapes
  msoshaperectangle: 1, msoshapeparallelogram: 2, msoshapetrapezoid: 3, msoshapediamond: 4, msoshaperoundedrectangle: 5,
  msoshapeoctagon: 6, msoshapeisoscelestriangle: 7, msoshaperighttriangle: 8, msoshapeoval: 9, msoshapehexagon: 10,
  msoshaperightarrow: 33, msoshapeleftarrow: 34, msoshapeuparrow: 35, msoshapedownarrow: 36, msoshapechevron: 52, msoshapepentagon: 51,
  msotrue: -1, msofalse: 0, msoctrue: 1, msotextorientationhorizontal: 1,
  msoanchortop: 1, msoanchormiddle: 3, msoanchorbottom: 4, msoaligncenter: 2, msoalignleft: 1, msoalignright: 3,
  msoalignmentleft: 1, msoalignmentcenter: 2, msoalignmentright: 3,
  msotextbox: 17, msoautoshape: 1, msoformcontrol: 8, msoline: 9, msopicture: 13,
  msofiledialogfilepicker: 3, msofiledialogfolderpicker: 4, msofiledialogopen: 1, msofiledialogsaveas: 2,
};

/** Excel preset-geometry names for msoAutoShapeType values. */
export const SHAPE_GEOMETRY: Record<number, string> = {
  1: "rect", 2: "parallelogram", 3: "trapezoid", 4: "diamond", 5: "roundRect", 6: "octagon", 7: "triangle", 8: "rtTriangle",
  9: "ellipse", 10: "hexagon", 33: "rightArrow", 34: "leftArrow", 35: "upArrow", 36: "downArrow", 51: "homePlate", 52: "chevron",
};

export const LINE_STYLES: Record<number, string> = { 1: "continuous", [-4115]: "dashed", 4: "dashDot", 5: "dashDotDot", [-4118]: "dotted", [-4119]: "double", 13: "slantDashDot" };
