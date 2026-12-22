// The control's property page (ISpecifyPropertyPages): the dialog resource and
// the control IDs its dialog procedure reads. Shared by geo_ctl.rc (the
// template) and geo_ctl.cpp (the page), so the two cannot drift apart.
#ifndef GEOBOARD_GEO_PROP_H
#define GEOBOARD_GEO_PROP_H

#define IDD_GEOPROP 201

#define IDC_PROP_AX 1001
#define IDC_PROP_AY 1002
#define IDC_PROP_BX 1003
#define IDC_PROP_BY 1004
#define IDC_PROP_CX 1005
#define IDC_PROP_CY 1006
#define IDC_PROP_DX 1007
#define IDC_PROP_DY 1008
#define IDC_PROP_ZOOM 1009
#define IDC_PROP_VCX 1010
#define IDC_PROP_VCY 1011
#define IDC_PROP_SNAP 1012
// Read-only labels (round 0.53.0): the radius of the circle and the
// intersection E, shown beside the fields so the page says what the current
// construction comes to without a script. They are LTEXT, so they send no
// EN_CHANGE and never count as an edit.
#define IDC_PROP_RADIUS 1013
#define IDC_PROP_E 1014
// The second intersection F (0.64.0), shown the same way as E: the two
// coordinates, or none.
#define IDC_PROP_F 1015

// The page dialog's size in dialog units (the template below), used to answer
// PROPPAGEINFO::size. The height is the template's: the last row ends at 164
// DLU (the F row added in 0.64.0), so 168 leaves a little space and the page
// opens fully inside it (finding 80).
#define kPropDluW 194
#define kPropDluH 168

#endif
