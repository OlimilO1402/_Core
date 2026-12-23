Attribute VB_Name = "MDIN6164Colors"
Option Explicit
Public Enum ED61641Color
    ColorDIN61641_0111 = &HDDE2E7
    ColorDIN61641_0121 = &HCFE1E7
    ColorDIN61641_0131 = &HBDDFEA
    ColorDIN61641_0141 = &HA8DFEB
    ColorDIN61641_0151 = &H8FDFED
    ColorDIN61641_0161 = &H5FDEEC
    ColorDIN61641_0112 = &HC5C9CE
    ColorDIN61641_0122 = &HB7C9CF
    ColorDIN61641_0132 = &HA9C9D0
    ColorDIN61641_0142 = &H95C8D2
    ColorDIN61641_0152 = &H7DC6D2
    ColorDIN61641_0162 = &H53C6D4
    ColorDIN61641_0113 = &HB0B3B6
    ColorDIN61641_0123 = &HA3B3B8
    ColorDIN61641_0133 = &H95B2BA
    ColorDIN61641_0143 = &H82B1B8
    ColorDIN61641_0153 = &H6CB0BA
    ColorDIN61641_0163 = &H46B0BB
    ColorDIN61641_0114 = &H9A9EA1
    ColorDIN61641_0124 = &H919D9F
    ColorDIN61641_0134 = &H829BA3
    ColorDIN61641_0144 = &H759BA3
    ColorDIN61641_0154 = &H5E9CA3
    ColorDIN61641_0115 = &H888B8A
    ColorDIN61641_0125 = &H7F8890
    ColorDIN61641_0135 = &H738A90
    ColorDIN61641_0145 = &H648992
    ColorDIN61641_0116 = &H75757C
    ColorDIN61641_0126 = &H6C777A
    ColorDIN61641_0136 = &H617878
    ColorDIN61641_0117 = &H636760
    ColorDIN61641_0127 = &H5D6763
    ColorDIN61641_0211 = &HDCDFE8
    ColorDIN61641_0221 = &HCBDCED
    ColorDIN61641_0231 = &HB9D8F1
    ColorDIN61641_0241 = &HA2D6F1
    ColorDIN61641_0251 = &H84D3F3
    ColorDIN61641_0261 = &H49D0F4
    ColorDIN61641_0212 = &HC4C8D1
    ColorDIN61641_0222 = &HB5C4D4
    ColorDIN61641_0232 = &HA4C2D5
    ColorDIN61641_0242 = &H91BED8
    ColorDIN61641_0252 = &H76BDD8
    ColorDIN61641_0262 = &H40B9DB
    ColorDIN61641_0213 = &HADB2B7
    ColorDIN61641_0223 = &HA0AEBC
    ColorDIN61641_0233 = &H91ACBF
    ColorDIN61641_0243 = &H80A9BF
    ColorDIN61641_0253 = &H67A7C1
    ColorDIN61641_0214 = &H999BA2
    ColorDIN61641_0224 = &H8D99A6
    ColorDIN61641_0234 = &H8098A6
    ColorDIN61641_0244 = &H7095A8
    ColorDIN61641_0254 = &H5992AA
    ColorDIN61641_0215 = &H878790
    ColorDIN61641_0225 = &H7D8692
    ColorDIN61641_0235 = &H728393
    ColorDIN61641_0245 = &H618195
    ColorDIN61641_0216 = &H74757D
    ColorDIN61641_0226 = &H6C737D
    ColorDIN61641_0236 = &H5E747D
    ColorDIN61641_0217 = &H616762
    ColorDIN61641_0227 = &H59616A
    ColorDIN61641_0311 = &HDBDCEC
    ColorDIN61641_0321 = &HC9D6F1
    ColorDIN61641_0331 = &HB5D0F5
    ColorDIN61641_0341 = &H9DC9F8
    ColorDIN61641_0351 = &H7FC5F9
    ColorDIN61641_0361 = &H3FBFFA
    ColorDIN61641_0312 = &HC2C5D3
    ColorDIN61641_0322 = &HB3BFD8
    ColorDIN61641_0332 = &HA0BADB
    ColorDIN61641_0342 = &H8CB5DE
    ColorDIN61641_0352 = &H71AFDF
    ColorDIN61641_0362 = &H38A9DF
    ColorDIN61641_0313 = &HADAFB9
    ColorDIN61641_0323 = &H9FA9BF
    ColorDIN61641_0333 = &H8FA4C2
    ColorDIN61641_0343 = &H7C9FC4
    ColorDIN61641_0353 = &H6199C6
    ColorDIN61641_0314 = &H989AA3
    ColorDIN61641_0324 = &H8C96A7
    ColorDIN61641_0334 = &H7E90AC
    ColorDIN61641_0344 = &H6B8DAE
    ColorDIN61641_0354 = &H5487B0
    ColorDIN61641_0315 = &H888592
    ColorDIN61641_0325 = &H7B8294
    ColorDIN61641_0335 = &H6D7F95
    ColorDIN61641_0345 = &H5F7A97
    ColorDIN61641_0316 = &H73727E
    ColorDIN61641_0326 = &H696F7F
    ColorDIN61641_0336 = &H606D81
    ColorDIN61641_0317 = &H616167
    ColorDIN61641_0327 = &H59616A
    ColorDIN61641_0411 = &HDADAED
    ColorDIN61641_0421 = &HC6D1F4
    ColorDIN61641_0431 = &HB2C9F8
    ColorDIN61641_0441 = &H9AC1F8
    ColorDIN61641_0451 = &H7DB9FB
    ColorDIN61641_0461 = &H46B1FA
    ColorDIN61641_0412 = &HC1C2D4
    ColorDIN61641_0422 = &HB1BADA
    ColorDIN61641_0432 = &H9DB3DE
    ColorDIN61641_0442 = &H89ABE0
    ColorDIN61641_0452 = &H6FA4E2
    ColorDIN61641_0413 = &HABABBC
    ColorDIN61641_0423 = &H9DA5C0
    ColorDIN61641_0433 = &H8A9FC3
    ColorDIN61641_0443 = &H7A97C6
    ColorDIN61641_0453 = &H5F92C7
    ColorDIN61641_0414 = &H9798A4
    ColorDIN61641_0424 = &H8992AA
    ColorDIN61641_0434 = &H7C8DAD
    ColorDIN61641_0444 = &H6984B0
    ColorDIN61641_0415 = &H848690
    ColorDIN61641_0425 = &H7A7E95
    ColorDIN61641_0435 = &H697998
    ColorDIN61641_0445 = &H5D739B
    ColorDIN61641_0416 = &H73727E
    ColorDIN61641_0426 = &H696F7F
    ColorDIN61641_0436 = &H5B6884
    ColorDIN61641_0417 = &H616167
    ColorDIN61641_0511 = &HD8D7EF
    ColorDIN61641_0521 = &HC5CBF5
    ColorDIN61641_0531 = &HB1C0F9
    ColorDIN61641_0541 = &H96B6FA
    ColorDIN61641_0551 = &H7CA9FE
    ColorDIN61641_0512 = &HC0BFD6
    ColorDIN61641_0522 = &HAFB5DC
    ColorDIN61641_0532 = &H9BAADF
    ColorDIN61641_0542 = &H86A0E2
    ColorDIN61641_0552 = &H6B98E3
    ColorDIN61641_0513 = &HAAA9BF
    ColorDIN61641_0523 = &H9AA0C4
    ColorDIN61641_0533 = &H8996C7
    ColorDIN61641_0543 = &H758EC9
    ColorDIN61641_0553 = &H6183C9
    ColorDIN61641_0514 = &H9795A8
    ColorDIN61641_0524 = &H898DAD
    ColorDIN61641_0534 = &H7A87AE
    ColorDIN61641_0544 = &H677DB1
    ColorDIN61641_0515 = &H848391
    ColorDIN61641_0525 = &H777C96
    ColorDIN61641_0535 = &H6A739B
    ColorDIN61641_0545 = &H596D9A
    ColorDIN61641_0516 = &H72707D
    ColorDIN61641_0526 = &H676B84
    ColorDIN61641_0517 = &H616167
    ColorDIN61641_0611 = &HD9D5EE
    ColorDIN61641_0621 = &HC4C4F8
    ColorDIN61641_0631 = &HADB6FA
    ColorDIN61641_0612 = &HC1BED5
    ColorDIN61641_0622 = &HADAFDE
    ColorDIN61641_0632 = &H9BA3E2
    ColorDIN61641_0642 = &H8693E3
    ColorDIN61641_0652 = &H6D88E2
    ColorDIN61641_0662 = &H517DE0
    ColorDIN61641_0613 = &HADA9BB
    ColorDIN61641_0623 = &H9999C6
    ColorDIN61641_0633 = &H8990C8
    ColorDIN61641_0643 = &H7783C9
    ColorDIN61641_0653 = &H6078C8
    ColorDIN61641_0614 = &H9894A7
    ColorDIN61641_0624 = &H8689AC
    ColorDIN61641_0634 = &H787FB0
    ColorDIN61641_0644 = &H6773B2
    ColorDIN61641_0615 = &H848092
    ColorDIN61641_0625 = &H767599
    ColorDIN61641_0635 = &H696C9A
    ColorDIN61641_0645 = &H5B619C
    ColorDIN61641_0616 = &H72707D
    ColorDIN61641_0626 = &H656980
    ColorDIN61641_0617 = &H615C6A
    ColorDIN61641_0711 = &HD7D1F3
    ColorDIN61641_0721 = &HC4C0FA
    ColorDIN61641_0712 = &HC0BADA
    ColorDIN61641_0722 = &HB0A9E1
    ColorDIN61641_0732 = &H9B98E4
    ColorDIN61641_0742 = &H8A89E2
    ColorDIN61641_0752 = &H7677E1
    ColorDIN61641_0762 = &H6169DE
    ColorDIN61641_0713 = &HAAA5C0
    ColorDIN61641_0723 = &H9996C7
    ColorDIN61641_0733 = &H8A87C9
    ColorDIN61641_0743 = &H7A78C9
    ColorDIN61641_0753 = &H656AC8
    ColorDIN61641_0714 = &H9692A9
    ColorDIN61641_0724 = &H8884B1
    ColorDIN61641_0734 = &H7976B3
    ColorDIN61641_0744 = &H6B69B1
    ColorDIN61641_0715 = &H828093
    ColorDIN61641_0725 = &H79729B
    ColorDIN61641_0735 = &H696A99
    ColorDIN61641_0716 = &H726D81
    ColorDIN61641_0726 = &H686383
    ColorDIN61641_0736 = &H595B87
    ColorDIN61641_0717 = &H615C6A
    ColorDIN61641_0811 = &HDACFF4
    ColorDIN61641_0821 = &HC9BCF9
    ColorDIN61641_0812 = &HC3B9D9
    ColorDIN61641_0822 = &HB4A8E1
    ColorDIN61641_0832 = &HA495E3
    ColorDIN61641_0842 = &H9384E2
    ColorDIN61641_0852 = &H8670E1
    ColorDIN61641_0813 = &HADA4C0
    ColorDIN61641_0823 = &H9F95C6
    ColorDIN61641_0833 = &H9085C9
    ColorDIN61641_0843 = &H8174C9
    ColorDIN61641_0853 = &H7561C8
    ColorDIN61641_0814 = &H9790AA
    ColorDIN61641_0824 = &H8C81AE
    ColorDIN61641_0834 = &H7F73B3
    ColorDIN61641_0844 = &H7364B1
    ColorDIN61641_0854 = &H6759AF
    ColorDIN61641_0815 = &H867D97
    ColorDIN61641_0825 = &H7B729B
    ColorDIN61641_0835 = &H6F629D
    ColorDIN61641_0816 = &H756D80
    ColorDIN61641_0826 = &H6A6382
    ColorDIN61641_0817 = &H615C6A
    ColorDIN61641_0911 = &HDECFF3
    ColorDIN61641_0912 = &HC6B9DA
    ColorDIN61641_0922 = &HB9A6E0
    ColorDIN61641_0932 = &HAD94E4
    ColorDIN61641_0942 = &H9E83E1
    ColorDIN61641_0952 = &H946DE2
    ColorDIN61641_0913 = &HB0A3C2
    ColorDIN61641_0923 = &HA495C6
    ColorDIN61641_0933 = &H9984C9
    ColorDIN61641_0943 = &H8C74C8
    ColorDIN61641_0953 = &H8360C7
    ColorDIN61641_0914 = &H9A90A9
    ColorDIN61641_0924 = &H9180B0
    ColorDIN61641_0934 = &H8972B4
    ColorDIN61641_0944 = &H7D62B1
    ColorDIN61641_0915 = &H887D96
    ColorDIN61641_0925 = &H7F7299
    ColorDIN61641_0935 = &H75629B
    ColorDIN61641_0916 = &H756D80
    ColorDIN61641_0926 = &H6E6186
    ColorDIN61641_0917 = &H615C6A
    ColorDIN61641_1011 = &HE5D0F1
    ColorDIN61641_1012 = &HCCB9D7
    ColorDIN61641_1022 = &HC7A9DF
    ColorDIN61641_1032 = &HC096E1
    ColorDIN61641_1013 = &HB6A4C0
    ColorDIN61641_1023 = &HB195C6
    ColorDIN61641_1033 = &HAA83C9
    ColorDIN61641_1043 = &HA575C9
    ColorDIN61641_1014 = &HA092A8
    ColorDIN61641_1024 = &H9C81B1
    ColorDIN61641_1034 = &H9673B1
    ColorDIN61641_1044 = &H9263B2
    ColorDIN61641_1015 = &H8B7F93
    ColorDIN61641_1025 = &H887597
    ColorDIN61641_1035 = &H82649C
    ColorDIN61641_1016 = &H7A6E7E
    ColorDIN61641_1026 = &H756182
    ColorDIN61641_1017 = &H69596F
    ColorDIN61641_1067 = &H80808
    ColorDIN61641_1111 = &HEDD0EC
    ColorDIN61641_1112 = &HD4BAD1
    ColorDIN61641_1122 = &HD5A9D6
    ColorDIN61641_1113 = &HBCA4BA
    ColorDIN61641_1123 = &HBC95BE
    ColorDIN61641_1133 = &HBD86BF
    ColorDIN61641_1114 = &HA592A2
    ColorDIN61641_1124 = &HA782A7
    ColorDIN61641_1134 = &HA777A8
    ColorDIN61641_1144 = &HA768A9
    ColorDIN61641_1115 = &H947F8E
    ColorDIN61641_1125 = &H927492
    ColorDIN61641_1135 = &H926495
    ColorDIN61641_1145 = &H945795
    ColorDIN61641_1116 = &H7E6D7B
    ColorDIN61641_1126 = &H7E637E
    ColorDIN61641_1117 = &H6B5C67
    ColorDIN61641_1211 = &HEECDE0
    ColorDIN61641_1212 = &HD5B7C8
    ColorDIN61641_1222 = &HD5A7C4
    ColorDIN61641_1213 = &HBDA3B1
    ColorDIN61641_1223 = &HBD94AD
    ColorDIN61641_1233 = &HBF85AC
    ColorDIN61641_1214 = &HA7919C
    ColorDIN61641_1224 = &HA88299
    ColorDIN61641_1234 = &HA87497
    ColorDIN61641_1244 = &HA96299
    ColorDIN61641_1215 = &H937D89
    ColorDIN61641_1225 = &H947186
    ColorDIN61641_1235 = &H946386
    ColorDIN61641_1245 = &H945781
    ColorDIN61641_1216 = &H7E6A77
    ColorDIN61641_1226 = &H7F6173
    ColorDIN61641_1217 = &H6D5961
    ColorDIN61641_1311 = &HEDCCD7
    ColorDIN61641_1312 = &HD5B6C0
    ColorDIN61641_1322 = &HD7A5B6
    ColorDIN61641_1313 = &HBDA2A9
    ColorDIN61641_1323 = &HBE939F
    ColorDIN61641_1333 = &HBE829D
    ColorDIN61641_1314 = &HA88F95
    ColorDIN61641_1324 = &HA87F90
    ColorDIN61641_1334 = &HA87587
    ColorDIN61641_1315 = &H937D82
    ColorDIN61641_1325 = &H946F7D
    ColorDIN61641_1335 = &H936375
    ColorDIN61641_1316 = &H7E6974
    ColorDIN61641_1326 = &H7F6169
    ColorDIN61641_1317 = &H6D5961
    ColorDIN61641_1411 = &HEDCDD2
    ColorDIN61641_1412 = &HD5B7B8
    ColorDIN61641_1422 = &HD6A6AB
    ColorDIN61641_1413 = &HBCA1A4
    ColorDIN61641_1423 = &HBE9396
    ColorDIN61641_1433 = &HC0848D
    ColorDIN61641_1414 = &HA88F91
    ColorDIN61641_1424 = &HA78084
    ColorDIN61641_1434 = &HA9767B
    ColorDIN61641_1444 = &HA96A74
    ColorDIN61641_1415 = &H937C7F
    ColorDIN61641_1425 = &H946F74
    ColorDIN61641_1435 = &H95636B
    ColorDIN61641_1416 = &H7E6A6E
    ColorDIN61641_1426 = &H7F5E63
    ColorDIN61641_1417 = &H6D5C59
    ColorDIN61641_1511 = &HEFCECD
    ColorDIN61641_1512 = &HD5B7B7
    ColorDIN61641_1522 = &HD7A7A4
    ColorDIN61641_1532 = &HD79994
    ColorDIN61641_1513 = &HBEA29F
    ColorDIN61641_1523 = &HBE958F
    ColorDIN61641_1533 = &HBF8981
    ColorDIN61641_1543 = &HC07D73
    ColorDIN61641_1553 = &HC07461
    ColorDIN61641_1514 = &HA8908D
    ColorDIN61641_1524 = &HA7827E
    ColorDIN61641_1534 = &HA97770
    ColorDIN61641_1544 = &HA9715B
    ColorDIN61641_1554 = &HAA6256
    ColorDIN61641_1515 = &H937D7B
    ColorDIN61641_1525 = &H94726D
    ColorDIN61641_1535 = &H956763
    ColorDIN61641_1516 = &H7D6D68
    ColorDIN61641_1526 = &H7F615B
    ColorDIN61641_1517 = &H6D5C59
    ColorDIN61641_1611 = &HEDCFCC
    ColorDIN61641_1612 = &HD5B9B2
    ColorDIN61641_1622 = &HD6A99F
    ColorDIN61641_1632 = &HD79E8C
    ColorDIN61641_1613 = &HBCA39C
    ColorDIN61641_1623 = &HBE958A
    ColorDIN61641_1633 = &HBE8B75
    ColorDIN61641_1643 = &HC08267
    ColorDIN61641_1614 = &HA89288
    ColorDIN61641_1624 = &HA7837B
    ColorDIN61641_1634 = &HA97D64
    ColorDIN61641_1644 = &HA9734D
    ColorDIN61641_1654 = &HA96D39
    ColorDIN61641_1615 = &H937D7B
    ColorDIN61641_1625 = &H94726D
    ColorDIN61641_1635 = &H956957
    ColorDIN61641_1645 = &H95644D
    ColorDIN61641_1616 = &H7D6D68
    ColorDIN61641_1626 = &H7F615B
    ColorDIN61641_1617 = &H6D5C59
    ColorDIN61641_1711 = &HEDD4C7
    ColorDIN61641_1721 = &HEFC8B0
    ColorDIN61641_1731 = &HEFBE90
    ColorDIN61641_1712 = &HD4BCB3
    ColorDIN61641_1722 = &HD5B196
    ColorDIN61641_1732 = &HD6A87F
    ColorDIN61641_1742 = &HD6A053
    ColorDIN61641_1752 = &HD7993A
    ColorDIN61641_1713 = &HBCA79C
    ColorDIN61641_1723 = &HBE9C8A
    ColorDIN61641_1733 = &HBE9571
    ColorDIN61641_1743 = &HBE8E4F
    ColorDIN61641_1753 = &HBF8835
    ColorDIN61641_1714 = &HA79488
    ColorDIN61641_1724 = &HA78C73
    ColorDIN61641_1734 = &HA9825D
    ColorDIN61641_1744 = &HA97D45
    ColorDIN61641_1715 = &H928274
    ColorDIN61641_1725 = &H937868
    ColorDIN61641_1735 = &H957546
    ColorDIN61641_1745 = &H956D3F
    ColorDIN61641_1716 = &H7E7161
    ColorDIN61641_1726 = &H7F6757
    ColorDIN61641_1717 = &H6D5C59
    ColorDIN61641_1811 = &HEDD8C9
    ColorDIN61641_1821 = &HEDD1B0
    ColorDIN61641_1831 = &HEFCB86
    ColorDIN61641_1812 = &HD4C1B4
    ColorDIN61641_1822 = &HD5BA96
    ColorDIN61641_1832 = &HD6B577
    ColorDIN61641_1842 = &HD6AF46
    ColorDIN61641_1813 = &HBCAB9C
    ColorDIN61641_1823 = &HBDA585
    ColorDIN61641_1833 = &HBD9F6F
    ColorDIN61641_1843 = &HBD9A46
    ColorDIN61641_1814 = &HA6968A
    ColorDIN61641_1824 = &HA69273
    ColorDIN61641_1834 = &HA78C59
    ColorDIN61641_1844 = &HA88836
    ColorDIN61641_1815 = &H93837A
    ColorDIN61641_1825 = &H927F61
    ColorDIN61641_1835 = &H947A46
    ColorDIN61641_1845 = &H947935
    ColorDIN61641_1816 = &H7D7365
    ColorDIN61641_1826 = &H7E6D53
    ColorDIN61641_1836 = &H7F6943
    ColorDIN61641_1817 = &H6B6150
    ColorDIN61641_1911 = &HECDFCC
    ColorDIN61641_1921 = &HECDCB3
    ColorDIN61641_1912 = &HD3C8B5
    ColorDIN61641_1922 = &HD3C69D
    ColorDIN61641_1932 = &HD5C47E
    ColorDIN61641_1942 = &HD4C041
    ColorDIN61641_1913 = &HBCB1A0
    ColorDIN61641_1923 = &HBCAE8E
    ColorDIN61641_1933 = &HBCAD6F
    ColorDIN61641_1943 = &HBCAC40
    ColorDIN61641_1914 = &HA69B8D
    ColorDIN61641_1924 = &HA6997D
    ColorDIN61641_1934 = &HA89954
    ColorDIN61641_1944 = &HA59733
    ColorDIN61641_1915 = &H92897D
    ColorDIN61641_1925 = &H928863
    ColorDIN61641_1935 = &H92874D
    ColorDIN61641_1945 = &H938335
    ColorDIN61641_1916 = &H7E746A
    ColorDIN61641_1926 = &H7D7753
    ColorDIN61641_1936 = &H7D7343
    ColorDIN61641_1917 = &H6A6457
    ColorDIN61641_2011 = &HEBE4D2
    ColorDIN61641_2021 = &HEBE6BA
    ColorDIN61641_2012 = &HD2CCB9
    ColorDIN61641_2022 = &HD1CCA7
    ColorDIN61641_2032 = &HD0CD87
    ColorDIN61641_2013 = &HBAB5A5
    ColorDIN61641_2023 = &HB9B592
    ColorDIN61641_2033 = &HB8B67B
    ColorDIN61641_2043 = &HB7B644
    ColorDIN61641_2014 = &HA4A08E
    ColorDIN61641_2024 = &HA49F7F
    ColorDIN61641_2034 = &HA1A068
    ColorDIN61641_2044 = &HA2A041
    ColorDIN61641_2015 = &H908C7D
    ColorDIN61641_2025 = &H8F8D70
    ColorDIN61641_2035 = &H8E8D50
    ColorDIN61641_2045 = &H8E8C3C
    ColorDIN61641_2016 = &H7D7A6A
    ColorDIN61641_2026 = &H7D7A5F
    ColorDIN61641_2036 = &H7B7A4B
    ColorDIN61641_2017 = &H6A6457
    ColorDIN61641_2111 = &HE6E4D3
    ColorDIN61641_2121 = &HE1E6C0
    ColorDIN61641_2112 = &HCDCCBB
    ColorDIN61641_2122 = &HC9CEA9
    ColorDIN61641_2132 = &HC3CE94
    ColorDIN61641_2142 = &HC0D06B
    ColorDIN61641_2113 = &HB7B5A5
    ColorDIN61641_2123 = &HB3B795
    ColorDIN61641_2133 = &HAEB97F
    ColorDIN61641_2143 = &HA9B961
    ColorDIN61641_2153 = &HA3B73C
    ColorDIN61641_2114 = &H9F9F92
    ColorDIN61641_2124 = &H9CA183
    ColorDIN61641_2134 = &H99A273
    ColorDIN61641_2144 = &H95A24D
    ColorDIN61641_2154 = &H90A038
    ColorDIN61641_2115 = &H8E8C7E
    ColorDIN61641_2125 = &H898D73
    ColorDIN61641_2135 = &H868E63
    ColorDIN61641_2145 = &H818E46
    ColorDIN61641_2155 = &H7E8E32
    ColorDIN61641_2116 = &H7A7A6C
    ColorDIN61641_2126 = &H787961
    ColorDIN61641_2136 = &H757956
    ColorDIN61641_2117 = &H686459
    ColorDIN61641_2211 = &HE3E5D7
    ColorDIN61641_2221 = &HDBE6C9
    ColorDIN61641_2212 = &HCACCC0
    ColorDIN61641_2222 = &HC1CDB4
    ColorDIN61641_2232 = &HBACFA5
    ColorDIN61641_2242 = &HB1D093
    ColorDIN61641_2213 = &HB4B5A8
    ColorDIN61641_2223 = &HACB69F
    ColorDIN61641_2233 = &HA4B891
    ColorDIN61641_2243 = &H9EB97F
    ColorDIN61641_2253 = &H95B969
    ColorDIN61641_2263 = &H8AB953
    ColorDIN61641_2214 = &H9F9F95
    ColorDIN61641_2224 = &H97A18A
    ColorDIN61641_2234 = &H92A17F
    ColorDIN61641_2244 = &H8BA36F
    ColorDIN61641_2254 = &H81A25F
    ColorDIN61641_2264 = &H79A441
    ColorDIN61641_2215 = &H8B8C7F
    ColorDIN61641_2225 = &H868B7C
    ColorDIN61641_2235 = &H7F8E6B
    ColorDIN61641_2245 = &H7A905E
    ColorDIN61641_2255 = &H738F48
    ColorDIN61641_2216 = &H79796F
    ColorDIN61641_2226 = &H737D60
    ColorDIN61641_2236 = &H6F7B60
    ColorDIN61641_2246 = &H697B51
    ColorDIN61641_2217 = &H636955
    ColorDIN61641_2311 = &HE1E5DA
    ColorDIN61641_2321 = &HD6E6D2
    ColorDIN61641_2331 = &HC9E8C9
    ColorDIN61641_2312 = &HC9CCC5
    ColorDIN61641_2322 = &HBECEBB
    ColorDIN61641_2332 = &HB2CFB1
    ColorDIN61641_2342 = &HA7CFA9
    ColorDIN61641_2352 = &H99D19F
    ColorDIN61641_2362 = &H87D195
    ColorDIN61641_2313 = &HB2B5AE
    ColorDIN61641_2323 = &HA9B6A5
    ColorDIN61641_2333 = &H9DB89D
    ColorDIN61641_2343 = &H94B895
    ColorDIN61641_2353 = &H86B98A
    ColorDIN61641_2363 = &H7ABA7F
    ColorDIN61641_2314 = &H9DA099
    ColorDIN61641_2324 = &H95A092
    ColorDIN61641_2334 = &H8BA289
    ColorDIN61641_2344 = &H80A381
    ColorDIN61641_2354 = &H77A47C
    ColorDIN61641_2364 = &H69A473
    ColorDIN61641_2315 = &H8A8D84
    ColorDIN61641_2325 = &H818C7F
    ColorDIN61641_2335 = &H7A8C77
    ColorDIN61641_2345 = &H728F6E
    ColorDIN61641_2355 = &H67906B
    ColorDIN61641_2316 = &H797874
    ColorDIN61641_2326 = &H717B6A
    ColorDIN61641_2336 = &H69796B
    ColorDIN61641_2346 = &H617C5F
    ColorDIN61641_2317 = &H636760
    ColorDIN61641_2411 = &HDFE4E2
    ColorDIN61641_2421 = &HD2E5DE
    ColorDIN61641_2431 = &HC2E6DD
    ColorDIN61641_2441 = &HB1E7DA
    ColorDIN61641_2451 = &H99E7D9
    ColorDIN61641_2412 = &HC7CCC9
    ColorDIN61641_2422 = &HBBCCC6
    ColorDIN61641_2432 = &HADCEC5
    ColorDIN61641_2442 = &H9CCEC0
    ColorDIN61641_2452 = &H88CFBE
    ColorDIN61641_2462 = &H6CD0BB
    ColorDIN61641_2413 = &HB1B5B3
    ColorDIN61641_2423 = &HA6B5B1
    ColorDIN61641_2433 = &H99B8AC
    ColorDIN61641_2443 = &H8AB7AB
    ColorDIN61641_2453 = &H78B8A9
    ColorDIN61641_2463 = &H5CB8A5
    ColorDIN61641_2414 = &H9C9F9E
    ColorDIN61641_2424 = &H93A09A
    ColorDIN61641_2434 = &H88A299
    ColorDIN61641_2444 = &H79A099
    ColorDIN61641_2454 = &H68A393
    ColorDIN61641_2464 = &H4FA392
    ColorDIN61641_2415 = &H8A8C88
    ColorDIN61641_2425 = &H808C89
    ColorDIN61641_2435 = &H778E84
    ColorDIN61641_2445 = &H698C86
    ColorDIN61641_2455 = &H598F7F
    ColorDIN61641_2416 = &H757775
    ColorDIN61641_2426 = &H6D7973
    ColorDIN61641_2436 = &H647A71
    ColorDIN61641_2417 = &H636760
End Enum

Public Function ED61641Color_GetRGBByIndices(ByVal i1 As Long, ByVal i2 As Long, ByVal i3 As Long) As Long 'RGBA
    Select Case i1
    Case 1:  ED61641Color_GetRGBByIndices = ED61641Color_GetRGBIndex01(i2, i3)
    Case 2:  ED61641Color_GetRGBByIndices = ED61641Color_GetRGBIndex02(i2, i3)
    Case 3:  ED61641Color_GetRGBByIndices = ED61641Color_GetRGBIndex03(i2, i3)
    Case 4:  ED61641Color_GetRGBByIndices = ED61641Color_GetRGBIndex04(i2, i3)
    Case 5:  ED61641Color_GetRGBByIndices = ED61641Color_GetRGBIndex05(i2, i3)
    Case 6:  ED61641Color_GetRGBByIndices = ED61641Color_GetRGBIndex06(i2, i3)
    Case 7:  ED61641Color_GetRGBByIndices = ED61641Color_GetRGBIndex07(i2, i3)
    Case 8:  ED61641Color_GetRGBByIndices = ED61641Color_GetRGBIndex08(i2, i3)
    Case 9:  ED61641Color_GetRGBByIndices = ED61641Color_GetRGBIndex09(i2, i3)
    Case 10: ED61641Color_GetRGBByIndices = ED61641Color_GetRGBIndex10(i2, i3)
    Case 11: ED61641Color_GetRGBByIndices = ED61641Color_GetRGBIndex11(i2, i3)
    Case 12: ED61641Color_GetRGBByIndices = ED61641Color_GetRGBIndex12(i2, i3)
    Case 13: ED61641Color_GetRGBByIndices = ED61641Color_GetRGBIndex13(i2, i3)
    Case 14: ED61641Color_GetRGBByIndices = ED61641Color_GetRGBIndex14(i2, i3)
    Case 15: ED61641Color_GetRGBByIndices = ED61641Color_GetRGBIndex15(i2, i3)
    Case 16: ED61641Color_GetRGBByIndices = ED61641Color_GetRGBIndex16(i2, i3)
    Case 17: ED61641Color_GetRGBByIndices = ED61641Color_GetRGBIndex17(i2, i3)
    Case 18: ED61641Color_GetRGBByIndices = ED61641Color_GetRGBIndex18(i2, i3)
    Case 19: ED61641Color_GetRGBByIndices = ED61641Color_GetRGBIndex19(i2, i3)
    Case 20: ED61641Color_GetRGBByIndices = ED61641Color_GetRGBIndex20(i2, i3)
    Case 21: ED61641Color_GetRGBByIndices = ED61641Color_GetRGBIndex21(i2, i3)
    Case 22: ED61641Color_GetRGBByIndices = ED61641Color_GetRGBIndex22(i2, i3)
    Case 23: ED61641Color_GetRGBByIndices = ED61641Color_GetRGBIndex23(i2, i3)
    Case 24: ED61641Color_GetRGBByIndices = ED61641Color_GetRGBIndex24(i2, i3)
    End Select
End Function

Public Function ED61641Color_GetRGBIndex01(ByVal i2 As Long, ByVal i3 As Long) As Long 'RGBA
    Select Case i3
    Case 1
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0111
        Case 2:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0121
        Case 3:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0131
        Case 4:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0141
        Case 5:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0151
        Case 6:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0161
        End Select
    Case 2
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0112
        Case 2:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0122
        Case 3:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0132
        Case 4:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0142
        Case 5:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0152
        Case 6:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0162
        End Select
    Case 3
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0113
        Case 2:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0123
        Case 3:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0133
        Case 4:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0143
        Case 5:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0153
        Case 6:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0163
        End Select
    Case 4
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0114
        Case 2:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0124
        Case 3:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0134
        Case 4:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0144
        Case 5:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0154
        End Select
    Case 5
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0115
        Case 2:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0125
        Case 3:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0135
        Case 4:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0145
        End Select
    Case 6
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0116
        Case 2:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0126
        Case 3:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0136
        End Select
    Case 7
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0117
        Case 2:    ED61641Color_GetRGBIndex01 = ColorDIN61641_0127
        End Select
    End Select
End Function

Public Function ED61641Color_GetRGBIndex02(ByVal i2 As Long, ByVal i3 As Long) As Long 'RGBA
    Select Case i3
    Case 1
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0211 '= &HDCDFE8
        Case 2:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0221 '= &HCBDCED
        Case 3:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0231 '= &HB9D8F1
        Case 4:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0241 '= &HA2D6F1
        Case 5:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0251 '= &H84D3F3
        Case 6:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0261 '= &H49D0F4
        End Select
    Case 2
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0212 '= &HC4C8D1
        Case 2:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0222 '= &HB5C4D4
        Case 3:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0232 '= &HA4C2D5
        Case 4:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0242 '= &H91BED8
        Case 5:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0252 '= &H76BDD8
        Case 6:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0262 '= &H40B9DB
        End Select
    Case 3
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0213 '= &HADB2B7
        Case 2:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0223 '= &HA0AEBC
        Case 3:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0233 '= &H91ACBF
        Case 4:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0243 '= &H80A9BF
        Case 5:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0253 '= &H67A7C1
        End Select
    Case 4
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0214 '= &H999BA2
        Case 2:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0224 '= &H8D99A6
        Case 3:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0234 '= &H8098A6
        Case 4:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0244 '= &H7095A8
        Case 5:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0254 '= &H5992AA
        End Select
    Case 5
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0215 '= &H878790
        Case 2:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0225 '= &H7D8692
        Case 3:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0235 '= &H728393
        Case 4:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0245 '= &H618195
        End Select
    Case 6
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0216 '= &H74757D
        Case 2:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0226 '= &H6C737D
        Case 3:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0236 '= &H5E747D
        Case 4:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0217 '= &H616762
        Case 5:    ED61641Color_GetRGBIndex02 = ColorDIN61641_0227 '= &H59616A
        End Select
    End Select
End Function

Public Function ED61641Color_GetRGBIndex03(ByVal i2 As Long, ByVal i3 As Long) As Long 'RGBA
    Select Case i3
    Case 1
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0311 '= &HDBDCEC
        Case 2:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0321 '= &HC9D6F1
        Case 3:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0331 '= &HB5D0F5
        Case 4:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0341 '= &H9DC9F8
        Case 5:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0351 '= &H7FC5F9
        Case 6:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0361 '= &H3FBFFA
        End Select
    Case 2
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0312 '= &HC2C5D3
        Case 2:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0322 '= &HB3BFD8
        Case 3:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0332 '= &HA0BADB
        Case 4:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0342 '= &H8CB5DE
        Case 5:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0352 '= &H71AFDF
        Case 6:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0362 '= &H38A9DF
        End Select
    Case 3
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0313 '= &HADAFB9
        Case 2:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0323 '= &H9FA9BF
        Case 3:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0333 '= &H8FA4C2
        Case 4:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0343 '= &H7C9FC4
        Case 5:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0353 '= &H6199C6
        End Select
    Case 4
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0314 '= &H989AA3
        Case 2:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0324 '= &H8C96A7
        Case 3:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0334 '= &H7E90AC
        Case 4:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0344 '= &H6B8DAE
        Case 5:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0354 '= &H5487B0
        End Select
    Case 5
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0315 '= &H888592
        Case 2:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0325 '= &H7B8294
        Case 3:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0335 '= &H6D7F95
        Case 4:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0345 '= &H5F7A97
        End Select
    Case 6
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0316 '= &H73727E
        Case 2:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0326 '= &H696F7F
        Case 3:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0336 '= &H606D81
        End Select
    Case 7
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0317 '= &H616167
        Case 2:    ED61641Color_GetRGBIndex03 = ColorDIN61641_0327 '= &H59616A
        End Select
    End Select
End Function

Public Function ED61641Color_GetRGBIndex04(ByVal i2 As Long, ByVal i3 As Long) As Long 'RGBA
    Select Case i3
    Case 1
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0411 '= &HDADAED
        Case 2:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0421     '= &HC6D1F4
        Case 3:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0431     '= &HB2C9F8
        Case 4:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0441     '= &H9AC1F8
        Case 5:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0451     '= &H7DB9FB
        Case 6:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0461     '= &H46B1FA
        End Select
    Case 2
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0412     '= &HC1C2D4
        Case 2:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0422     '= &HB1BADA
        Case 3:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0432     '= &H9DB3DE
        Case 4:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0442     '= &H89ABE0
        Case 5:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0452     '= &H6FA4E2
        End Select
    Case 3
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0413     '= &HABABBC
        Case 2:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0423     '= &H9DA5C0
        Case 3:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0433     '= &H8A9FC3
        Case 4:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0443     '= &H7A97C6
        Case 5:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0453     '= &H5F92C7
        End Select
    Case 4
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0414     '= &H9798A4
        Case 2:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0424     '= &H8992AA
        Case 3:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0434     '= &H7C8DAD
        Case 4:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0444     '= &H6984B0
        End Select
    Case 5
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0415     '= &H848690
        Case 2:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0425     '= &H7A7E95
        Case 3:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0435     '= &H697998
        Case 4:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0445     '= &H5D739B
        End Select
    Case 6
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0416     '= &H73727E
        Case 2:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0426     '= &H696F7F
        Case 3:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0436     '= &H5B6884
        End Select
    Case 7
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex04 = ColorDIN61641_0417     '= &H616167
        End Select
    End Select
End Function

Public Function ED61641Color_GetRGBIndex05(ByVal i2 As Long, ByVal i3 As Long) As Long 'RGBA
    Select Case i3
    Case 1
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex05 = ColorDIN61641_0511     '= &HD8D7EF
        Case 2:    ED61641Color_GetRGBIndex05 = ColorDIN61641_0521     '= &HC5CBF5
        Case 3:    ED61641Color_GetRGBIndex05 = ColorDIN61641_0531     '= &HB1C0F9
        Case 4:    ED61641Color_GetRGBIndex05 = ColorDIN61641_0541     '= &H96B6FA
        Case 5:    ED61641Color_GetRGBIndex05 = ColorDIN61641_0551     '= &H7CA9FE
        End Select
    Case 2
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex05 = ColorDIN61641_0512     '= &HC0BFD6
        Case 2:    ED61641Color_GetRGBIndex05 = ColorDIN61641_0522     '= &HAFB5DC
        Case 3:    ED61641Color_GetRGBIndex05 = ColorDIN61641_0532     '= &H9BAADF
        Case 4:    ED61641Color_GetRGBIndex05 = ColorDIN61641_0542     '= &H86A0E2
        Case 5:    ED61641Color_GetRGBIndex05 = ColorDIN61641_0552     '= &H6B98E3
        End Select
    Case 3
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex05 = ColorDIN61641_0513     '= &HAAA9BF
        Case 2:    ED61641Color_GetRGBIndex05 = ColorDIN61641_0523     '= &H9AA0C4
        Case 3:    ED61641Color_GetRGBIndex05 = ColorDIN61641_0533     '= &H8996C7
        Case 4:    ED61641Color_GetRGBIndex05 = ColorDIN61641_0543     '= &H758EC9
        Case 5:    ED61641Color_GetRGBIndex05 = ColorDIN61641_0553     '= &H6183C9
        End Select
    Case 4
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex05 = ColorDIN61641_0514     '= &H9795A8
        Case 2:    ED61641Color_GetRGBIndex05 = ColorDIN61641_0524     '= &H898DAD
        Case 3:    ED61641Color_GetRGBIndex05 = ColorDIN61641_0534     '= &H7A87AE
        Case 4:    ED61641Color_GetRGBIndex05 = ColorDIN61641_0544     '= &H677DB1
        End Select
    Case 5
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex05 = ColorDIN61641_0515     '= &H848391
        Case 2:    ED61641Color_GetRGBIndex05 = ColorDIN61641_0525     '= &H777C96
        Case 3:    ED61641Color_GetRGBIndex05 = ColorDIN61641_0535     '= &H6A739B
        Case 4:    ED61641Color_GetRGBIndex05 = ColorDIN61641_0545     '= &H596D9A
        End Select
    Case 6
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex05 = ColorDIN61641_0516     '= &H72707D
        Case 2:    ED61641Color_GetRGBIndex05 = ColorDIN61641_0526     '= &H676B84
        End Select
    Case 7
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex05 = ColorDIN61641_0517     '= &H616167
        End Select
    End Select
End Function

Public Function ED61641Color_GetRGBIndex06(ByVal i2 As Long, ByVal i3 As Long) As Long 'RGBA
    Select Case i3
    Case 1
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex06 = ColorDIN61641_0611     '= &HD9D5EE
        Case 2:    ED61641Color_GetRGBIndex06 = ColorDIN61641_0621     '= &HC4C4F8
        Case 3:    ED61641Color_GetRGBIndex06 = ColorDIN61641_0631     '= &HADB6FA
        End Select
    Case 2
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex06 = ColorDIN61641_0612     '= &HC1BED5
        Case 2:    ED61641Color_GetRGBIndex06 = ColorDIN61641_0622     '= &HADAFDE
        Case 3:    ED61641Color_GetRGBIndex06 = ColorDIN61641_0632     '= &H9BA3E2
        Case 4:    ED61641Color_GetRGBIndex06 = ColorDIN61641_0642     '= &H8693E3
        Case 5:    ED61641Color_GetRGBIndex06 = ColorDIN61641_0652     '= &H6D88E2
        Case 6:    ED61641Color_GetRGBIndex06 = ColorDIN61641_0662     '= &H517DE0
        End Select
    Case 3
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex06 = ColorDIN61641_0613     '= &HADA9BB
        Case 2:    ED61641Color_GetRGBIndex06 = ColorDIN61641_0623     '= &H9999C6
        Case 3:    ED61641Color_GetRGBIndex06 = ColorDIN61641_0633     '= &H8990C8
        Case 4:    ED61641Color_GetRGBIndex06 = ColorDIN61641_0643     '= &H7783C9
        Case 5:    ED61641Color_GetRGBIndex06 = ColorDIN61641_0653     '= &H6078C8
        End Select
    Case 4
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex06 = ColorDIN61641_0614     '= &H9894A7
        Case 2:    ED61641Color_GetRGBIndex06 = ColorDIN61641_0624     '= &H8689AC
        Case 3:    ED61641Color_GetRGBIndex06 = ColorDIN61641_0634     '= &H787FB0
        Case 4:    ED61641Color_GetRGBIndex06 = ColorDIN61641_0644     '= &H6773B2
        End Select
    Case 5
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex06 = ColorDIN61641_0615     '= &H848092
        Case 2:    ED61641Color_GetRGBIndex06 = ColorDIN61641_0625     '= &H767599
        Case 3:    ED61641Color_GetRGBIndex06 = ColorDIN61641_0635     '= &H696C9A
        Case 4:    ED61641Color_GetRGBIndex06 = ColorDIN61641_0645     '= &H5B619C
        End Select
    Case 6
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex06 = ColorDIN61641_0616     '= &H72707D
        Case 2:    ED61641Color_GetRGBIndex06 = ColorDIN61641_0626     '= &H656980
        End Select
    Case 7
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex06 = ColorDIN61641_0617     '= &H615C6A
        End Select
    End Select
End Function

Public Function ED61641Color_GetRGBIndex07(ByVal i2 As Long, ByVal i3 As Long) As Long 'RGBA
    Select Case i3
    Case 1
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex07 = ColorDIN61641_0711 '= &HD7D1F3
        Case 2:    ED61641Color_GetRGBIndex07 = ColorDIN61641_0721 '= &HC4C0FA
        End Select
    Case 2
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex07 = ColorDIN61641_0712 '= &HC0BADA
        Case 2:    ED61641Color_GetRGBIndex07 = ColorDIN61641_0722 '= &HB0A9E1
        Case 3:    ED61641Color_GetRGBIndex07 = ColorDIN61641_0732 '= &H9B98E4
        Case 4:    ED61641Color_GetRGBIndex07 = ColorDIN61641_0742 '= &H8A89E2
        Case 5:    ED61641Color_GetRGBIndex07 = ColorDIN61641_0752 '= &H7677E1
        Case 6:    ED61641Color_GetRGBIndex07 = ColorDIN61641_0762 '= &H6169DE
        End Select
    Case 3
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex07 = ColorDIN61641_0713 '= &HAAA5C0
        Case 2:    ED61641Color_GetRGBIndex07 = ColorDIN61641_0723 '= &H9996C7
        Case 3:    ED61641Color_GetRGBIndex07 = ColorDIN61641_0733 '= &H8A87C9
        Case 4:    ED61641Color_GetRGBIndex07 = ColorDIN61641_0743 '= &H7A78C9
        Case 5:    ED61641Color_GetRGBIndex07 = ColorDIN61641_0753 '= &H656AC8
        End Select
    Case 4
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex07 = ColorDIN61641_0714 '= &H9692A9
        Case 2:    ED61641Color_GetRGBIndex07 = ColorDIN61641_0724 '= &H8884B1
        Case 3:    ED61641Color_GetRGBIndex07 = ColorDIN61641_0734 '= &H7976B3
        Case 4:    ED61641Color_GetRGBIndex07 = ColorDIN61641_0744 '= &H6B69B1
        End Select
    Case 5
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex07 = ColorDIN61641_0715 '= &H828093
        Case 2:    ED61641Color_GetRGBIndex07 = ColorDIN61641_0725 '= &H79729B
        Case 3:    ED61641Color_GetRGBIndex07 = ColorDIN61641_0735 '= &H696A99
        End Select
    Case 6
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex07 = ColorDIN61641_0716 '= &H726D81
        Case 2:    ED61641Color_GetRGBIndex07 = ColorDIN61641_0726 '= &H686383
        Case 3:    ED61641Color_GetRGBIndex07 = ColorDIN61641_0736 '= &H595B87
        End Select
    Case 7
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex07 = ColorDIN61641_0717 '= &H615C6A
        End Select
    End Select
End Function

Public Function ED61641Color_GetRGBIndex08(ByVal i2 As Long, ByVal i3 As Long) As Long 'RGBA
    Select Case i3
    Case 1
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex08 = ColorDIN61641_0811 '= &HDACFF4
        Case 2:    ED61641Color_GetRGBIndex08 = ColorDIN61641_0821 '= &HC9BCF9
        End Select
    Case 2
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex08 = ColorDIN61641_0812 '= &HC3B9D9
        Case 2:    ED61641Color_GetRGBIndex08 = ColorDIN61641_0822 '= &HB4A8E1
        Case 3:    ED61641Color_GetRGBIndex08 = ColorDIN61641_0832 '= &HA495E3
        Case 4:    ED61641Color_GetRGBIndex08 = ColorDIN61641_0842 '= &H9384E2
        Case 5:    ED61641Color_GetRGBIndex08 = ColorDIN61641_0852 '= &H8670E1
        End Select
    Case 3
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex08 = ColorDIN61641_0813 '= &HADA4C0
        Case 2:    ED61641Color_GetRGBIndex08 = ColorDIN61641_0823 '= &H9F95C6
        Case 3:    ED61641Color_GetRGBIndex08 = ColorDIN61641_0833 '= &H9085C9
        Case 4:    ED61641Color_GetRGBIndex08 = ColorDIN61641_0843 '= &H8174C9
        Case 5:    ED61641Color_GetRGBIndex08 = ColorDIN61641_0853 '= &H7561C8
        End Select
    Case 4
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex08 = ColorDIN61641_0814 '= &H9790AA
        Case 2:    ED61641Color_GetRGBIndex08 = ColorDIN61641_0824 '= &H8C81AE
        Case 3:    ED61641Color_GetRGBIndex08 = ColorDIN61641_0834 '= &H7F73B3
        Case 4:    ED61641Color_GetRGBIndex08 = ColorDIN61641_0844 '= &H7364B1
        Case 5:    ED61641Color_GetRGBIndex08 = ColorDIN61641_0854 '= &H6759AF
        End Select
    Case 5
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex08 = ColorDIN61641_0815 '= &H867D97
        Case 2:    ED61641Color_GetRGBIndex08 = ColorDIN61641_0825 '= &H7B729B
        Case 3:    ED61641Color_GetRGBIndex08 = ColorDIN61641_0835 '= &H6F629D
        End Select
    Case 6
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex08 = ColorDIN61641_0816 '= &H756D80
        Case 2:    ED61641Color_GetRGBIndex08 = ColorDIN61641_0826 '= &H6A6382
        End Select
    Case 7
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex08 = ColorDIN61641_0817 '= &H615C6A
        End Select
    End Select
End Function

Public Function ED61641Color_GetRGBIndex09(ByVal i2 As Long, ByVal i3 As Long) As Long 'RGBA
    Select Case i3
    Case 1
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex09 = ColorDIN61641_0911 '= &HDECFF3
        Case 2:    ED61641Color_GetRGBIndex09 = ColorDIN61641_0912 '= &HC6B9DA
        Case 3:    ED61641Color_GetRGBIndex09 = ColorDIN61641_0922 '= &HB9A6E0
        Case 4:    ED61641Color_GetRGBIndex09 = ColorDIN61641_0932 '= &HAD94E4
        Case 5:    ED61641Color_GetRGBIndex09 = ColorDIN61641_0942 '= &H9E83E1
        Case 6:    ED61641Color_GetRGBIndex09 = ColorDIN61641_0952 '= &H946DE2
        End Select
    Case 2
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex09 = ColorDIN61641_0913 '= &HB0A3C2
        Case 2:    ED61641Color_GetRGBIndex09 = ColorDIN61641_0923 '= &HA495C6
        Case 3:    ED61641Color_GetRGBIndex09 = ColorDIN61641_0933 '= &H9984C9
        Case 4:    ED61641Color_GetRGBIndex09 = ColorDIN61641_0943 '= &H8C74C8
        Case 5:    ED61641Color_GetRGBIndex09 = ColorDIN61641_0953 '= &H8360C7
        End Select
    Case 3
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex09 = ColorDIN61641_0914 '= &H9A90A9
        Case 2:    ED61641Color_GetRGBIndex09 = ColorDIN61641_0924 '= &H9180B0
        Case 3:    ED61641Color_GetRGBIndex09 = ColorDIN61641_0934 '= &H8972B4
        Case 4:    ED61641Color_GetRGBIndex09 = ColorDIN61641_0944 '= &H7D62B1
        End Select
    Case 4
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex09 = ColorDIN61641_0915 '= &H887D96
        Case 2:    ED61641Color_GetRGBIndex09 = ColorDIN61641_0925 '= &H7F7299
        Case 3:    ED61641Color_GetRGBIndex09 = ColorDIN61641_0935 '= &H75629B
        End Select
    Case 6
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex09 = ColorDIN61641_0916 '= &H756D80
        Case 2:    ED61641Color_GetRGBIndex09 = ColorDIN61641_0926 '= &H6E6186
        End Select
    Case 7
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex09 = ColorDIN61641_0917 '= &H615C6A
        End Select
    End Select
End Function

Public Function ED61641Color_GetRGBIndex10(ByVal i2 As Long, ByVal i3 As Long) As Long 'RGBA
    Select Case i3
    Case 1
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex10 = ColorDIN61641_1011 '= &HE5D0F1
        End Select
    Case 2
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex10 = ColorDIN61641_1012 '= &HCCB9D7
        Case 2:    ED61641Color_GetRGBIndex10 = ColorDIN61641_1022 '= &HC7A9DF
        Case 3:    ED61641Color_GetRGBIndex10 = ColorDIN61641_1032 '= &HC096E1
        End Select
    Case 3
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex10 = ColorDIN61641_1013 '= &HB6A4C0
        Case 2:    ED61641Color_GetRGBIndex10 = ColorDIN61641_1023 '= &HB195C6
        Case 3:    ED61641Color_GetRGBIndex10 = ColorDIN61641_1033 '= &HAA83C9
        Case 4:    ED61641Color_GetRGBIndex10 = ColorDIN61641_1043 '= &HA575C9
        End Select
    Case 4
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex10 = ColorDIN61641_1014 '= &HA092A8
        Case 2:    ED61641Color_GetRGBIndex10 = ColorDIN61641_1024 '= &H9C81B1
        Case 3:    ED61641Color_GetRGBIndex10 = ColorDIN61641_1034 '= &H9673B1
        Case 4:    ED61641Color_GetRGBIndex10 = ColorDIN61641_1044 '= &H9263B2
        End Select
    Case 5
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex10 = ColorDIN61641_1015 '= &H8B7F93
        Case 2:    ED61641Color_GetRGBIndex10 = ColorDIN61641_1025 '= &H887597
        Case 3:    ED61641Color_GetRGBIndex10 = ColorDIN61641_1035 '= &H82649C
        End Select
    Case 6
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex10 = ColorDIN61641_1016 '= &H7A6E7E
        Case 2:    ED61641Color_GetRGBIndex10 = ColorDIN61641_1026 '= &H756182
        End Select
    Case 7
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex10 = ColorDIN61641_1017 '= &H69596F
        Case 2:    ED61641Color_GetRGBIndex10 = ColorDIN61641_1067 '= &H80808
        End Select
    End Select
End Function

Public Function ED61641Color_GetRGBIndex11(ByVal i2 As Long, ByVal i3 As Long) As Long 'RGBA
    Select Case i3
    Case 1
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex11 = ColorDIN61641_1111 '= &HEDD0EC
        End Select
    Case 2
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex11 = ColorDIN61641_1112 '= &HD4BAD1
        Case 2:    ED61641Color_GetRGBIndex11 = ColorDIN61641_1122 '= &HD5A9D6
        End Select
    Case 3
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex11 = ColorDIN61641_1113 '= &HBCA4BA
        Case 2:    ED61641Color_GetRGBIndex11 = ColorDIN61641_1123 '= &HBC95BE
        Case 3:    ED61641Color_GetRGBIndex11 = ColorDIN61641_1133 '= &HBD86BF
        End Select
    Case 4
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex11 = ColorDIN61641_1114 '= &HA592A2
        Case 2:    ED61641Color_GetRGBIndex11 = ColorDIN61641_1124 '= &HA782A7
        Case 3:    ED61641Color_GetRGBIndex11 = ColorDIN61641_1134 '= &HA777A8
        Case 4:    ED61641Color_GetRGBIndex11 = ColorDIN61641_1144 '= &HA768A9
        End Select
    Case 5
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex11 = ColorDIN61641_1115 '= &H947F8E
        Case 2:    ED61641Color_GetRGBIndex11 = ColorDIN61641_1125 '= &H927492
        Case 3:    ED61641Color_GetRGBIndex11 = ColorDIN61641_1135 '= &H926495
        Case 4:    ED61641Color_GetRGBIndex11 = ColorDIN61641_1145 '= &H945795
        End Select
    Case 6
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex11 = ColorDIN61641_1116 '= &H7E6D7B
        Case 2:    ED61641Color_GetRGBIndex11 = ColorDIN61641_1126 '= &H7E637E
        End Select
    Case 7
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex11 = ColorDIN61641_1117 '= &H6B5C67
        End Select
    End Select
End Function

Public Function ED61641Color_GetRGBIndex12(ByVal i2 As Long, ByVal i3 As Long) As Long 'RGBA
    Select Case i3
    Case 1
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex12 = ColorDIN61641_1211 '= &HEECDE0
        End Select
    Case 2
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex12 = ColorDIN61641_1212 '= &HD5B7C8
        Case 2:    ED61641Color_GetRGBIndex12 = ColorDIN61641_1222 '= &HD5A7C4
        End Select
    Case 3
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex12 = ColorDIN61641_1213 '= &HBDA3B1
        Case 2:    ED61641Color_GetRGBIndex12 = ColorDIN61641_1223 '= &HBD94AD
        Case 3:    ED61641Color_GetRGBIndex12 = ColorDIN61641_1233 '= &HBF85AC
        End Select
    Case 4
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex12 = ColorDIN61641_1214 '= &HA7919C
        Case 2:    ED61641Color_GetRGBIndex12 = ColorDIN61641_1224 '= &HA88299
        Case 3:    ED61641Color_GetRGBIndex12 = ColorDIN61641_1234 '= &HA87497
        Case 4:    ED61641Color_GetRGBIndex12 = ColorDIN61641_1244 '= &HA96299
        End Select
    Case 5
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex12 = ColorDIN61641_1215 '= &H937D89
        Case 2:    ED61641Color_GetRGBIndex12 = ColorDIN61641_1225 '= &H947186
        Case 3:    ED61641Color_GetRGBIndex12 = ColorDIN61641_1235 '= &H946386
        Case 4:    ED61641Color_GetRGBIndex12 = ColorDIN61641_1245 '= &H945781
        End Select
    Case 6
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex12 = ColorDIN61641_1216 '= &H7E6A77
        Case 2:    ED61641Color_GetRGBIndex12 = ColorDIN61641_1226 '= &H7F6173
        End Select
    Case 7
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex12 = ColorDIN61641_1217 '= &H6D5961
        End Select
    End Select
End Function

Public Function ED61641Color_GetRGBIndex13(ByVal i2 As Long, ByVal i3 As Long) As Long 'RGBA
    Select Case i3
    Case 1
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex13 = ColorDIN61641_1311 '= &HEDCCD7
        End Select
    Case 2
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex13 = ColorDIN61641_1312 '= &HD5B6C0
        Case 2:    ED61641Color_GetRGBIndex13 = ColorDIN61641_1322 '= &HD7A5B6
        End Select
    Case 3
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex13 = ColorDIN61641_1313 '= &HBDA2A9
        Case 2:    ED61641Color_GetRGBIndex13 = ColorDIN61641_1323 '= &HBE939F
        Case 3:    ED61641Color_GetRGBIndex13 = ColorDIN61641_1333 '= &HBE829D
        End Select
    Case 4
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex13 = ColorDIN61641_1314 '= &HA88F95
        Case 2:    ED61641Color_GetRGBIndex13 = ColorDIN61641_1324 '= &HA87F90
        Case 3:    ED61641Color_GetRGBIndex13 = ColorDIN61641_1334 '= &HA87587
        End Select
    Case 5
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex13 = ColorDIN61641_1315 '= &H937D82
        Case 2:    ED61641Color_GetRGBIndex13 = ColorDIN61641_1325 '= &H946F7D
        Case 3:    ED61641Color_GetRGBIndex13 = ColorDIN61641_1335 '= &H936375
        End Select
    Case 6
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex13 = ColorDIN61641_1316 '= &H7E6974
        Case 2:    ED61641Color_GetRGBIndex13 = ColorDIN61641_1326 '= &H7F6169
        End Select
    Case 7
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex13 = ColorDIN61641_1317 '= &H6D5961
        End Select
    End Select
End Function

Public Function ED61641Color_GetRGBIndex14(ByVal i2 As Long, ByVal i3 As Long) As Long 'RGBA
    Select Case i3
    Case 1
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex14 = ColorDIN61641_1411 '= &HEDCDD2
        End Select
    Case 2
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex14 = ColorDIN61641_1412 '= &HD5B7B8
        Case 2:    ED61641Color_GetRGBIndex14 = ColorDIN61641_1422 '= &HD6A6AB
        End Select
    Case 3
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex14 = ColorDIN61641_1413 '= &HBCA1A4
        Case 2:    ED61641Color_GetRGBIndex14 = ColorDIN61641_1423 '= &HBE9396
        Case 3:    ED61641Color_GetRGBIndex14 = ColorDIN61641_1433 '= &HC0848D
        End Select
    Case 4
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex14 = ColorDIN61641_1414 '= &HA88F91
        Case 2:    ED61641Color_GetRGBIndex14 = ColorDIN61641_1424 '= &HA78084
        Case 3:    ED61641Color_GetRGBIndex14 = ColorDIN61641_1434 '= &HA9767B
        Case 4:    ED61641Color_GetRGBIndex14 = ColorDIN61641_1444 '= &HA96A74
        End Select
    Case 5
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex14 = ColorDIN61641_1415 '= &H937C7F
        Case 2:    ED61641Color_GetRGBIndex14 = ColorDIN61641_1425 '= &H946F74
        Case 3:    ED61641Color_GetRGBIndex14 = ColorDIN61641_1435 '= &H95636B
        End Select
    Case 6
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex14 = ColorDIN61641_1416 '= &H7E6A6E
        Case 2:    ED61641Color_GetRGBIndex14 = ColorDIN61641_1426 '= &H7F5E63
        End Select
    Case 7
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex14 = ColorDIN61641_1417 '= &H6D5C59
        End Select
    End Select
End Function

Public Function ED61641Color_GetRGBIndex15(ByVal i2 As Long, ByVal i3 As Long) As Long 'RGBA
    Select Case i3
    Case 1
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex15 = ColorDIN61641_1511 '= &HEFCECD
        End Select
    Case 2
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex15 = ColorDIN61641_1512 '= &HD5B7B7
        Case 2:    ED61641Color_GetRGBIndex15 = ColorDIN61641_1522 '= &HD7A7A4
        Case 3:    ED61641Color_GetRGBIndex15 = ColorDIN61641_1532 '= &HD79994
        End Select
    Case 3
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex15 = ColorDIN61641_1513 '= &HBEA29F
        Case 2:    ED61641Color_GetRGBIndex15 = ColorDIN61641_1523 '= &HBE958F
        Case 3:    ED61641Color_GetRGBIndex15 = ColorDIN61641_1533 '= &HBF8981
        Case 4:    ED61641Color_GetRGBIndex15 = ColorDIN61641_1543 '= &HC07D73
        Case 5:    ED61641Color_GetRGBIndex15 = ColorDIN61641_1553 '= &HC07461
        End Select
    Case 4
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex15 = ColorDIN61641_1514 '= &HA8908D
        Case 2:    ED61641Color_GetRGBIndex15 = ColorDIN61641_1524 '= &HA7827E
        Case 3:    ED61641Color_GetRGBIndex15 = ColorDIN61641_1534 '= &HA97770
        Case 4:    ED61641Color_GetRGBIndex15 = ColorDIN61641_1544 '= &HA9715B
        Case 5:    ED61641Color_GetRGBIndex15 = ColorDIN61641_1554 '= &HAA6256
        End Select
    Case 5
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex15 = ColorDIN61641_1515 '= &H937D7B
        Case 2:    ED61641Color_GetRGBIndex15 = ColorDIN61641_1525 '= &H94726D
        Case 3:    ED61641Color_GetRGBIndex15 = ColorDIN61641_1535 '= &H956763
        End Select
    Case 6
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex15 = ColorDIN61641_1516 '= &H7D6D68
        Case 2:    ED61641Color_GetRGBIndex15 = ColorDIN61641_1526 '= &H7F615B
        End Select
    Case 7
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex15 = ColorDIN61641_1517 '= &H6D5C59
        End Select
    End Select
End Function

Public Function ED61641Color_GetRGBIndex16(ByVal i2 As Long, ByVal i3 As Long) As Long 'RGBA
    Select Case i3
    Case 1
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex16 = ColorDIN61641_1611 '= &HEDCFCC
        End Select
    Case 2
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex16 = ColorDIN61641_1612 '= &HD5B9B2
        Case 2:    ED61641Color_GetRGBIndex16 = ColorDIN61641_1622 '= &HD6A99F
        Case 3:    ED61641Color_GetRGBIndex16 = ColorDIN61641_1632 '= &HD79E8C
        End Select
    Case 3
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex16 = ColorDIN61641_1613 '= &HBCA39C
        Case 2:    ED61641Color_GetRGBIndex16 = ColorDIN61641_1623 '= &HBE958A
        Case 3:    ED61641Color_GetRGBIndex16 = ColorDIN61641_1633 '= &HBE8B75
        Case 4:    ED61641Color_GetRGBIndex16 = ColorDIN61641_1643 '= &HC08267
        End Select
    Case 4
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex16 = ColorDIN61641_1614 '= &HA89288
        Case 2:    ED61641Color_GetRGBIndex16 = ColorDIN61641_1624 '= &HA7837B
        Case 3:    ED61641Color_GetRGBIndex16 = ColorDIN61641_1634 '= &HA97D64
        Case 4:    ED61641Color_GetRGBIndex16 = ColorDIN61641_1644 '= &HA9734D
        Case 5:    ED61641Color_GetRGBIndex16 = ColorDIN61641_1654 '= &HA96D39
        End Select
    Case 5
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex16 = ColorDIN61641_1615 '= &H937D7B
        Case 2:    ED61641Color_GetRGBIndex16 = ColorDIN61641_1625 '= &H94726D
        Case 3:    ED61641Color_GetRGBIndex16 = ColorDIN61641_1635 '= &H956957
        Case 4:    ED61641Color_GetRGBIndex16 = ColorDIN61641_1645 '= &H95644D
        End Select
    Case 6
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex16 = ColorDIN61641_1616 '= &H7D6D68
        Case 2:    ED61641Color_GetRGBIndex16 = ColorDIN61641_1626 '= &H7F615B
        End Select
    Case 7
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex16 = ColorDIN61641_1617 '= &H6D5C59
        End Select
    End Select
End Function

Public Function ED61641Color_GetRGBIndex17(ByVal i2 As Long, ByVal i3 As Long) As Long 'RGBA
    Select Case i3
    Case 1
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex17 = ColorDIN61641_1711 '= &HEDD4C7
        Case 2:    ED61641Color_GetRGBIndex17 = ColorDIN61641_1721 '= &HEFC8B0
        Case 3:    ED61641Color_GetRGBIndex17 = ColorDIN61641_1731 '= &HEFBE90
        End Select
    Case 2
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex17 = ColorDIN61641_1712 '= &HD4BCB3
        Case 2:    ED61641Color_GetRGBIndex17 = ColorDIN61641_1722 '= &HD5B196
        Case 3:    ED61641Color_GetRGBIndex17 = ColorDIN61641_1732 '= &HD6A87F
        Case 4:    ED61641Color_GetRGBIndex17 = ColorDIN61641_1742 '= &HD6A053
        Case 5:    ED61641Color_GetRGBIndex17 = ColorDIN61641_1752 '= &HD7993A
        End Select
    Case 3
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex17 = ColorDIN61641_1713 '= &HBCA79C
        Case 2:    ED61641Color_GetRGBIndex17 = ColorDIN61641_1723 '= &HBE9C8A
        Case 3:    ED61641Color_GetRGBIndex17 = ColorDIN61641_1733 '= &HBE9571
        Case 4:    ED61641Color_GetRGBIndex17 = ColorDIN61641_1743 '= &HBE8E4F
        Case 5:    ED61641Color_GetRGBIndex17 = ColorDIN61641_1753 '= &HBF8835
        End Select
    Case 4
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex17 = ColorDIN61641_1714 '= &HA79488
        Case 2:    ED61641Color_GetRGBIndex17 = ColorDIN61641_1724 '= &HA78C73
        Case 3:    ED61641Color_GetRGBIndex17 = ColorDIN61641_1734 '= &HA9825D
        Case 4:    ED61641Color_GetRGBIndex17 = ColorDIN61641_1744 '= &HA97D45
        End Select
    Case 5
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex17 = ColorDIN61641_1715 '= &H928274
        Case 2:    ED61641Color_GetRGBIndex17 = ColorDIN61641_1725 '= &H937868
        Case 3:    ED61641Color_GetRGBIndex17 = ColorDIN61641_1735 '= &H957546
        Case 4:    ED61641Color_GetRGBIndex17 = ColorDIN61641_1745 '= &H956D3F
        End Select
    Case 6
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex17 = ColorDIN61641_1716 '= &H7E7161
        Case 2:    ED61641Color_GetRGBIndex17 = ColorDIN61641_1726 '= &H7F6757
        End Select
    Case 7
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex17 = ColorDIN61641_1717 '= &H6D5C59
        End Select
    End Select
End Function

Public Function ED61641Color_GetRGBIndex18(ByVal i2 As Long, ByVal i3 As Long) As Long 'RGBA
    Select Case i3
    Case 1
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex18 = ColorDIN61641_1811 '= &HEDD8C9
        Case 2:    ED61641Color_GetRGBIndex18 = ColorDIN61641_1821 '= &HEDD1B0
        Case 3:    ED61641Color_GetRGBIndex18 = ColorDIN61641_1831 '= &HEFCB86
        End Select
    Case 2
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex18 = ColorDIN61641_1812 '= &HD4C1B4
        Case 2:    ED61641Color_GetRGBIndex18 = ColorDIN61641_1822 '= &HD5BA96
        Case 3:    ED61641Color_GetRGBIndex18 = ColorDIN61641_1832 '= &HD6B577
        Case 4:    ED61641Color_GetRGBIndex18 = ColorDIN61641_1842 '= &HD6AF46
        End Select
    Case 3
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex18 = ColorDIN61641_1813 '= &HBCAB9C
        Case 2:    ED61641Color_GetRGBIndex18 = ColorDIN61641_1823 '= &HBDA585
        Case 3:    ED61641Color_GetRGBIndex18 = ColorDIN61641_1833 '= &HBD9F6F
        Case 4:    ED61641Color_GetRGBIndex18 = ColorDIN61641_1843 '= &HBD9A46
        End Select
    Case 4
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex18 = ColorDIN61641_1814 '= &HA6968A
        Case 2:    ED61641Color_GetRGBIndex18 = ColorDIN61641_1824 '= &HA69273
        Case 3:    ED61641Color_GetRGBIndex18 = ColorDIN61641_1834 '= &HA78C59
        Case 4:    ED61641Color_GetRGBIndex18 = ColorDIN61641_1844 '= &HA88836
        End Select
    Case 5
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex18 = ColorDIN61641_1815 '= &H93837A
        Case 2:    ED61641Color_GetRGBIndex18 = ColorDIN61641_1825 '= &H927F61
        Case 3:    ED61641Color_GetRGBIndex18 = ColorDIN61641_1835 '= &H947A46
        Case 4:    ED61641Color_GetRGBIndex18 = ColorDIN61641_1845 '= &H947935
        End Select
    Case 6
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex18 = ColorDIN61641_1816 '= &H7D7365
        Case 2:    ED61641Color_GetRGBIndex18 = ColorDIN61641_1826 '= &H7E6D53
        Case 3:    ED61641Color_GetRGBIndex18 = ColorDIN61641_1836 '= &H7F6943
        End Select
    Case 7
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex18 = ColorDIN61641_1817 '= &H6B6150
        End Select
    End Select
End Function

Public Function ED61641Color_GetRGBIndex19(ByVal i2 As Long, ByVal i3 As Long) As Long 'RGBA
    Select Case i3
    Case 1
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex19 = ColorDIN61641_1911 '= &HECDFCC
        Case 2:    ED61641Color_GetRGBIndex19 = ColorDIN61641_1921 '= &HECDCB3
        End Select
    Case 2
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex19 = ColorDIN61641_1912 '= &HD3C8B5
        Case 2:    ED61641Color_GetRGBIndex19 = ColorDIN61641_1922 '= &HD3C69D
        Case 3:    ED61641Color_GetRGBIndex19 = ColorDIN61641_1932 '= &HD5C47E
        Case 4:    ED61641Color_GetRGBIndex19 = ColorDIN61641_1942 '= &HD4C041
        End Select
    Case 3
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex19 = ColorDIN61641_1913 '= &HBCB1A0
        Case 2:    ED61641Color_GetRGBIndex19 = ColorDIN61641_1923 '= &HBCAE8E
        Case 3:    ED61641Color_GetRGBIndex19 = ColorDIN61641_1933 '= &HBCAD6F
        Case 4:    ED61641Color_GetRGBIndex19 = ColorDIN61641_1943 '= &HBCAC40
        End Select
    Case 4
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex19 = ColorDIN61641_1914 '= &HA69B8D
        Case 2:    ED61641Color_GetRGBIndex19 = ColorDIN61641_1924 '= &HA6997D
        Case 3:    ED61641Color_GetRGBIndex19 = ColorDIN61641_1934 '= &HA89954
        Case 4:    ED61641Color_GetRGBIndex19 = ColorDIN61641_1944 '= &HA59733
        End Select
    Case 5
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex19 = ColorDIN61641_1915 '= &H92897D
        Case 2:    ED61641Color_GetRGBIndex19 = ColorDIN61641_1925 '= &H928863
        Case 3:    ED61641Color_GetRGBIndex19 = ColorDIN61641_1935 '= &H92874D
        Case 4:    ED61641Color_GetRGBIndex19 = ColorDIN61641_1945 '= &H938335
        End Select
    Case 6
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex19 = ColorDIN61641_1916 '= &H7E746A
        Case 2:    ED61641Color_GetRGBIndex19 = ColorDIN61641_1926 '= &H7D7753
        Case 3:    ED61641Color_GetRGBIndex19 = ColorDIN61641_1936 '= &H7D7343
        End Select
    Case 7
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex19 = ColorDIN61641_1917 '= &H6A6457
        End Select
    End Select
End Function

Public Function ED61641Color_GetRGBIndex20(ByVal i2 As Long, ByVal i3 As Long) As Long 'RGBA
    Select Case i3
    Case 1
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex20 = ColorDIN61641_2011 '= &HEBE4D2
        Case 2:    ED61641Color_GetRGBIndex20 = ColorDIN61641_2021 '= &HEBE6BA
        End Select
    Case 2
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex20 = ColorDIN61641_2012 '= &HD2CCB9
        Case 2:    ED61641Color_GetRGBIndex20 = ColorDIN61641_2022 '= &HD1CCA7
        Case 3:    ED61641Color_GetRGBIndex20 = ColorDIN61641_2032 '= &HD0CD87
        End Select
    Case 3
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex20 = ColorDIN61641_2013 '= &HBAB5A5
        Case 2:    ED61641Color_GetRGBIndex20 = ColorDIN61641_2023 '= &HB9B592
        Case 3:    ED61641Color_GetRGBIndex20 = ColorDIN61641_2033 '= &HB8B67B
        Case 4:    ED61641Color_GetRGBIndex20 = ColorDIN61641_2043 '= &HB7B644
        End Select
    Case 4
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex20 = ColorDIN61641_2014 '= &HA4A08E
        Case 2:    ED61641Color_GetRGBIndex20 = ColorDIN61641_2024 '= &HA49F7F
        Case 3:    ED61641Color_GetRGBIndex20 = ColorDIN61641_2034 '= &HA1A068
        Case 4:    ED61641Color_GetRGBIndex20 = ColorDIN61641_2044 '= &HA2A041
        End Select
    Case 5
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex20 = ColorDIN61641_2015 '= &H908C7D
        Case 2:    ED61641Color_GetRGBIndex20 = ColorDIN61641_2025 '= &H8F8D70
        Case 3:    ED61641Color_GetRGBIndex20 = ColorDIN61641_2035 '= &H8E8D50
        Case 4:    ED61641Color_GetRGBIndex20 = ColorDIN61641_2045 '= &H8E8C3C
        End Select
    Case 6
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex20 = ColorDIN61641_2016 '= &H7D7A6A
        Case 2:    ED61641Color_GetRGBIndex20 = ColorDIN61641_2026 '= &H7D7A5F
        Case 3:    ED61641Color_GetRGBIndex20 = ColorDIN61641_2036 '= &H7B7A4B
        End Select
    Case 7
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex20 = ColorDIN61641_2017 '= &H6A6457
        End Select
    End Select
End Function

Public Function ED61641Color_GetRGBIndex21(ByVal i2 As Long, ByVal i3 As Long) As Long 'RGBA
    Select Case i3
    Case 1
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex21 = ColorDIN61641_2111 '= &HE6E4D3
        Case 2:    ED61641Color_GetRGBIndex21 = ColorDIN61641_2121 '= &HE1E6C0
        End Select
    Case 2
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex21 = ColorDIN61641_2112 '= &HCDCCBB
        Case 2:    ED61641Color_GetRGBIndex21 = ColorDIN61641_2122 '= &HC9CEA9
        Case 3:    ED61641Color_GetRGBIndex21 = ColorDIN61641_2132 '= &HC3CE94
        Case 4:    ED61641Color_GetRGBIndex21 = ColorDIN61641_2142 '= &HC0D06B
        End Select
    Case 3
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex21 = ColorDIN61641_2113 '= &HB7B5A5
        Case 2:    ED61641Color_GetRGBIndex21 = ColorDIN61641_2123 '= &HB3B795
        Case 3:    ED61641Color_GetRGBIndex21 = ColorDIN61641_2133 '= &HAEB97F
        Case 4:    ED61641Color_GetRGBIndex21 = ColorDIN61641_2143 '= &HA9B961
        Case 5:    ED61641Color_GetRGBIndex21 = ColorDIN61641_2153 '= &HA3B73C
        End Select
    Case 4
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex21 = ColorDIN61641_2114 '= &H9F9F92
        Case 2:    ED61641Color_GetRGBIndex21 = ColorDIN61641_2124 '= &H9CA183
        Case 3:    ED61641Color_GetRGBIndex21 = ColorDIN61641_2134 '= &H99A273
        Case 4:    ED61641Color_GetRGBIndex21 = ColorDIN61641_2144 '= &H95A24D
        Case 5:    ED61641Color_GetRGBIndex21 = ColorDIN61641_2154 '= &H90A038
        End Select
    Case 5
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex21 = ColorDIN61641_2115 '= &H8E8C7E
        Case 2:    ED61641Color_GetRGBIndex21 = ColorDIN61641_2125 '= &H898D73
        Case 3:    ED61641Color_GetRGBIndex21 = ColorDIN61641_2135 '= &H868E63
        Case 4:    ED61641Color_GetRGBIndex21 = ColorDIN61641_2145 '= &H818E46
        Case 5:    ED61641Color_GetRGBIndex21 = ColorDIN61641_2155 '= &H7E8E32
        End Select
    Case 6
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex21 = ColorDIN61641_2116 '= &H7A7A6C
        Case 2:    ED61641Color_GetRGBIndex21 = ColorDIN61641_2126 '= &H787961
        Case 3:    ED61641Color_GetRGBIndex21 = ColorDIN61641_2136 '= &H757956
        End Select
    Case 7
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex21 = ColorDIN61641_2117 '= &H686459
        End Select
    End Select
End Function

Public Function ED61641Color_GetRGBIndex22(ByVal i2 As Long, ByVal i3 As Long) As Long 'RGBA
    Select Case i3
    Case 1
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2211 '= &HE3E5D7
        Case 2:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2221 '= &HDBE6C9
        End Select
    Case 2
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2212 '= &HCACCC0
        Case 2:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2222 '= &HC1CDB4
        Case 3:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2232 '= &HBACFA5
        Case 4:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2242 '= &HB1D093
        End Select
    Case 3
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2213 '= &HB4B5A8
        Case 2:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2223 '= &HACB69F
        Case 3:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2233 '= &HA4B891
        Case 4:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2243 '= &H9EB97F
        Case 5:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2253 '= &H95B969
        Case 6:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2263 '= &H8AB953
        End Select
    Case 4
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2214 '= &H9F9F95
        Case 2:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2224 '= &H97A18A
        Case 3:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2234 '= &H92A17F
        Case 4:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2244 '= &H8BA36F
        Case 5:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2254 '= &H81A25F
        Case 6:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2264 '= &H79A441
        End Select
    Case 5
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2215 '= &H8B8C7F
        Case 2:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2225 '= &H868B7C
        Case 3:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2235 '= &H7F8E6B
        Case 4:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2245 '= &H7A905E
        Case 5:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2255 '= &H738F48
        End Select
    Case 6
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2216 '= &H79796F
        Case 2:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2226 '= &H737D60
        Case 3:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2236 '= &H6F7B60
        Case 4:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2246 '= &H697B51
        End Select
    Case 7
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex22 = ColorDIN61641_2217 '= &H636955
        End Select
    End Select
End Function

Public Function ED61641Color_GetRGBIndex23(ByVal i2 As Long, ByVal i3 As Long) As Long 'RGBA
    Select Case i3
    Case 1
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2311 '= &HE1E5DA
        Case 2:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2321 '= &HD6E6D2
        Case 3:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2331 '= &HC9E8C9
        End Select
    Case 2
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2312 '= &HC9CCC5
        Case 2:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2322 '= &HBECEBB
        Case 3:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2332 '= &HB2CFB1
        Case 4:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2342 '= &HA7CFA9
        Case 5:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2352 '= &H99D19F
        Case 6:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2362 '= &H87D195
        End Select
    Case 3
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2313 '= &HB2B5AE
        Case 2:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2323 '= &HA9B6A5
        Case 3:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2333 '= &H9DB89D
        Case 4:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2343 '= &H94B895
        Case 5:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2353 '= &H86B98A
        Case 6:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2363 '= &H7ABA7F
        End Select
    Case 4
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2314 '= &H9DA099
        Case 2:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2324 '= &H95A092
        Case 3:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2334 '= &H8BA289
        Case 4:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2344 '= &H80A381
        Case 5:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2354 '= &H77A47C
        Case 6:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2364 '= &H69A473
        End Select
    Case 5
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2315 '= &H8A8D84
        Case 2:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2325 '= &H818C7F
        Case 3:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2335 '= &H7A8C77
        Case 4:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2345 '= &H728F6E
        Case 5:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2355 '= &H67906B
        End Select
    Case 6
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2316 '= &H797874
        Case 2:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2326 '= &H717B6A
        Case 3:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2336 '= &H69796B
        Case 4:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2346 '= &H617C5F
        End Select
    Case 7
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex23 = ColorDIN61641_2317 '= &H636760
        End Select
    End Select
End Function

Public Function ED61641Color_GetRGBIndex24(ByVal i2 As Long, ByVal i3 As Long) As Long 'RGBA
    Select Case i3
    Case 1
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2411 '= &HDFE4E2
        Case 2:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2421 '= &HD2E5DE
        Case 3:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2431 '= &HC2E6DD
        Case 4:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2441 '= &HB1E7DA
        Case 5:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2451 '= &H99E7D9
        End Select
    Case 2
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2412 '= &HC7CCC9
        Case 2:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2422 '= &HBBCCC6
        Case 3:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2432 '= &HADCEC5
        Case 4:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2442 '= &H9CCEC0
        Case 5:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2452 '= &H88CFBE
        Case 6:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2462 '= &H6CD0BB
        End Select
    Case 3
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2413 '= &HB1B5B3
        Case 2:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2423 '= &HA6B5B1
        Case 3:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2433 '= &H99B8AC
        Case 4:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2443 '= &H8AB7AB
        Case 5:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2453 '= &H78B8A9
        Case 6:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2463 '= &H5CB8A5
        End Select
    Case 4
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2414 '= &H9C9F9E
        Case 2:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2424 '= &H93A09A
        Case 3:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2434 '= &H88A299
        Case 4:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2444 '= &H79A099
        Case 5:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2454 '= &H68A393
        Case 6:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2464 '= &H4FA392
        End Select
    Case 5
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2415 '= &H8A8C88
        Case 2:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2425 '= &H808C89
        Case 3:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2435 '= &H778E84
        Case 4:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2445 '= &H698C86
        Case 5:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2455 '= &H598F7F
        End Select
    Case 6
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2416 '= &H757775
        Case 2:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2426 '= &H6D7973
        Case 3:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2436 '= &H647A71
        End Select
    Case 7
        Select Case i2
        Case 1:    ED61641Color_GetRGBIndex24 = ColorDIN61641_2417 '= &H636760
        End Select
    End Select
End Function

