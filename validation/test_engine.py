"""Behavioral tests: input failure modes, geometry, cached Excel, actual DXF round trip."""
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape
ROOT=Path(__file__).resolve().parents[1]
sys.path[:0]=[str(ROOT/"vendor"),str(ROOT/"src")]
import numpy as np
import ezdxf
from rockhead import (InputError, Table, Settings, LinearKriging, extract_points, infer_columns,
                      read_table, sheet_names, build_grid, contour_lines, write_dxf, borehole_annotations)


def fixture_xlsx(path,rows):
    """Small OOXML test fixture with inline strings, two sheets, cached formula value."""
    body=[]
    for n,row in enumerate(rows,1):
        cells=[]
        for j,value in enumerate(row):
            ref=f"{chr(65+j)}{n}"
            if isinstance(value,tuple):
                formula,cached=value
                cells.append(f'<c r="{ref}"><f>{formula}</f>'+('' if cached is None else f'<v>{cached}</v>')+'</c>')
            elif isinstance(value,(int,float)):
                cells.append(f'<c r="{ref}"><v>{value}</v></c>')
            elif value is not None:
                cells.append(f'<c r="{ref}" t="inlineStr"><is><t>{escape(str(value))}</t></is></c>')
        body.append(f'<row r="{n}">'+''.join(cells)+'</row>')
    ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    with zipfile.ZipFile(path,'w') as z:
        z.writestr('[Content_Types].xml','<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
        z.writestr('_rels/.rels','<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr('xl/workbook.xml',f'<workbook xmlns="{ns}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Cover" sheetId="1" r:id="rId1"/><sheet name="Boreholes" sheetId="2" r:id="rId2"/></sheets></workbook>')
        z.writestr('xl/_rels/workbook.xml.rels','<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>')
        z.writestr('xl/worksheets/sheet1.xml',f'<worksheet xmlns="{ns}"><sheetData/></worksheet>')
        z.writestr('xl/worksheets/sheet2.xml',f'<worksheet xmlns="{ns}"><sheetData>'+''.join(body)+'</sheetData></worksheet>')


HEAD=['Drillhole Number','Easting','Northing','Rockhead (mPD)']
ROWS=[['A',835000.,821000.,-10.],['B',835100.,821000.,0.],['C',835000.,821100.,5.],['D',835100.,821100.,-5.]]


def points(rows=ROWS):
    return extract_points(Table(HEAD,rows,list(range(2,len(rows)+2)),'test',1),infer_columns(HEAD))


class EngineTests(unittest.TestCase):
    def test_tutorial_headers_and_no_depth_guess(self):
        self.assertEqual(infer_columns(['Predrill Hole No','Easting','Northing','Actual Rockhead Level (mPD)']),dict(id=0,x=1,y=2,z=3))
        self.assertIsNone(infer_columns(['ID','X','Y','Rockhead depth'])['z'])

    def test_missing_and_nonfinite_not_silently_skipped(self):
        for invalid in ('','not proved',float('nan'),float('inf'),None,True):
            with self.subTest(invalid=invalid),self.assertRaises(InputError):
                points(ROWS+[['E',835050,821050,invalid]])

    def test_duplicate_conflict_rejected_and_equal_merged(self):
        with self.assertRaisesRegex(InputError,'冲突'):points(ROWS+[['E',835000,821000,-9]])
        merged=points(ROWS+[['E',835000,821000,-10]])
        self.assertEqual(len(merged.ids),5)
        self.assertEqual(len(LinearKriging(merged.xyz).xy),4)

    def test_duplicate_ids_and_collinear_rejected(self):
        with self.assertRaises(InputError):points(ROWS+[['A',835050,821050,-5]])
        with self.assertRaises(InputError):points([['A',0,0,0],['B',1,1,1],['C',2,2,2]])

    def test_points_exact_constant_surface_and_translation(self):
        p=points()
        model=LinearKriging(p.xyz)
        np.testing.assert_allclose(model.predict(p.xyz[:,:2]),p.xyz[:,2],atol=1e-10)
        data=p.xyz.copy();data[:,2]=12.3
        np.testing.assert_allclose(LinearKriging(data).predict([[835050,821050],[835200,821200]]),[12.3,12.3],atol=1e-10)
        shifted=p.xyz.copy();shifted[:,:2]-=[835000,821000]
        self.assertAlmostEqual(model.predict([[835050,821050]])[0],LinearKriging(shifted).predict([[50,50]])[0],places=10)

    def test_bounds_and_hull_mask(self):
        p=points(ROWS[:3])
        x,y,z,_,outside=build_grid(p,Settings(nx=21,ny=21,extent='hull'))
        self.assertTrue(np.isnan(z[-1,-1]))
        self.assertTrue(np.isfinite(z[0,0]))
        self.assertGreater(outside,0)
        with self.assertRaises(InputError):build_grid(p,Settings(bounds=(835010,835100,821000,821100)))

    def test_analytic_contour_and_dxf_real_coordinates(self):
        x=np.linspace(835000,835100,11);y=np.linspace(821000,821100,11)
        z=np.tile(np.linspace(-5,5,11),(11,1))
        lines=contour_lines(x,y,z,2.5)
        for level,line in lines:np.testing.assert_allclose(line[:,0],835000+(level+5)*10,atol=1e-9)
        with tempfile.TemporaryDirectory(dir=ROOT/'validation') as tmp:
            for real_z in (False,True):
                path=Path(tmp)/f'{real_z}.dxf'
                write_dxf(path,lines,points(),[],Settings(contour_z=real_z),(x[0],x[-1],y[0],y[-1]),1.)
                doc=ezdxf.readfile(path)
                self.assertFalse(doc.audit().has_errors)
                contours=[e for e in doc.modelspace().query('POLYLINE') if e.dxf.layer.startswith('RH_')]
                self.assertEqual(len(contours),len(lines))
                for entity,(level,_) in zip(contours,lines):
                    for vertex in entity.vertices:
                        self.assertAlmostEqual(vertex.dxf.location.z,level if real_z else 0)
                        self.assertGreater(vertex.dxf.location.x,834999)

    def test_excel_sheet_header_and_cached_formula(self):
        with tempfile.TemporaryDirectory(dir=ROOT/'validation') as tmp:
            path=Path(tmp)/'input.xlsx'
            rows=[['Project'],HEAD]+[list(r) for r in ROWS]
            rows[2][3]=('0-10',-10)
            fixture_xlsx(path,rows)
            self.assertEqual(sheet_names(path),['Cover','Boreholes'])
            table=read_table(path,'Boreholes',2)
            np.testing.assert_allclose(extract_points(table,infer_columns(table.headers)).xyz,points().xyz)
            rows[2][3]=('0-10',None)
            fixture_xlsx(path,rows)
            table=read_table(path,'Boreholes',2)
            with self.assertRaises(InputError):extract_points(table,infer_columns(table.headers))

    def test_csv_unicode_bom_and_semicolon(self):
        with tempfile.TemporaryDirectory(dir=ROOT/'validation') as tmp:
            path=Path(tmp)/'input.csv'
            path.write_text('孔号;Easting;Northing;岩面标高\n甲;0;0;-1\n乙;1;0;-2\n丙;0;1;-3\n',encoding='utf-8-sig')
            table=read_table(path)
            self.assertEqual(extract_points(table,infer_columns(table.headers)).ids,['甲','乙','丙'])

    def test_invalid_settings(self):
        for setting in (Settings(interval=0),Settings(interval=float('nan')),Settings(nx=1),Settings(text_height=-1),Settings(bounds=(1,0,0,1))):
            with self.assertRaises(InputError):setting.check()

    def test_gbk_and_utf16_csv(self):
        content='孔号,Easting,Northing,Rockhead\nBH1,100,200,-1\nBH2,110,200,-2\nBH3,100,210,-3\n'
        with tempfile.TemporaryDirectory(dir=ROOT/'validation') as tmp:
            for encoding in ('gb18030','utf-16'):
                with self.subTest(encoding=encoding):
                    path=Path(tmp)/'data.csv';path.write_text(content,encoding=encoding)
                    table=read_table(path)
                    self.assertEqual(extract_points(table,infer_columns(table.headers)).ids,['BH1','BH2','BH3'])


if __name__=='__main__':unittest.main(verbosity=2)
