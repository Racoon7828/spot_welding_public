import os
from OCC.Display.OCCViewer import Viewer3d
from OCC.Core.Quantity import Quantity_Color, Quantity_TOC_RGB, Quantity_TOC_sRGB

class OffscreenRenderer:
    def __init__(self, width=2000, height=1500):
        self.viewer = Viewer3d()
        self.viewer.Create()
        self.viewer.SetSize(width, height)
        self.viewer.SetModeShaded()
        self.viewer.View.SetBackgroundColor(Quantity_Color(1.0, 1.0, 1.0, Quantity_TOC_RGB))

    def render_panel(self, panel_shape, output_path, color=None):
        """
        Renders a single panel shape to an image file.
        color: tuple of (R, G, B) in range [0, 1]
        """
        self.viewer.EraseAll()
        
        from OCC.Core.Prs3d import Prs3d_LineAspect
        
        # 2. Revert to standard RGB (the user preferred the lighter pastel colors)
        if color:
            r, g, b = color
            q_color = Quantity_Color(r, g, b, Quantity_TOC_RGB)
        else:
            q_color = Quantity_Color(0, 0, 1, Quantity_TOC_RGB) # BLUE
            
        ais_shape = self.viewer.DisplayShape(panel_shape, color=q_color, update=False)[0]
        
        # Add basic material so it's not totally flat
        from OCC.Core.Graphic3d import Graphic3d_NOM_PLASTIC, Graphic3d_MaterialAspect
        mat = Graphic3d_MaterialAspect(Graphic3d_NOM_PLASTIC)
        mat.SetAmbientColor(q_color)
        mat.SetDiffuseColor(q_color)
        ais_shape.SetMaterial(mat)
        
        # 3. ABSOLUTE BULLETPROOF EDGES: Extract TopAbs_EDGE and display as a separate compound
        from OCC.Core.TopExp import TopExp_Explorer
        from OCC.Core.TopAbs import TopAbs_EDGE
        from OCC.Core.TopoDS import TopoDS_Compound, topods
        from OCC.Core.BRep import BRep_Builder
        
        builder = BRep_Builder()
        edge_comp = TopoDS_Compound()
        builder.MakeCompound(edge_comp)
        
        exp = TopExp_Explorer(panel_shape, TopAbs_EDGE)
        while exp.More():
            builder.Add(edge_comp, topods.Edge(exp.Current()))
            exp.Next()
            
        edge_color = Quantity_Color(0.2, 0.2, 0.2, Quantity_TOC_RGB)
        ais_wire = self.viewer.DisplayShape(edge_comp, color=edge_color, update=False)[0]
        ais_wire.SetDisplayMode(0) # Wireframe for the edges

        self.viewer.FitAll()
        self.viewer.ExportToImage(output_path)
