using System;
using System.Collections.Generic;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Geometry;
using Autodesk.AutoCAD.Runtime;

public class WirePlugin
{
    [CommandMethod("CountConnectedWires")]
    public void CountConnectedWires()
    {
        Document doc = Application.DocumentManager.MdiActiveDocument;

        if (doc == null)
            return;

        Editor ed = doc.Editor;
        Database db = doc.Database;

        // STEP 1 : Select wires using crossing window
        SelectionSet? wireSet = GetWireSelectionSet(ed);

        if (wireSet == null)
            return;

        // STEP 2 : Select target object
        PromptEntityResult entRes =
            ed.GetEntity("\nSelect object to check connections: ");

        if (entRes.Status != PromptStatus.OK)
            return;

        List<Point3d> connectionPoints = new List<Point3d>();

        using (Transaction tr = db.TransactionManager.StartTransaction())
        {
            Entity? target =
                tr.GetObject(entRes.ObjectId, OpenMode.ForRead) as Entity;

            if (target == null)
                return;

            foreach (SelectedObject obj in wireSet)
            {
                if (obj == null)
                    continue;

                // Skip selected target object
                if (obj.ObjectId == entRes.ObjectId)
                    continue;

                Entity? wire =
                    tr.GetObject(obj.ObjectId, OpenMode.ForRead) as Entity;

                if (wire == null)
                    continue;

                // Only curve objects
                if (!IsWireEntity(wire))
                    continue;

                AddConnectionPoints(wire, target, connectionPoints);
            }

            tr.Commit();
        }

        ed.WriteMessage(
            $"\nConnected wires count = {connectionPoints.Count}");
    }

    // WINDOW SELECTION
    private SelectionSet? GetWireSelectionSet(Editor ed)
    {
        PromptPointResult p1 =
            ed.GetPoint("\nSpecify first corner: ");

        if (p1.Status != PromptStatus.OK)
            return null;

        PromptCornerOptions p2opt =
            new PromptCornerOptions(
                "\nSpecify opposite corner: ",
                p1.Value);

        PromptPointResult p2 = ed.GetCorner(p2opt);

        if (p2.Status != PromptStatus.OK)
            return null;

        PromptSelectionResult res =
            ed.SelectCrossingWindow(p1.Value, p2.Value);

        if (res.Status != PromptStatus.OK)
        {
            ed.WriteMessage("\nNo objects found.");
            return null;
        }

        ed.WriteMessage(
            $"\nTotal objects selected = {res.Value.Count}");

        return res.Value;
    }

    // INTERSECTION LOGIC

    private void AddConnectionPoints(
        Entity wire,
        Entity target,
        List<Point3d> connectionPoints)
    {
        Point3dCollection pts = new Point3dCollection();

        try
        {
            wire.IntersectWith(
                target,
                Intersect.OnBothOperands,
                pts,
                IntPtr.Zero,
                IntPtr.Zero);
        }
        catch
        {
            return;
        }

        foreach (Point3d point in pts)
        {
            if (!ContainsPoint(connectionPoints, point))
            {
                connectionPoints.Add(point);
            }
        }
    }

    // CHECK ENTITY TYPE

    private bool IsWireEntity(Entity entity)
    {
        return entity is Curve;
    }

    // REMOVE DUPLICATE POINTS

    private bool ContainsPoint(
        List<Point3d> points,
        Point3d point)
    {
        const double tolerance = 0.001;

        foreach (Point3d existingPoint in points)
        {
            if (existingPoint.DistanceTo(point) <= tolerance)
            {
                return true;
            }
        }

        return false;
    }
}