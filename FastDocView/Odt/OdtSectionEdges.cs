namespace FastDocView.Odt;

/// <summary>Whether a text:section begins or ends right after a block: where one does, one that opens says so.</summary>
public enum OdtSectionEdge : byte { None, Closes, Opens }

/// <summary>Reads <see cref="OdtBodyBlockScanner.SectionEdges"/>.</summary>
internal static class OdtSectionEdges
{
    public static OdtSectionEdge After(IReadOnlyList<int> edges, int blockIndex)
    {
        int low = 0, high = edges.Count;
        while (low < high) { int middle = (low + high) / 2; if (edges[middle] < 2 * blockIndex) low = middle + 1; else high = middle; }
        return low >= edges.Count || edges[low] / 2 != blockIndex ? OdtSectionEdge.None : edges[low] % 2 == 1 ? OdtSectionEdge.Opens : OdtSectionEdge.Closes;
    }
}
