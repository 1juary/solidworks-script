"""Read-only in-process measurements. No persistent registration or macro settings."""
import math
from pathlib import Path
import struct
from tempfile import TemporaryDirectory

import win32com.client

# Write raw VBA Doubles, never localized/rounded text. The only interpolated
# values are a temporary filename, A–P masks and a boolean, never model-supplied strings.
_PROGRAM = r'''
Sub writeName(ByVal f As Integer, ByVal s As String)
 Dim n As Long, buf() As Byte
 n = LenB(s)
 Put #f, , n
 If n > 0 Then
  buf = s
  Put #f, , buf
 End If
End Sub

Sub main()
 On Error GoTo failed
 Dim flags As String, pos As Long, mask As Long
 @FLAGS@
 Dim m As Object, b As Object, arr As Variant, v As Variant
 Dim f As Integer, kind As Long, pass As Long, n As Long, i As Long, j As Long
 Dim x As Double, y As Double, z As Double, dx As Double, dy As Double, dz As Double
 Dim result(0 To 17) As Double
 Dim sg As Double, value As Double, proj As Boolean, axis As Long
 Set m = Application.SldWorks.ActiveDoc
 If m.GetType <> 1 Then Exit Sub
 proj = @PROJ@
 If proj Then v = m.ActiveView.Orientation3.ArrayData
 f = FreeFile
 Open "@OUTPUT@" For Binary Access Write As #f
 writeName f, m.GetTitle
 writeName f, m.GetPathName
 writeName f, m.ConfigurationManager.ActiveConfiguration.Name
 For kind = 0 To 1
  For pass = 0 To 1
   arr = m.GetBodies2(kind, CBool(pass))
   n = 0
   If Not IsEmpty(arr) Then n = UBound(arr) + 1
   Put #f, , n
   For i = 0 To n - 1
    Set b = arr(i)
    writeName f, b.Name
    If pass = 1 Then
     If proj Then
      pos = pos + 1
      mask = Asc(Mid$(flags, pos, 1)) - 65
     End If
     For j = 0 To IIf(proj, 3, 5)
      If proj And (mask And (2 ^ j)) = 0 Then GoTo skipPoint
      axis = j Mod IIf(proj, 2, 3)
      sg = IIf(j < IIf(proj, 2, 3), -1#, 1#)
      If proj Then
       dx = v(axis)
       dy = v(axis + 3)
       dz = v(axis + 6)
      Else
       dx = IIf(axis = 0, 1#, 0#)
       dy = IIf(axis = 1, 1#, 0#)
       dz = IIf(axis = 2, 1#, 0#)
      End If
      If Not b.GetExtremePoint(sg * dx, sg * dy, sg * dz, x, y, z) Then GoTo failed
      value = x * dx + y * dy + z * dz
      If proj Then
       result(j) = value
      Else
       result(3 * j) = x
       result(3 * j + 1) = y
       result(3 * j + 2) = z
      End If
skipPoint:
     Next j
     Put #f, , result
    End If
   Next i
  Next pass
 Next kind
 n = 123456
 Put #f, , n
failed:
 If f > 0 Then Close #f
End Sub
'''


class BatchBody:
    def __init__(self, name):
        self.Name = name


class BatchPart:
    def __init__(self, data, identity, projection=False):
        from io import BytesIO
        stream = BytesIO(data)

        def count():
            n, = struct.unpack("<i", stream.read(4))
            if not 0 <= n <= len(data) and n != 123456:
                raise ValueError("无效的批量数据长度")
            return n

        def name():
            return stream.read(count()).decode("utf-16-le")

        if tuple(name() for _ in range(3)) != identity:
            raise ValueError("批量测量期间活动零件或配置已改变")
        self.groups = {}
        fmt = struct.Struct("<18d")
        for kind in (0, 1):
            for visible in (False, True):
                group = self.groups[kind, visible] = []
                for _ in range(count()):
                    body = BatchBody(name())
                    if visible:
                        values = [v * 1000 for v in fmt.unpack(stream.read(fmt.size))]
                        if not all(map(math.isfinite, values)):
                            raise ValueError("极值包含无效数值")
                        if projection:
                            body.extrema_mm = values[:4]
                        else:
                            body.points = [values[i:i+3] for i in range(0, 18, 3)]
                            body.extrema_mm = [p[i % 3] for i, p in enumerate(body.points)]
                    group.append(body)
        if count() != 123456 or stream.read():
            raise ValueError("批量极值数据不完整")

    def GetBodies2(self, kind, visible):
        return self.groups[kind, visible]

    def visible(self):
        return self.groups[0, True] + self.groups[1, True]

    def project(self, app, identity, matrix):
        bodies = self.visible()
        axes = [matrix[i:9:3] for i in (0, 1)]
        flags = [0] * len(bodies)
        for j, axis in enumerate(axes * 2):
            dx, dy, dz = [v * (-1 if j < 2 else 1) for v in axis]
            # Every measured point is on the body. A box whose best corner is
            # below a known point cannot determine the projected silhouette.
            lower = max(dx*x + dy*y + dz*z for b in bodies for x, y, z in b.points)
            for i, b in enumerate(bodies):
                upper = sum(v*b.extrema_mm[k + (3 if v > 0 else 0)]
                            for k, v in enumerate((dx, dy, dz)))
                if upper >= lower - 1e-8:
                    flags[i] |= 1 << j
        projected = measure(app, identity, flags)
        # GetBodies2 does not guarantee ordering. Retry without pruning on
        # ambiguous identifiers or reordered bodies.
        keys = [(k, b.Name) for k in (0, 1) for b in self.groups[k, True]]
        after = [(k, b.Name) for k in (0, 1) for b in projected.groups[k, True]]
        if sorted(keys) != sorted(after):
            raise ValueError("投影时可见体发生变化")
        if keys != after or len(set(keys)) != len(keys) or any(not n for _, n in keys):
            flags = [15] * len(bodies)
            projected = measure(app, identity, flags)
            if sorted(keys) != sorted((k, b.Name) for k in (0, 1) for b in projected.groups[k, True]):
                raise ValueError("投影时可见体发生变化")
        return [fn(b.extrema_mm[j] for b, mask in zip(projected.visible(), flags) if mask & (1 << j))
                for j, fn in enumerate((min, min, max, max))]


def measure(app, identity, flags=None):
    projection = flags is not None
    if flags and any(not 0 <= mask <= 15 for mask in flags):
        raise ValueError("无效投影掩码")
    masks = "".join(chr(65 + mask) for mask in flags or ())
    assignments = "\n ".join('flags = flags & "' + masks[i:i+500] + '"'
                              for i in range(0, len(masks), 500))
    with TemporaryDirectory(prefix="sw_measure_") as directory:
        path = Path(directory) / "measure.swb"
        output = path.with_suffix(".bin")
        if any(c in str(output) for c in (chr(34), chr(10), chr(13))):
            raise ValueError("无效临时目录")
        program = _PROGRAM.replace("@FLAGS@", assignments).replace("@PROJ@", str(projection)).replace("@OUTPUT@", str(output))
        path.write_text(program, encoding="mbcs")
        error = win32com.client.VARIANT(16387, 0)
        ok = app.RunMacro2(str(path), "", "main", 1, error)
        if not ok or not output.exists():
            raise RuntimeError(f"SolidWorks 批量测量失败，宏错误码 {error.value}")
        try:
            return BatchPart(output.read_bytes(), identity, projection)
        except struct.error as exc:
            raise ValueError("批量测量未取得完整极值") from exc
