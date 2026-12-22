using System;
using System.Collections.Generic;
using System.Text;
using System.Xml.Linq;

namespace WordClient.Core.Services
{
    public static partial class OpenXmlDocumentExporter
    {
        /// <summary>Converts a LaTeX expression into a self-contained Office Math equation.</summary>
        public static XElement ConvertLatexToOmml(string latex)
        {
            if (latex == null) throw new ArgumentNullException(nameof(latex));
            try
            {
                return new XElement(M + "oMath", new LatexParser(latex).ReadSequence());
            }
            catch (FormatException)
            {
                // Incomplete input should remain editable, without losing the rest of the document.
                return new XElement(M + "oMath", MathRun(latex));
            }
        }

        private static XElement MathRun(string text) =>
            new XElement(M + "r", new XElement(M + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), text));

        private static XElement MathValue(string name, string value) =>
            new XElement(M + name, new XAttribute(M + "val", value));

        private sealed class LatexParser
        {
            private const int MaxDepth = 64;
            private const string MatrixEnd = @"\end{pmatrix}";
            private readonly string _text;
            private int _position;
            private int _depth;

            public LatexParser(string text) => _text = text;

            private bool At(string token) =>
                string.CompareOrdinal(_text, _position, token, 0, token.Length) == 0;

            private bool Take(string token)
            {
                if (!At(token)) return false;
                _position += token.Length;
                return true;
            }

            private void Expect(string token)
            {
                if (!Take(token)) throw new FormatException($"Expected '{token}' at {_position}.");
            }

            private void SkipSpaces()
            {
                while (_position < _text.Length && char.IsWhiteSpace(_text[_position])) _position++;
            }

            private string ReadCharacter()
            {
                if (_position >= _text.Length) throw new FormatException("Missing math argument.");
                int length = char.IsSurrogatePair(_text, _position) ? 2 : 1;
                _position += length;
                return _text.Substring(_position - length, length);
            }

            private string ReadCommand()
            {
                int start = _position;
                while (_position < _text.Length && char.IsLetter(_text[_position])) _position++;
                return start == _position ? ReadCharacter() : _text.Substring(start, _position - start);
            }

            public List<XElement> ReadSequence(string? end = null, bool matrixCell = false)
            {
                var result = new List<XElement>();
                var text = new StringBuilder();
                while (true)
                {
                    SkipSpaces();
                    if (_position == _text.Length || (end != null && At(end))
                        || (matrixCell && (At("&") || At(@"\\")))) break;

                    var atom = ReadAtom(withScripts: true);
                    if (atom.Name == M + "r")
                    {
                        text.Append(atom.Value);
                        continue;
                    }
                    if (text.Length != 0)
                    {
                        result.Add(MathRun(text.ToString()));
                        text.Clear();
                    }
                    result.Add(atom);
                }
                if (text.Length != 0) result.Add(MathRun(text.ToString()));
                return result;
            }

            private List<XElement> ReadUntil(string end)
            {
                var body = ReadSequence(end);
                Expect(end);
                return body;
            }

            // An unbraced argument consumes one atom. In x_i^2 the superscript belongs
            // to x, whereas in x_{i^2} it belongs to i.
            private XElement ReadArgument(string name, bool withScripts = false)
            {
                SkipSpaces();
                if (Take("{")) return new XElement(M + name, ReadUntil("}"));
                if (At("}") || At(")") || At(@"\right") || At(MatrixEnd) || At("&") || At(@"\\") || _position == _text.Length)
                {
                    if (withScripts) return new XElement(M + name);
                    throw new FormatException("Missing math argument.");
                }
                return new XElement(M + name, ReadAtom(withScripts));
            }

            private XElement ReadAtom(bool withScripts)
            {
                if (++_depth > MaxDepth) throw new FormatException("Math nesting limit exceeded.");
                XElement atom;
                if (Take("{"))
                    atom = new XElement(M + "box", new XElement(M + "e", ReadUntil("}")));
                else if (Take("("))
                    atom = Delimit("(", ")", ReadUntil(")"));
                else if (Take(@"\"))
                    atom = ReadControl(ReadCommand());
                else
                    atom = MathRun(ReadCharacter());

                if (withScripts) atom = AttachScripts(atom);
                _depth--;
                return atom;
            }

            private (XElement? Sub, XElement? Sup) ReadScripts()
            {
                XElement? sub = null, sup = null;
                while (true)
                {
                    SkipSpaces();
                    if (sub == null && Take("_")) sub = ReadArgument("sub");
                    else if (sup == null && Take("^")) sup = ReadArgument("sup");
                    else return (sub, sup);
                }
            }

            private XElement AttachScripts(XElement atom)
            {
                var (sub, sup) = ReadScripts();
                if (sub == null && sup == null) return atom;
                var kind = sub == null ? "sSup" : sup == null ? "sSub" : "sSubSup";
                return new XElement(M + kind, new XElement(M + "e", atom), sub, sup);
            }

            private XElement ReadControl(string command)
            {
                switch (command)
                {
                    case "frac":
                        return new XElement(M + "f", ReadArgument("num"), ReadArgument("den"));
                    case "sqrt":
                        SkipSpaces();
                        var degree = Take("[") ? ReadUntil("]") : null;
                        return new XElement(M + "rad",
                            degree == null ? new XElement(M + "radPr", MathValue("degHide", "1")) : null,
                            new XElement(M + "deg", degree), ReadArgument("e"));
                    case "left":
                        var open = ReadDelimiter();
                        var body = ReadUntil(@"\right");
                        return Delimit(open, ReadDelimiter(), body);
                    case "sin" or "cos" or "log" or "max" or "min" or "ln" or "tan" or "tg" or "ctg" or "exp" or "lim" or "abs":
                        var name = MathRun(command);
                        name.AddFirst(new XElement(M + "rPr", MathValue("sty", "p")));
                        var function = new XElement(M + "fName", AttachScripts(name));
                        return new XElement(M + "func", function, ReadArgument("e", withScripts: true));
                    case "sum" or "int" or "prod" or "oint":
                        var symbol = command switch { "sum" => "∑", "prod" => "∏", "oint" => "∮", _ => "∫" };
                        var (sub, sup) = ReadScripts();
                        return new XElement(M + "nary",
                            new XElement(M + "naryPr", MathValue("chr", symbol),
                                MathValue("limLoc", command is "sum" or "prod" ? "undOvr" : "subSup"),
                                sub == null ? MathValue("subHide", "1") : null,
                                sup == null ? MathValue("supHide", "1") : null),
                            sub ?? new XElement(M + "sub"), sup ?? new XElement(M + "sup"),
                            ReadArgument("e", withScripts: true));
                    case "begin" when Take("{pmatrix}"):
                        return ReadMatrix();
                    case "hat" or "bar" or "vec" or "tilde":
                        var accent = command switch { "bar" => "̄", "vec" => "⃗", "tilde" => "̃", _ => "^" };
                        return new XElement(M + "acc", new XElement(M + "accPr", MathValue("chr", accent)), ReadArgument("e"));
                    case "overline":
                        return new XElement(M + "bar", new XElement(M + "barPr", MathValue("pos", "top")), ReadArgument("e"));
                    default:
                        return MathRun(command switch
                        {
                            "{" or "}" or "_" or "%" or "&" or "#" or " " => command,
                            "," or ";" or "quad" => " ",
                            "cdot" => "⋅", "times" => "×", "pm" => "±", "infty" => "∞",
                            "alpha" => "α", "beta" => "β", "gamma" => "γ", "delta" => "δ",
                            "theta" => "θ", "pi" => "π", "sigma" => "σ", "omega" => "ω",
                            _ => @"\" + command
                        });
                }
            }

            private string ReadDelimiter()
            {
                SkipSpaces();
                var token = Take(@"\") ? ReadCommand() : ReadCharacter();
                return token switch
                {
                    "." => "", "lbrace" => "{", "rbrace" => "}", "langle" => "⟨", "rangle" => "⟩",
                    "vert" or "lvert" or "rvert" => "|", "Vert" or "lVert" or "rVert" => "‖",
                    _ => token
                };
            }

            private static XElement Delimit(string open, string close, object body) =>
                new XElement(M + "d",
                    new XElement(M + "dPr", MathValue("begChr", open), MathValue("endChr", close)),
                    new XElement(M + "e", body));

            private XElement ReadMatrix()
            {
                var matrix = new XElement(M + "m");
                do
                {
                    var row = new XElement(M + "mr");
                    do
                    {
                        row.Add(new XElement(M + "e", ReadSequence(MatrixEnd, matrixCell: true)));
                    } while (Take("&"));
                    matrix.Add(row);
                    if (!Take(@"\\")) break;
                    SkipSpaces();
                } while (!At(MatrixEnd));
                Expect(MatrixEnd);
                return Delimit("(", ")", matrix);
            }
        }
    }
}
