using System;
using System.Globalization;

namespace PptSelectionExport
{
    /// <summary>
    /// The symbols the library comes with, drawn here from the standard conventions (IEEE 315, IEC 60617, GB/T 4728):
    /// no one else's drawings, so they can be shared under the add-in's licence. Coordinates are points, y down;
    /// a two-terminal part runs from x = 0 to 60 with its leads, a vertical one from y = 0 to 60, so parts line up
    /// on a 5 pt grid and their ends meet.
    /// </summary>
    internal static class SymbolCatalog
    {
        public static readonly SymbolCategory[] Categories =
            { SymbolCategory.Passive, SymbolCategory.Sources, SymbolCategory.Semiconductors, SymbolCategory.Logic, SymbolCategory.Signal };

        public static Symbol Find(string id)
        {
            foreach (Symbol s in All) if (s.Id == id) return s;
            return null;
        }

        public static string CategoryName(SymbolCategory c)
        {
            switch (c)
            {
                case SymbolCategory.Passive: return Strings.T("lib.cat.passive");
                case SymbolCategory.Sources: return Strings.T("lib.cat.sources");
                case SymbolCategory.Semiconductors: return Strings.T("lib.cat.semi");
                case SymbolCategory.Logic: return Strings.T("lib.cat.logic");
                default: return Strings.T("lib.cat.signal");
            }
        }

        // ------------------------------------------------------------ pieces used by several symbols

        private static string F(string format, params object[] args) { return string.Format(CultureInfo.InvariantCulture, format, args); }

        private static string Plus(float x, float y, float r) { return F("M{0} {1} H{2} M{3} {4} V{5}", x - r, y, x + r, x, y - r, y + r); }

        private static string Minus(float x, float y, float r) { return F("M{0} {1} H{2}", x - r, y, x + r); }

        /// <summary>One period of a sine wave, <paramref name="w"/> wide, centred on (cx, y), <paramref name="a"/> high.</summary>
        private static string Tilde(float cx, float y, float w, float a)
        {
            float x0 = cx - w / 2, h = w / 2;
            return F("M{0} {1} C{2} {3} {4} {3} {5} {1} C{6} {7} {8} {7} {9} {1}",
                x0, y, x0 + 0.36f * h, y - 1.33f * a, x0 + 0.64f * h, x0 + h, x0 + 1.36f * h, y + 1.33f * a, x0 + 1.64f * h, x0 + w);
        }

        /// <summary>A filled arrowhead on the line from (x1, y1) to (x2, y2), its tip at fraction <paramref name="at"/> of the way.</summary>
        private static string Head(float x1, float y1, float x2, float y2, float at)
        {
            const float len = 6f, half = 2.6f;
            float dx = x2 - x1, dy = y2 - y1, l = (float)Math.Sqrt(dx * dx + dy * dy);
            dx /= l; dy /= l;
            float tx = x1 + (x2 - x1) * at, ty = y1 + (y2 - y1) * at, bx = tx - dx * len, by = ty - dy * len;
            return F("F:M{0} {1} L{2} {3} L{4} {5} Z", tx, ty, bx - dy * half, by + dx * half, bx + dy * half, by - dx * half);
        }

        /// <summary>The slash through a wave in a filter symbol: that band does not pass.</summary>
        private static string Strike(float x, float y) { return F("M{0} {1} L{2} {3}", x - 3, y + 5, x + 3, y - 5); }

        /// <summary>
        /// A filter as IEC 60617 draws it: waves for high (top) to low (bottom) frequencies in a square, a slash through
        /// the ones it stops. Low-pass: two waves, the upper struck; high-pass: the lower struck; band-pass: three waves,
        /// the upper and the lower struck.
        /// </summary>
        private static string Filter(string kind)
        {
            const string box = "M15 5 H45 V45 H15 Z;M0 25 H15;M45 25 H60;";
            if (kind == "band")
                return box + Tilde(30, 15, 16, 2.5f) + ";" + Tilde(30, 25, 16, 2.5f) + ";" + Tilde(30, 35, 16, 2.5f) + ";" + Strike(30, 15) + ";" + Strike(30, 35);
            return box + Tilde(30, 19, 16, 2.5f) + ";" + Tilde(30, 31, 16, 2.5f) + ";" + Strike(30, kind == "low" ? 19 : 31);
        }

        /// <summary>Gate, channel (broken: enhancement mode) and drain and source of a MOSFET; drain on top.</summary>
        private const string MosBody = "M0 30 H13;M13 18 V42;M19 16 V24;M19 26 V34;M19 36 V44;M19 20 H34 V0;M19 40 H34 V60";

        private const string Coil = "A3.75 5.5 0 0 1 22.5 12 A3.75 5.5 0 0 1 30 12 A3.75 5.5 0 0 1 37.5 12 A3.75 5.5 0 0 1 45 12";

        private static Symbol S(SymbolCategory c, string id, string zh, string en, string keywords, string spec)
        {
            return new Symbol(c, id, zh, en, keywords, spec);
        }

        private const SymbolCategory P = SymbolCategory.Passive, V = SymbolCategory.Sources, Q = SymbolCategory.Semiconductors,
                                     L = SymbolCategory.Logic, G = SymbolCategory.Signal;

        public static readonly Symbol[] All =
        {
            // ---- passive parts
            S(P, "resistor-iec", "电阻", "Resistor", "R 电阻器 国标 IEC GB 矩形",
                "M0 10 H15;M45 10 H60;M15 5 H45 V15 H15 Z"),
            S(P, "resistor-us", "电阻（美式）", "Resistor (US)", "R 电阻器 IEEE ANSI zigzag 锯齿",
                "M0 10 H15 L17.5 4 L22.5 16 L27.5 4 L32.5 16 L37.5 4 L42.5 16 L45 10 H60"),
            S(P, "potentiometer", "电位器", "Potentiometer", "RP pot 滑动变阻器 可调 wiper",
                "M0 20 H15;M45 20 H60;M15 15 H45 V25 H15 Z;A:30,2,30,15"),
            S(P, "resistor-variable", "可变电阻", "Variable resistor", "R 可调电阻 rheostat 变阻器",
                "M0 15 H15;M45 15 H60;M15 10 H45 V20 H15 Z;A:18,27,43,3"),
            S(P, "capacitor", "电容", "Capacitor", "C 电容器 cap",
                "M0 12 H27;M33 12 H60;M27 2 V22;M33 2 V22"),
            S(P, "capacitor-polarized", "电解电容", "Polarized capacitor", "C 电容 有极性 electrolytic polar",
                "M0 12 H27;M27 2 V22;M35 2 Q29 12 35 22;M32 12 H60;" + Plus(21, 4.5f, 2.5f)),
            S(P, "capacitor-variable", "可变电容", "Variable capacitor", "C 电容 可调 trimmer",
                "M0 15 H27;M33 15 H60;M27 5 V25;M33 5 V25;A:17,27,43,3"),
            S(P, "inductor", "电感", "Inductor", "L 线圈 电感器 coil choke",
                "M0 12 H15 " + Coil + " H60"),
            S(P, "inductor-core", "铁芯电感", "Iron-core inductor", "L 电感 磁芯 core choke",
                "M0 12 H15 " + Coil + " H60;M15 1 H45;M15 3.5 H45"),
            S(P, "transformer", "变压器", "Transformer", "T 互感 coupled 线圈",
                "M0 15 H15 A5.5 3.75 0 0 1 15 22.5 A5.5 3.75 0 0 1 15 30 A5.5 3.75 0 0 1 15 37.5 A5.5 3.75 0 0 1 15 45 H0;" +
                "M50 15 H35 A5.5 3.75 0 0 0 35 22.5 A5.5 3.75 0 0 0 35 30 A5.5 3.75 0 0 0 35 37.5 A5.5 3.75 0 0 0 35 45 H50;" +
                "M23.5 12 V48;M26.5 12 V48"),
            S(P, "crystal", "晶振", "Crystal", "Y X 石英 晶体 谐振器 quartz resonator",
                "M0 12 H20;M40 12 H60;M20 4 V20;M40 4 V20;M24 2 H36 V22 H24 Z"),
            S(P, "fuse", "保险丝", "Fuse", "F 熔断器",
                "M0 10 H60;M15 5 H45 V15 H15 Z"),
            S(P, "switch", "开关", "Switch", "S K SPST 单刀单掷",
                "M0 12 H18;M42 12 H60;M18 12 L40 2;D:18,12,1.8;D:42,12,1.8"),

            // ---- sources, ground and meters
            S(V, "source-dc", "直流电压源", "DC voltage source", "V 电压源 电源 VCC",
                "M15 0 V18;M15 42 V60;O:15,30,12;" + Plus(15, 24, 3) + ";" + Minus(15, 36.5f, 3)),
            S(V, "source-ac", "交流电压源", "AC voltage source", "V 交流 信号源 sine 正弦",
                "M15 0 V18;M15 42 V60;O:15,30,12;" + Tilde(15, 30, 14, 3.5f)),
            S(V, "source-current", "电流源", "Current source", "I 恒流源",
                "M15 0 V18;M15 42 V60;O:15,30,12;A:15,39,15,21"),
            S(V, "source-controlled-voltage", "受控电压源", "Controlled voltage source", "VCVS CCVS 受控源 dependent",
                "M15 0 V17;M15 43 V60;M15 17 L28 30 L15 43 L2 30 Z;" + Plus(15, 24.5f, 3) + ";" + Minus(15, 36, 3)),
            S(V, "source-controlled-current", "受控电流源", "Controlled current source", "VCCS CCCS 受控源 dependent",
                "M15 0 V17;M15 43 V60;M15 17 L28 30 L15 43 L2 30 Z;A:15,38,15,22"),
            S(V, "battery", "电池", "Battery", "E BT 电源 cell",
                "M15 0 V26;M3 26 H27;F:M9 32 H21 V35 H9 Z;M15 35 V60;" + Plus(25, 18.5f, 2.5f)),
            S(V, "ground", "接地", "Ground", "GND 地",
                "M15 0 V14;M3 14 H27;M7.5 19.5 H22.5;M12 25 H18"),
            S(V, "ground-signal", "信号地", "Signal ground", "GND 地 三角",
                "M15 0 V14;M4 14 H26 L15 26 Z"),
            S(V, "vdd", "电源 VDD", "Supply (VDD)", "VCC 电源轨 rail",
                "M15 36 V14;M4 14 H26;T:15,6,9,VDD"),
            S(V, "node", "连接点", "Junction", "节点 node dot",
                "D:3,3,2.6"),
            S(V, "terminal", "端子", "Terminal", "端口 port 引出端",
                "O:3.5,3.5,3.5"),
            S(V, "voltmeter", "电压表", "Voltmeter", "V 表 meter",
                "M0 15 H18;M42 15 H60;O:30,15,12;T:30,15,13,V"),
            S(V, "ammeter", "电流表", "Ammeter", "A 表 meter",
                "M0 15 H18;M42 15 H60;O:30,15,12;T:30,15,13,A"),

            // ---- semiconductors
            S(Q, "diode", "二极管", "Diode", "D VD 整流",
                "M0 12 H22;M38 12 H60;F:M22 4 L38 12 L22 20 Z;M38 4 V20"),
            S(Q, "diode-zener", "稳压二极管", "Zener diode", "D 齐纳 稳压管",
                "M0 12 H22;M38 12 H60;F:M22 4 L38 12 L22 20 Z;M34.5 21.5 L38 20 V4 L41.5 2.5"),
            S(Q, "diode-schottky", "肖特基二极管", "Schottky diode", "D SBD",
                "M0 12 H22;M38 12 H60;F:M22 4 L38 12 L22 20 Z;M42 7 V4 H38 V20 H34 V17"),
            S(Q, "led", "发光二极管", "LED", "D 发光 LED",
                "M0 18 H22;M38 18 H60;F:M22 10 L38 18 L22 26 Z;M38 10 V26;A:28,6,35,-1;A:34,8,41,1"),
            S(Q, "photodiode", "光电二极管", "Photodiode", "D 光敏 探测器 detector",
                "M0 18 H22;M38 18 H60;F:M22 10 L38 18 L22 26 Z;M38 10 V26;A:36,-2,29,5;A:42,0,35,7"),
            S(Q, "npn", "NPN 三极管", "NPN transistor", "Q BJT 晶体管 三极管",
                "M0 30 H20;M20 18 V42;M20 25 L36 15 V0;M20 35 L36 45 V60;" + Head(20, 35, 36, 45, 0.8f)),
            S(Q, "pnp", "PNP 三极管", "PNP transistor", "Q BJT 晶体管 三极管",
                "M0 30 H20;M20 18 V42;M36 0 V15 L20 25;M20 35 L36 45 V60;" + Head(36, 15, 20, 25, 0.75f)),
            S(Q, "nmos", "NMOS 管", "NMOS transistor", "M MOSFET 场效应管 N沟道 增强型",
                MosBody + ";M20 30 H34 V40;" + Head(30, 30, 20, 30, 1f)),
            S(Q, "pmos", "PMOS 管", "PMOS transistor", "M MOSFET 场效应管 P沟道 增强型",
                MosBody + ";M20 30 H34 V20;" + Head(20, 30, 30, 30, 1f)),
            S(Q, "nmos4", "NMOS 管（四端）", "NMOS (4 terminals)", "M MOSFET 场效应管 衬底 body bulk",
                MosBody + ";M20 30 H48;" + Head(30, 30, 20, 30, 1f)),
            S(Q, "pmos4", "PMOS 管（四端）", "PMOS (4 terminals)", "M MOSFET 场效应管 衬底 body bulk",
                MosBody + ";M20 30 H48;" + Head(20, 30, 30, 30, 1f)),
            S(Q, "opamp", "运算放大器", "Op-amp", "U 运放 opamp 比较器 comparator",
                "M15 5 L60 30 L15 55 Z;M0 17 H15;M0 43 H15;M60 30 H72;" + Minus(21, 17, 3) + ";" + Plus(21, 43, 3)),

            // ---- digital logic
            S(L, "and", "与门", "AND gate", "AND 逻辑门 gate",
                "M15 5 H30 A15 15 0 0 1 30 35 H15 Z;M0 12 H15;M0 28 H15;M45 20 H60"),
            S(L, "nand", "与非门", "NAND gate", "NAND 逻辑门 gate",
                "M15 5 H30 A15 15 0 0 1 30 35 H15 Z;M0 12 H15;M0 28 H15;O:48,20,3;M51 20 H62"),
            S(L, "or", "或门", "OR gate", "OR 逻辑门 gate",
                "M13 5 Q30 5 47 20 Q30 35 13 35 Q21 20 13 5 Z;M0 12 H15.9;M0 28 H15.9;M47 20 H60"),
            S(L, "nor", "或非门", "NOR gate", "NOR 逻辑门 gate",
                "M13 5 Q30 5 47 20 Q30 35 13 35 Q21 20 13 5 Z;M0 12 H15.9;M0 28 H15.9;O:50,20,3;M53 20 H64"),
            S(L, "xor", "异或门", "XOR gate", "XOR 逻辑门 gate",
                "M9 5 Q17 20 9 35;M15 5 Q32 5 49 20 Q32 35 15 35 Q23 20 15 5 Z;M0 12 H11.9;M0 28 H11.9;M49 20 H62"),
            S(L, "not", "非门", "NOT gate (inverter)", "NOT 反相器 inverter 逻辑门",
                "M15 5 L41 20 L15 35 Z;O:44,20,3;M0 20 H15;M47 20 H60"),
            S(L, "buffer", "缓冲器", "Buffer", "BUF 驱动 driver 逻辑门",
                "M15 5 L45 20 L15 35 Z;M0 20 H15;M45 20 H60"),
            S(L, "dff", "D 触发器", "D flip-flop", "DFF 触发器 寄存器 register latch",
                "M15 5 H55 V65 H15 Z;M0 20 H15;M0 50 H15;M15 44 L22 50 L15 56;M55 20 H70;M55 50 H70;" +
                "T:22,20,9,D;T:48,20,9,Q;T:48,50,9,Q;M45.5 44 H50.5"),
            S(L, "mux", "多路选择器", "Multiplexer", "MUX 选择器 数据选择器",
                "M20 5 L40 15 V55 L20 65 Z;M0 20 H20;M0 50 H20;M40 35 H60;M30 60 V75;T:25,20,8,0;T:25,50,8,1"),
            S(L, "adder", "加法器", "Adder", "Σ 求和 sum ALU",
                "M15 5 H45 V45 H15 Z;M0 15 H15;M0 35 H15;M45 25 H60;T:30,25,17,Σ"),

            // ---- RF and signal flow
            S(G, "amplifier", "放大器", "Amplifier", "AMP LNA PA 增益 gain",
                "M15 5 L45 20 L15 35 Z;M0 20 H15;M45 20 H60"),
            S(G, "mixer", "混频器", "Mixer", "乘法器 multiplier LO 本振",
                "O:20,20,12;M11.5 11.5 L28.5 28.5;M28.5 11.5 L11.5 28.5;M0 20 H8;M32 20 H44;M20 32 V44"),
            S(G, "summing", "求和点", "Summing junction", "加法 sum 比较点",
                "O:20,20,10;M14 20 H26;M20 14 V26;M0 20 H10;M30 20 H42;M20 30 V42"),
            S(G, "oscillator", "振荡器", "Oscillator", "OSC VCO 信号源 本振",
                "O:15,15,12;" + Tilde(15, 15, 14, 3.5f) + ";M27 15 H42"),
            S(G, "filter-lowpass", "低通滤波器", "Low-pass filter", "LPF 滤波器 filter",
                Filter("low")),
            S(G, "filter-highpass", "高通滤波器", "High-pass filter", "HPF 滤波器 filter",
                Filter("high")),
            S(G, "filter-bandpass", "带通滤波器", "Band-pass filter", "BPF 滤波器 filter",
                Filter("band")),
            S(G, "antenna", "天线", "Antenna", "ANT 天线 aerial",
                "M15 50 V4;M4 4 L15 18 L26 4"),
            S(G, "integrator", "积分器", "Integrator", "∫ 积分",
                "M15 5 H45 V45 H15 Z;M0 25 H15;M45 25 H60;T:30,25,18,∫"),
            S(G, "speaker", "扬声器", "Speaker", "喇叭 loudspeaker",
                "M10 13 H17 V27 H10 Z;M17 13 L28 4 V36 L17 27;M0 17 H10;M0 23 H10"),
            S(G, "microphone", "麦克风", "Microphone", "MIC 话筒 传声器",
                "O:20,18,10;M10 6 V30;M20 28 V40"),
        };
    }
}
