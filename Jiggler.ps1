#Requires -Version 5.1
<#
.SYNOPSIS
    マウスジグラー（規定操作・記録操作）。設定と記録はこの ps1ファイル自身に保存します。

.DESCRIPTION
    GUI は通知領域に常駐します。
    ウインドウは通知アイコンから開き、プロセスの終了は通知アイコンの「終了」で行います。
    -NoGui を付けると GUI なしで動き、Ctrl+C または Ctrl+D で終了します。
    手動のマウス・キーボード操作を検知すると自動操作を止め、操作が止まってから -ResumeAfterSec 秒後に再開します。
    マウスは SendInput の相対移動で動かし、ずれは位置補正で戻します。実行中はスリープ・画面オフも防止します。

    ■ 動かす際の手順（インストールせずに使う場合。Setup-Jiggler.cmd でインストールする場合は 2 だけで済みます）
    1. ps1 を PowerShell に関連付ける
       ps1 を右クリック →［プログラムから開く］→［別のプログラムを選択］→
       C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe を選び、［常にこのアプリを使う］にチェックを付けます。
       ※ この起動方法では、ps1 を置くフォルダのパスに空白を含めないでください。
    2. ダウンロードしたファイルのブロックを解除する
       ファイルを右クリック →［プロパティ］→［全般］タブの［セキュリティ］で［許可する］にチェックを付けて［OK］。
       ZIP で受け取った場合は、展開する前に ZIP のブロックを解除すると中のファイルもまとめて解除されます。
       （PowerShell では Unblock-File .\Jiggler.ps1 でも同じです）
    3. 実行ポリシーを必要最低限のレベルで有効にする
       PowerShell で次を実行します（現在のユーザーだけに適用、管理者権限は不要）。
         Set-ExecutionPolicy -Scope CurrentUser RemoteSigned
       RemoteSigned は、ローカルのスクリプトとブロックを解除したファイルだけを実行でき、
       インターネットから入手した署名のないスクリプトは実行しません。
       確認は Get-ExecutionPolicy -List。グループポリシーで指定されている場合はそちらが優先されます。

.PARAMETER NoGui
    GUI を開かずに実行します。Ctrl+C / Ctrl+D で後片付けをして終了します。既定値: オフ（GUI で常駐）
.PARAMETER Mode
    実行モード。Jiggle = 規定操作、Record = 記録、Play = 記録操作の再生。省略時は最後に開始したモード。
    既定値: 前回のモード（初回は Jiggle）
.PARAMETER ShowConfig
    何も動かさず、現在の設定と記録の有無を表示します。
.PARAMETER Force
    初期化・削除の確認を省略します。
.PARAMETER SaveSettings
    指定した値をこの ps1 に保存します。-Mode Record と併用すると記録も保存します。
.PARAMETER Reset
    保存した設定を初期値に戻します。
.PARAMETER ClearRecord
    保存した記録を削除します。
.PARAMETER All
    設定と記録の両方を初期化します。
.PARAMETER Pattern
    規定操作の移動パターン。Toggle = 往復、Circle = 円、Random = ランダム。既定値: Toggle
.PARAMETER Distance
    規定操作の移動幅（px, 1〜100）。既定値: 1
.PARAMETER IntervalSec
    規定操作の移動間隔（秒, 0〜3600）。既定値: 30
.PARAMETER ResumeAfterSec
    手動操作が止まってから再開するまでの秒数（1〜3600）。既定値: 60
.PARAMETER Loop
    記録操作のループ回数（0 = 無限）。既定値: 1
.PARAMETER CorrectionGain
    ずれを次の移動で戻す割合（0.1〜1.0）。既定値: 0.4
.PARAMETER CorrectionMaxPx
    1回の移動で戻す量の上限（px, 1〜10）。既定値: 3
.PARAMETER RecenterThresholdPx
    ずれがこれを超えたら目標まで移動し直します（px, 10〜500）。既定値: 50
.PARAMETER NoNotify
    通知（バルーン）を表示しません。既定値: オフ（表示する）
.PARAMETER Startup
    Windows の起動時に通知領域に常駐する登録（現ユーザーのRun）を On / Off します。この ps1 を登録します。

.EXAMPLE
    .\Jiggler.ps1
    既定の設定で GUI を開きます。
.EXAMPLE
    .\Jiggler.ps1 -NoGui -ResumeAfterSec 120
    GUI なしで規定操作を行い、手動操作が止まって2分後に再開します。
.EXAMPLE
    .\Jiggler.ps1 -NoGui -Mode Record -SaveSettings
    記録してps1ファイルに保存します（任意のキー入力で記録を停止）。
.EXAMPLE
    .\Jiggler.ps1 -NoGui -Mode Play -Loop 0
    保存した記録を無限ループで再生します。
.EXAMPLE
    .\Jiggler.ps1 -Reset -All -Force
    設定と記録をすべて初期化します。
#>
[CmdletBinding()]
param(
	[switch]$NoGui,
	[ValidateSet('Jiggle', 'Record', 'Play')][string]$Mode,
	[switch]$ShowConfig,
	[switch]$Force,
	[switch]$SaveSettings,
	[switch]$Reset,
	[switch]$ClearRecord,
	[switch]$All,
	[ValidateSet('Toggle', 'Circle', 'Random')][string]$Pattern,
	[ValidateRange(1, 100)][int]$Distance,
	[ValidateRange(0, 3600)][int]$IntervalSec,
	[ValidateRange(1, 3600)][int]$ResumeAfterSec,
	[ValidateRange(0, 100000)][int]$Loop,
	[ValidateRange(0.1, 1.0)][double]$CorrectionGain,
	[ValidateRange(1, 10)][int]$CorrectionMaxPx,
	[ValidateRange(10, 500)][int]$RecenterThresholdPx,
	[switch]$NoNotify,
	[ValidateSet('On', 'Off')][string]$Startup
)

# ===== 初期値（規定の設定。-Reset でこの値に戻ります。） =====
$Defaults = [ordered]@{
	Pattern             = 'Toggle'   # Toggle / Circle / Random
	Distance            = 1          # 移動幅 px
	IntervalSec         = 30         # 移動間隔 秒
	ResumeAfterSec      = 60         # 手動操作が止まってから再開するまで 秒
	Notify              = $true      # 通知（バルーン）を表示する
	Loop                = 1          # 記録操作のループ回数（0 = 無限）
	CorrectionGain      = 0.4        # 位置補正: ずれを戻す割合
	CorrectionMaxPx     = 3          # 位置補正: 1回で戻す量の上限 px
	RecenterThresholdPx = 50         # 位置補正: 移動し直すしきい値 px
	LastMode            = 'Jiggle'   # 最後に開始したモード（Jiggle / Play）
}

# ===== 内部定数 =====
$MaxRecordSec   = 600    # 記録の最大時間 秒（停止し忘れによる巨大化を防ぐ）
$CountdownSec   = 3      # 記録開始までの待ち時間 秒
$StartGraceSec  = 3      # 開始直後に手動操作を検知しない時間 秒
$IntervalJitter = 0.2    # 移動間隔の揺らぎ（±割合）
$StopTrimMs     = 1000   # GUI の停止ボタンで記録を止めたとき、末尾から削る移動の時間 ms
$RehookMin      = 5      # 低レベルフックを張り直す間隔 分
$RunKey         = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
$RunName        = 'MouseJiggler'

# ===== 保存領域（スクリプト自身が書き換えます。手で編集しないでください） =====
#<STORE>
$Saved = @{
}
$SavedRecordDate = ''
$SavedRecord = ''
#</STORE>

$ErrorActionPreference = 'Stop'
$SelfPath = $PSCommandPath

if ($env:OS -ne 'Windows_NT') { throw 'このスクリプトは Windows 専用です。' }

$EngineSource = @'
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Threading;

namespace JigV1
{
	// ---- Win32 API ----
	public static class N
	{
		[StructLayout(LayoutKind.Sequential)] public struct POINT { public int X; public int Y; }
		[StructLayout(LayoutKind.Sequential)] public struct MSLL { public POINT pt; public uint data; public uint flags; public uint time; public IntPtr extra; }
		[StructLayout(LayoutKind.Sequential)] public struct KBLL { public uint vk; public uint scan; public uint flags; public uint time; public IntPtr extra; }
		[StructLayout(LayoutKind.Sequential)] public struct MI { public int dx; public int dy; public uint data; public uint flags; public uint time; public IntPtr extra; }
		[StructLayout(LayoutKind.Sequential)] public struct INPUT { public uint type; public MI mi; }
		[StructLayout(LayoutKind.Sequential)] public struct LII { public uint size; public uint time; }
		public delegate IntPtr HookProc(int code, IntPtr w, IntPtr l);

		[DllImport("user32.dll", SetLastError = true)] public static extern IntPtr SetWindowsHookEx(int id, HookProc fn, IntPtr mod, uint tid);
		[DllImport("user32.dll")] public static extern bool UnhookWindowsHookEx(IntPtr h);
		[DllImport("user32.dll")] public static extern IntPtr CallNextHookEx(IntPtr h, int code, IntPtr w, IntPtr l);
		[DllImport("kernel32.dll", CharSet = CharSet.Unicode)] public static extern IntPtr GetModuleHandle(string name);
		[DllImport("user32.dll", SetLastError = true)] static extern uint SendInput(uint n, INPUT[] inputs, int size);
		[DllImport("user32.dll")] static extern bool GetCursorPos(out POINT p);
		[DllImport("user32.dll")] static extern bool GetLastInputInfo(ref LII i);
		[DllImport("user32.dll")] static extern int GetSystemMetrics(int i);
		[DllImport("user32.dll")] static extern IntPtr SetThreadDpiAwarenessContext(IntPtr c);
		[DllImport("user32.dll")] static extern bool SetProcessDPIAware();
		[DllImport("kernel32.dll")] static extern uint SetThreadExecutionState(uint flags);
		[DllImport("winmm.dll")] public static extern uint timeBeginPeriod(uint p);
		[DllImport("winmm.dll")] public static extern uint timeEndPeriod(uint p);

		public static volatile int LastInject;

		[DllImport("kernel32.dll")] static extern IntPtr GetConsoleWindow();
		[DllImport("kernel32.dll")] static extern uint GetConsoleProcessList(uint[] list, uint count);
		[DllImport("user32.dll")] static extern bool ShowWindow(IntPtr h, int cmd);

		// このプロセス専用に開かれたコンソール窓だけを隠す（既存のターミナルは隠さない）
		public static void HideOwnConsole()
		{
			IntPtr h = GetConsoleWindow();
			if (h == IntPtr.Zero) return;
			var l = new uint[4];
			if (GetConsoleProcessList(l, 4) <= 1) ShowWindow(h, 0);
		}

		public static void DpiAware() { try { SetProcessDPIAware(); } catch { } }

		// スリープ・画面オフ防止（ES_CONTINUOUS | ES_SYSTEM_REQUIRED | ES_DISPLAY_REQUIRED）
		public static void Awake(bool on) { SetThreadExecutionState(on ? 0x80000003u : 0x80000000u); }

		// 座標は常に物理ピクセルで扱う（フックの座標と合わせるため）
		static IntPtr PM() { try { return SetThreadDpiAwarenessContext(new IntPtr(-4)); } catch { return IntPtr.Zero; } }
		static void Back(IntPtr o) { if (o != IntPtr.Zero) { try { SetThreadDpiAwarenessContext(o); } catch { } } }

		public static POINT Pos() { var o = PM(); POINT p; GetCursorPos(out p); Back(o); return p; }

		// 仮想スクリーン: 左, 上, 幅, 高さ
		public static int[] Screen()
		{
			var o = PM();
			var s = new int[] { GetSystemMetrics(76), GetSystemMetrics(77), Math.Max(2, GetSystemMetrics(78)), Math.Max(2, GetSystemMetrics(79)) };
			Back(o);
			return s;
		}

		public static uint LastInputTime() { var i = new LII(); i.size = 8; GetLastInputInfo(ref i); return i.time; }

		public static void Mouse(int dx, int dy, uint flags, int data)
		{
			var a = new INPUT[1];
			a[0].type = 0; a[0].mi.dx = dx; a[0].mi.dy = dy; a[0].mi.flags = flags; a[0].mi.data = unchecked((uint)data);
			LastInject = Environment.TickCount;
			SendInput(1, a, Marshal.SizeOf(typeof(INPUT)));
		}
	}

	// ---- 低レベルフック（手動操作の検知と記録） ----
	public static class H
	{
		static readonly N.HookProc mp = MouseCb, kp = KeyCb;
		static IntPtr hm, hk;
		static readonly object lk = new object();
		static readonly List<int[]> buf = new List<int[]>();
		static uint lastT;
		static bool first;
		static uint stopVk;   // 記録の停止に使ったキー。離すまでどこにも届けない

		public static int Seq;                       // 手動操作のたびに増える
		public static volatile int LastManual = Environment.TickCount;
		public static volatile bool Rec, RecStopKey;

		public static bool On { get { return hm != IntPtr.Zero && hk != IntPtr.Zero; } }

		public static bool Install()
		{
			Remove();
			IntPtr mod = N.GetModuleHandle(null);
			hm = N.SetWindowsHookEx(14, mp, mod, 0);
			hk = N.SetWindowsHookEx(13, kp, mod, 0);
			if (!On) Remove();
			return On;
		}

		public static void Remove()
		{
			if (hm != IntPtr.Zero) { N.UnhookWindowsHookEx(hm); hm = IntPtr.Zero; }
			if (hk != IntPtr.Zero) { N.UnhookWindowsHookEx(hk); hk = IntPtr.Zero; }
		}

		static void Manual() { LastManual = Environment.TickCount; Interlocked.Increment(ref Seq); }

		public static void RecStart() { lock (lk) { buf.Clear(); first = true; } RecStopKey = false; Rec = true; }
		public static List<int[]> RecStop() { Rec = false; lock (lk) { return new List<int[]>(buf); } }
		public static int RecCount { get { lock (lk) { return buf.Count; } } }

		static IntPtr MouseCb(int code, IntPtr w, IntPtr l)
		{
			if (code >= 0)
			{
				var s = (N.MSLL)Marshal.PtrToStructure(l, typeof(N.MSLL));
				if ((s.flags & 1) == 0)   // LLMHF_INJECTED が無い = 実際のマウス
				{
					Manual();
					if (Rec)
					{
						int t = -1, d = 0;
						switch (w.ToInt32())
						{
							case 0x200: t = 0; break;   // 移動
							case 0x201: t = 1; break;   // 左 押す
							case 0x202: t = 2; break;   // 左 離す
							case 0x204: t = 3; break;   // 右 押す
							case 0x205: t = 4; break;   // 右 離す
							case 0x207: t = 5; break;   // 中 押す
							case 0x208: t = 6; break;   // 中 離す
							case 0x20A: t = 7; d = (short)(s.data >> 16); break;  // ホイール
							case 0x20E: t = 8; d = (short)(s.data >> 16); break;  // 横ホイール
						}
						if (t >= 0)
						{
							lock (lk)
							{
								int dt = first ? 0 : unchecked((int)(s.time - lastT));
								first = false; lastT = s.time;
								if (buf.Count < 1000000) buf.Add(new int[] { Math.Max(0, dt), s.pt.X, s.pt.Y, t, d });
							}
						}
					}
				}
			}
			return N.CallNextHookEx(hm, code, w, l);
		}

		static IntPtr KeyCb(int code, IntPtr w, IntPtr l)
		{
			if (code >= 0)
			{
				var s = (N.KBLL)Marshal.PtrToStructure(l, typeof(N.KBLL));
				if ((s.flags & 0x10) == 0)   // LLKHF_INJECTED が無い = 実際のキーボード
				{
					Manual();
					int m = w.ToInt32();
					if (Rec && (m == 0x100 || m == 0x104))
					{
						// 停止キーは握りつぶす（フォーカスのあるボタンや他のアプリに届かないように）
						RecStopKey = true; Rec = false; stopVk = s.vk;
						return new IntPtr(1);
					}
					if (stopVk != 0 && s.vk == stopVk)
					{
						if (m == 0x101 || m == 0x105) stopVk = 0;
						return new IntPtr(1);
					}
				}
			}
			return N.CallNextHookEx(hk, code, w, l);
		}
	}

	// ---- 記録データ（座標は仮想スクリーンに対する相対値 0〜65535） ----
	public static class R
	{
		public static int[][] Ev = new int[0][];   // 経過ms, x, y, 種別, ホイール量

		public static int Count { get { return Ev.Length; } }
		public static long DurationMs { get { long s = 0; foreach (var e in Ev) s += e[0]; return s; } }
		public static void Clear() { Ev = new int[0][]; }
		public static double X(int v, int[] sc) { return sc[0] + v / 65535.0 * (sc[2] - 1); }
		public static double Y(int v, int[] sc) { return sc[1] + v / 65535.0 * (sc[3] - 1); }
		static int Cl(double v) { return v < 0 ? 0 : (v > 65535 ? 65535 : (int)Math.Round(v)); }

		// trimClick: GUIの停止ボタンで止めたとき、そのクリックと直前の移動を取り除く
		public static void FromRaw(List<int[]> raw, bool trimClick, int trimMs)
		{
			int end = raw.Count;
			if (trimClick)
			{
				int i = raw.Count - 1;
				while (i >= 0 && raw[i][3] != 1) i--;
				if (i >= 0)
				{
					end = i; int t = 0;
					while (end > 0 && raw[end - 1][3] == 0 && t < trimMs) { t += raw[end][0]; end--; }
				}
			}
			var sc = N.Screen();
			var list = new int[end][];
			for (int k = 0; k < end; k++)
			{
				var r = raw[k];
				list[k] = new int[] { k == 0 ? 0 : r[0],
					Cl((r[1] - sc[0]) * 65535.0 / (sc[2] - 1)), Cl((r[2] - sc[1]) * 65535.0 / (sc[3] - 1)), r[3], r[4] };
			}
			Ev = list;
		}

		public static string Encode()
		{
			using (var ms = new MemoryStream())
			{
				using (var gz = new GZipStream(ms, CompressionMode.Compress, true))
				using (var bw = new BinaryWriter(gz))
				{
					bw.Write(1); bw.Write(Ev.Length);
					foreach (var e in Ev) { bw.Write(e[0]); bw.Write((ushort)e[1]); bw.Write((ushort)e[2]); bw.Write((byte)e[3]); bw.Write((short)e[4]); }
				}
				return Convert.ToBase64String(ms.ToArray());
			}
		}

		public static bool Decode(string b64)
		{
			try
			{
				using (var ms = new MemoryStream(Convert.FromBase64String(b64)))
				using (var gz = new GZipStream(ms, CompressionMode.Decompress))
				using (var br = new BinaryReader(gz))
				{
					if (br.ReadInt32() != 1) throw new InvalidDataException();
					int n = br.ReadInt32();
					var list = new int[n][];
					for (int i = 0; i < n; i++) list[i] = new int[] { br.ReadInt32(), br.ReadUInt16(), br.ReadUInt16(), br.ReadByte(), br.ReadInt16() };
					Ev = list;
				}
				return true;
			}
			catch { Clear(); return false; }
		}
	}

	class ManualStop : Exception { }
	class QuitNow : Exception { }

	// ---- 自動操作エンジン（別スレッドで動作） ----
	public static class E
	{
		public static volatile int State;          // 0:停止 1:実行中 2:手動操作で停止中 3:開始直後の猶予中
		public static volatile int Mode;           // 1:規定操作 2:記録操作（再生）
		public static volatile int Pattern;        // 0:往復 1:円 2:ランダム
		public static volatile int Dist = 1, IntervalMs = 30000, ResumeMs = 60000, Loop = 1, MaxPx = 3, Recenter = 50;
		public static volatile bool StopOnInput = true, HookOk, Finished;
		public static double Jitter = 0.2, Gain = 0.4;
		public static volatile int NextAt, PausedAt, LoopNow, Moves, GraceMs = 5000, GraceUntil;

		static Thread th;
		static volatile bool quit;
		static readonly Random rnd = new Random();
		static readonly double[] accel = { 1, 1, 1, 1 };   // 移動量ごとの加速率（学習値）
		static readonly bool[] held = new bool[3];
		static readonly uint[] bf = { 0, 2, 4, 8, 0x10, 0x20, 0x40, 0x800, 0x1000 };
		static int seen, dir = 1, reqX, reqY, reqB = -1;
		static uint lastInput;
		static double fx, fy;
		static N.POINT reqFrom;

		public static void Start(int mode)
		{
			Stop();
			Mode = mode; quit = false; Finished = false; LoopNow = 0; Moves = 0;
			th = new Thread(Run); th.IsBackground = true; th.Priority = ThreadPriority.AboveNormal; th.Start();
		}

		public static void Stop()
		{
			quit = true;
			var t = th; th = null;
			if (t != null && t != Thread.CurrentThread) t.Join(3000);
			State = 0;
		}

		static void Run()
		{
			N.timeBeginPeriod(1);
			try
			{
				// 開始直後の猶予: この間の手動操作は検知せず、自動操作も始めない
				State = 3;
				GraceUntil = Environment.TickCount + GraceMs;
				while (Environment.TickCount - GraceUntil < 0)
				{
					if (quit) throw new QuitNow();
					Thread.Sleep(50);
				}
				Sync();
				while (!quit)
				{
					try
					{
						State = 1; fx = fy = 0; reqB = -1;
						if (Mode == 1) Jiggle();
						else { Play(); Finished = true; return; }
					}
					catch (ManualStop)
					{
						Release();
						if (Mode == 2 && LoopNow > 0) LoopNow--;   // 中断したループは数えない
						if (!Pause()) return;
					}
				}
			}
			catch (QuitNow) { }
			finally { Release(); N.timeEndPeriod(1); State = 0; }
		}

		static void Sync() { seen = Thread.VolatileRead(ref H.Seq); lastInput = N.LastInputTime(); }

		static bool Manual()
		{
			if (HookOk) { int s = Thread.VolatileRead(ref H.Seq); if (s == seen) return false; seen = s; return true; }
			// 簡易検知: 最後の入力時刻が自分の送信直後でなければ手動とみなす
			uint t = N.LastInputTime();
			if (t == lastInput) return false;
			lastInput = t;
			if (unchecked((int)(t - (uint)N.LastInject)) <= 60) return false;
			H.LastManual = unchecked((int)t);
			return true;
		}

		static void Check()
		{
			if (quit) throw new QuitNow();
			if (StopOnInput) { if (Manual()) throw new ManualStop(); } else Sync();
		}

		static void Wait(int ms)
		{
			int end = Environment.TickCount + ms;
			while (true)
			{
				Check();
				int left = end - Environment.TickCount;
				if (left <= 0) return;
				Thread.Sleep(Math.Min(left, 15));
			}
		}

		static bool Pause()
		{
			State = 2; PausedAt = Environment.TickCount;
			while (true)
			{
				if (quit) return false;
				Manual();
				int now = Environment.TickCount;
				if (now - H.LastManual >= ResumeMs) { Sync(); return true; }
				Thread.Sleep(100);
			}
		}

		static int Jit(int v, double r) { return Math.Max(1, (int)Math.Round(v * (1 + (rnd.NextDouble() * 2 - 1) * r))); }
		static double Ease(double t) { return t * t * (3 - 2 * t); }
		static double Clamp(double v, double m) { return v > m ? m : (v < -m ? -m : v); }
		static double Sq(double v) { return v * v; }
		static int Travel(double dx, double dy) { return (int)Math.Max(150, Math.Min(900, 150 + Math.Sqrt(dx * dx + dy * dy) * 0.8)); }

		// ---- 規定操作 ----
		static void Jiggle()
		{
			while (true)
			{
				// 移動間隔 0 は待たずに連続して動かす
				int iv = IntervalMs > 0 ? Jit(IntervalMs, Jitter) : 0;
				NextAt = Environment.TickCount + iv;
				if (iv > 0) Wait(iv); else Check();
				var o = N.Pos();
				Gesture(o.X, o.Y);
				Moves++;
			}
		}

		static void Gesture(int ox, int oy)
		{
			int d = Math.Max(1, Dist);
			if (Pattern == 1)
			{
				// 円: 現在位置を通る直径 d の円を一周する
				double a0 = rnd.NextDouble() * Math.PI * 2, r = d / 2.0;
				double cx = ox - Math.Cos(a0) * r, cy = oy - Math.Sin(a0) * r;
				int s = rnd.Next(2) == 0 ? 1 : -1;
				int n = Math.Max(8, Jit(300 + d * 25, 0.3) / 8);
				double px = ox, py = oy;
				for (int i = 1; i <= n; i++)
				{
					double a = a0 + s * Ease((double)i / n) * Math.PI * 2;
					double x = cx + Math.Cos(a) * r, y = cy + Math.Sin(a) * r;
					Step(x, y, x - px, y - py); px = x; py = y;
					Wait(Jit(8, 0.25));
				}
			}
			else
			{
				double tx, ty;
				if (Pattern == 2)
				{
					double a = rnd.NextDouble() * Math.PI * 2, r = d * (0.5 + rnd.NextDouble() * 0.5);
					tx = ox + Math.Cos(a) * r; ty = oy + Math.Sin(a) * r;
				}
				else { dir = -dir; tx = ox + dir * d; ty = oy + (rnd.NextDouble() - 0.5) * d * 0.3; }
				int dur = Jit(80 + d * 12, 0.3);
				Stroke(ox, oy, tx, ty, dur);
				Wait(Jit(120, 0.5));
				Stroke(tx, ty, ox, oy, Jit(dur, 0.2));
			}
			Settle(ox, oy, 0);
		}

		// 曲線と加減速を付けて相対移動で動かす
		static void Stroke(double sx, double sy, double tx, double ty, int dur)
		{
			double dx = tx - sx, dy = ty - sy, len = Math.Sqrt(dx * dx + dy * dy);
			if (len < 0.5) return;
			double off = (rnd.NextDouble() * 2 - 1) * 0.15 * len;
			double mx = (sx + tx) / 2 - dy / len * off, my = (sy + ty) / 2 + dx / len * off;
			int n = Math.Max(1, dur / 8);
			double px = sx, py = sy;
			for (int i = 1; i <= n; i++)
			{
				double t = Ease((double)i / n), a = (1 - t) * (1 - t), b = 2 * (1 - t) * t, c = t * t;
				double x = a * sx + b * mx + c * tx, y = a * sy + b * my + c * ty;
				Step(x, y, x - px, y - py); px = x; py = y;
				Wait(Jit(8, 0.25));
			}
		}

		// 1ステップ: 理想の移動量に、ずれを戻す補正を足して送る
		static void Step(double tx, double ty, double bx, double by)
		{
			var p = N.Pos();
			Learn(p);
			double cx = 0, cy = 0;
			if (Math.Abs(bx) > 0.01 || Math.Abs(by) > 0.01)   // 止まっている区間では補正しない
			{
				cx = Clamp((tx - bx - p.X) * Gain, MaxPx);
				cy = Clamp((ty - by - p.Y) * Gain, MaxPx);
			}
			Send(bx + cx, by + cy, p, false);
		}

		static int Bucket(double len) { return len <= 1.5 ? 0 : (len <= 3.5 ? 1 : (len <= 7.5 ? 2 : 3)); }

		static void Send(double wx, double wy, N.POINT from, bool force)
		{
			int b = Bucket(Math.Sqrt(wx * wx + wy * wy));
			double rx = wx / accel[b] + fx, ry = wy / accel[b] + fy;
			int ix = (int)Math.Round(rx), iy = (int)Math.Round(ry);
			if (force && ix == 0 && iy == 0)
			{
				if (Math.Abs(wx) >= 0.5) ix = Math.Sign(wx);
				if (Math.Abs(wy) >= 0.5) iy = Math.Sign(wy);
			}
			fx = rx - ix; fy = ry - iy;
			if (ix == 0 && iy == 0) return;
			N.Mouse(ix, iy, 1, 0);
			reqX = ix; reqY = iy; reqB = b; reqFrom = from;
		}

		// 送った量と実際に動いた量の比から加速率を学習する
		static void Learn(N.POINT now)
		{
			if (reqB < 0) return;
			double req = Math.Sqrt(reqX * reqX + reqY * reqY);
			double act = Math.Sqrt(Sq(now.X - reqFrom.X) + Sq(now.Y - reqFrom.Y));
			if (req >= 1)
			{
				double r = act / req;
				if (r > 0.2 && r < 5) accel[reqB] = Math.Max(0.25, Math.Min(4, accel[reqB] * 0.8 + r * 0.2));
			}
			reqB = -1;
		}

		// 目標位置に合わせきる（大きくずれていれば移動し直す）
		static void Settle(double tx, double ty, int tol)
		{
			for (int i = 0; i < 8; i++)
			{
				var p = N.Pos();
				Learn(p);
				double ex = tx - p.X, ey = ty - p.Y;
				if (Math.Abs(ex) <= tol + 0.5 && Math.Abs(ey) <= tol + 0.5) return;
				if (Math.Max(Math.Abs(ex), Math.Abs(ey)) > Recenter) { Stroke(p.X, p.Y, tx, ty, Travel(ex, ey)); continue; }
				fx = fy = 0;
				Send(Clamp(ex, MaxPx), Clamp(ey, MaxPx), p, true);
				Wait(Jit(10, 0.3));
			}
		}

		// ---- 記録操作（再生） ----
		static void Play()
		{
			var ev = R.Ev;
			if (ev.Length == 0) return;
			var sc = N.Screen();
			int loops = Loop;
			while (loops == 0 || LoopNow < loops)
			{
				LoopNow++;
				double x0 = R.X(ev[0][1], sc), y0 = R.Y(ev[0][2], sc);
				var p = N.Pos();
				Stroke(p.X, p.Y, x0, y0, Travel(x0 - p.X, y0 - p.Y));
				Settle(x0, y0, 0);
				fx = fy = 0;
				var sw = Stopwatch.StartNew();
				long due = 0;
				double ix = x0, iy = y0;
				for (int i = 0; i < ev.Length; i++)
				{
					var e = ev[i];
					due += e[0];
					int w = (int)(due - sw.ElapsedMilliseconds);
					if (w > 0) Wait(w); else Check();
					double x = R.X(e[1], sc), y = R.Y(e[2], sc);
					if (e[3] == 0)
					{
						var q = N.Pos();
						if (Math.Max(Math.Abs(ix - q.X), Math.Abs(iy - q.Y)) > Recenter)
						{
							Stroke(q.X, q.Y, x, y, Travel(x - q.X, y - q.Y));
							sw.Reset(); sw.Start(); due = 0;
						}
						else Step(x, y, x - ix, y - iy);
					}
					else
					{
						if (e[3] <= 6) Settle(x, y, 1);
						Button(e[3], e[4]);
					}
					ix = x; iy = y;
				}
				Release();
				if (loops == 0 || LoopNow < loops) Wait(Jit(400, 0.3));
			}
		}

		static void Button(int t, int data)
		{
			if (t < 1 || t > 8) return;
			if (t <= 6) held[(t - 1) / 2] = (t % 2) == 1;
			N.Mouse(0, 0, bf[t], t >= 7 ? data : 0);
		}

		static void Release()
		{
			for (int i = 0; i < 3; i++) if (held[i]) { held[i] = false; N.Mouse(0, 0, bf[i * 2 + 2], 0); }
		}
	}
}
'@
# C# 部分はコンパイル済みの DLL をキャッシュし、2回目以降はそれを読み込む（起動を速くするため）
if (-not ('JigV1.E' -as [type])) {
	$sha = [Security.Cryptography.SHA256]::Create()
	$hash = -join ($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($EngineSource + $PSVersionTable.PSVersion))[0..7] | ForEach-Object { $_.ToString('x2') })
	$CacheDir = Join-Path $env:LOCALAPPDATA 'MouseJiggler\cache'
	$CacheDll = Join-Path $CacheDir "JigV1-$hash.dll"
	try {
		if (-not (Test-Path -LiteralPath $CacheDll)) {
			[void](New-Item -ItemType Directory -Path $CacheDir -Force)
			Get-ChildItem -LiteralPath $CacheDir -Filter 'JigV1-*.dll' -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue
			Add-Type -TypeDefinition $EngineSource -Language CSharp -OutputAssembly $CacheDll -OutputType Library
		}
		if (-not ('JigV1.E' -as [type])) { Add-Type -LiteralPath $CacheDll }
	}
	catch { }
	# キャッシュを使えない環境（書き込み不可・DLLの読み込み制限など）ではメモリ上でコンパイルする
	if (-not ('JigV1.E' -as [type])) { Add-Type -TypeDefinition $EngineSource -Language CSharp }
}

# GUI で起動するときは、ここでコンソール画面を隠す（このプロセス専用の画面のときだけ）
if (-not ($NoGui -or $ShowConfig -or $Reset -or $ClearRecord -or $All -or $Startup)) { [JigV1.N]::HideOwnConsole() }

[JigV1.N]::DpiAware()
Add-Type -AssemblyName System.Windows.Forms, System.Drawing

$GroupKeys = @{
	Jiggle = @('Pattern', 'Distance', 'IntervalSec')
	Play   = @('Loop')
	Common = @('ResumeAfterSec', 'Notify')
}
$GuiKeys = @($GroupKeys.Jiggle + $GroupKeys.Play + $GroupKeys.Common)
$SettingKeys = @($Defaults.Keys | Where-Object { $_ -ne 'LastMode' })

# ===== 設定の組み立て（初期値 ← 保存値 ← パラメータ） =====
foreach ($k in @($Saved.Keys)) { if (-not $Defaults.Contains($k)) { $Saved.Remove($k) } }   # 廃止した設定の保存値は捨てる
$Cfg = [ordered]@{}
foreach ($k in $Defaults.Keys) { $Cfg[$k] = if ($Saved.ContainsKey($k)) { $Saved[$k] } else { $Defaults[$k] } }
foreach ($k in 'Pattern', 'Distance', 'IntervalSec', 'ResumeAfterSec', 'Loop', 'CorrectionGain', 'CorrectionMaxPx', 'RecenterThresholdPx') {
	if ($PSBoundParameters.ContainsKey($k)) { $Cfg[$k] = $PSBoundParameters[$k] }
}
if ($PSBoundParameters.ContainsKey('NoNotify')) { $Cfg.Notify = -not $NoNotify.IsPresent }

if ($SavedRecord) { [void][JigV1.R]::Decode(($SavedRecord -replace '\s', '')) }

$script:U = @{}
$script:Form = $null
$script:Phase = ''          # '' / count（記録開始待ち） / rec（記録中）
$script:RecDirty = $false
$script:RecDate = $SavedRecordDate
$script:LastMode = $Cfg.LastMode
$script:PowerOn = $false
$script:HookAt = 0
$script:Note = ''
$script:NoteUntil = 0
$script:AutoExit = $false
$script:Loading = $false
$script:Tray = $null
$script:Exiting = $false
$script:Started = $false
$script:PlayNotified = $true
$script:RecByLimit = $false

# ===== 共通関数 =====
function Format-Ms([double]$Ms) {
	$s = [int][Math]::Floor([Math]::Max(0, $Ms) / 1000)
	'{0:00}:{1:00}' -f [int][Math]::Floor($s / 60), ($s % 60)
}

function ConvertTo-Literal($v) {
	if ($v -is [bool]) { if ($v) { return '$true' } else { return '$false' } }
	if ($v -is [string]) { return "'" + $v.Replace("'", "''") + "'" }
	([double]$v).ToString([Globalization.CultureInfo]::InvariantCulture)
}

# 保存領域（#<STORE> 〜 #</STORE>）を書き換える
function Save-Store([hashtable]$Set, [string]$Rec, [string]$RecDate) {
	if (-not $SelfPath) { throw 'スクリプトのパスが取得できないため保存できません。ファイルとして実行してください。' }
	$t = [IO.File]::ReadAllText($SelfPath)
	$a = [regex]::Match($t, '(?m)^#<STORE>\r?$')
	$b = [regex]::Match($t, '(?m)^#</STORE>\r?$')
	if (-not $a.Success -or -not $b.Success -or $b.Index -lt $a.Index) { throw '保存領域が見つかりません。' }
	$nl = "`r`n"
	$sb = New-Object Text.StringBuilder
	[void]$sb.Append('$Saved = @{').Append($nl)
	foreach ($k in ($Set.Keys | Sort-Object)) { [void]$sb.Append("    '$k' = ").Append((ConvertTo-Literal $Set[$k])).Append($nl) }
	[void]$sb.Append('}').Append($nl)
	[void]$sb.Append('$SavedRecordDate = ').Append((ConvertTo-Literal $RecDate)).Append($nl)
	if ($Rec) {
		[void]$sb.Append('$SavedRecord = @' + "'").Append($nl)
		for ($i = 0; $i -lt $Rec.Length; $i += 100) { [void]$sb.Append($Rec.Substring($i, [Math]::Min(100, $Rec.Length - $i))).Append($nl) }
		[void]$sb.Append("'" + '@').Append($nl)
	}
	else { [void]$sb.Append("`$SavedRecord = ''").Append($nl) }
	$start = $t.IndexOf("`n", $a.Index) + 1
	$new = $t.Substring(0, $start) + $sb.ToString() + $t.Substring($b.Index)
	$tmp = $SelfPath + '.tmp'
	[IO.File]::WriteAllText($tmp, $new, (New-Object Text.UTF8Encoding $true))
	try { [IO.File]::Replace($tmp, $SelfPath, [System.Management.Automation.Language.NullString]::Value) }
	catch { [IO.File]::Copy($tmp, $SelfPath, $true); Remove-Item -LiteralPath $tmp -ErrorAction SilentlyContinue }
	$script:Saved = $Set.Clone()
	$script:SavedRecord = $Rec
	$script:SavedRecordDate = $RecDate
}

# 指定キーを現在値で更新した保存用の設定（初期値と同じものは保存しない）
function Get-SaveSet([string[]]$Keys) {
	$s = $Saved.Clone()
	foreach ($k in $Keys) { if ($Cfg[$k] -eq $Defaults[$k]) { $s.Remove($k) } else { $s[$k] = $Cfg[$k] } }
	$s
}

function Get-RecText { if ([JigV1.R]::Count -gt 0) { [JigV1.R]::Encode() } else { '' } }

function Save-LastMode([string]$M) {
	$cur = if ($Saved.ContainsKey('LastMode')) { $Saved.LastMode } else { $Defaults.LastMode }
	if ($M -eq $cur) { return }
	$s = $Saved.Clone()
	if ($M -eq $Defaults.LastMode) { $s.Remove('LastMode') } else { $s.LastMode = $M }
	try { Save-Store $s $SavedRecord $SavedRecordDate } catch { Write-Warning $_.Exception.Message }
}

function Confirm-Action([string]$Msg) {
	if ($Force) { return $true }
	if ($script:Form) { return ([Windows.Forms.MessageBox]::Show($script:Form, $Msg, 'Mouse Jiggler', 'YesNo', 'Question') -eq 'Yes') }
	(Read-Host "$Msg [y/N]") -match '^(y|yes)$'
}

function Set-Engine {
	[JigV1.E]::Pattern = @{ Toggle = 0; Circle = 1; Random = 2 }[$Cfg.Pattern]
	[JigV1.E]::Dist = $Cfg.Distance
	[JigV1.E]::IntervalMs = $Cfg.IntervalSec * 1000
	[JigV1.E]::Jitter = $IntervalJitter
	[JigV1.E]::ResumeMs = $Cfg.ResumeAfterSec * 1000
	[JigV1.E]::Loop = $Cfg.Loop
	[JigV1.E]::Gain = $Cfg.CorrectionGain
	[JigV1.E]::MaxPx = $Cfg.CorrectionMaxPx
	[JigV1.E]::Recenter = $Cfg.RecenterThresholdPx
	[JigV1.E]::GraceMs = $StartGraceSec * 1000
}

function Start-Hook {
	$ok = [JigV1.H]::Install()
	[JigV1.E]::HookOk = $ok
	$script:HookAt = [Environment]::TickCount
	$ok
}

# フックは Windows に外されることがあるため定期的に張り直す
function Update-Hook {
	if ([JigV1.E]::HookOk -and -not [JigV1.H]::Rec -and ([Environment]::TickCount - $script:HookAt) -ge $RehookMin * 60000) { [void](Start-Hook) }
}

function Update-Power {
	$on = [JigV1.E]::State -ne 0
	if ($on -ne $script:PowerOn) { [JigV1.N]::Awake($on); $script:PowerOn = $on }
}

function Stop-All {
	[JigV1.E]::Stop()
	if ($script:Phase -eq 'rec') { Stop-Rec $false }
	$script:Phase = ''
	[JigV1.H]::Remove()
	[JigV1.N]::Awake($false); $script:PowerOn = $false
	try { [Console]::TreatControlCAsInput = $false } catch { }
}

# ===== Windows 起動時の常駐（現在のユーザーの Run。Setup-Jiggler.cmd と同じ登録内容） =====
function Get-Startup { try { (Get-ItemProperty -LiteralPath $RunKey -Name $RunName -ErrorAction Stop).$RunName } catch { $null } }

function Get-StartupCommand {
	$exe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
	'"{0}" -NoProfile -STA -WindowStyle Hidden -ExecutionPolicy RemoteSigned -File "{1}"' -f $exe, $SelfPath
}

function Set-Startup([bool]$On) {
	if ($On) {
		if (-not $SelfPath) { throw 'スクリプトのパスが取得できないため登録できません。' }
		try { Unblock-File -LiteralPath $SelfPath } catch { }   # ダウンロードの印があると RemoteSigned で起動できないため
		Set-ItemProperty -LiteralPath $RunKey -Name $RunName -Value (Get-StartupCommand)
	}
	else { Remove-ItemProperty -LiteralPath $RunKey -Name $RunName -ErrorAction SilentlyContinue }
}

# GUI のチェック状態に合わせて登録・削除する（設定を保存したときに呼ぶ）
function Update-Startup {
	$reg = Get-Startup
	if ($U.Startup.Checked) {
		if ($reg -eq (Get-StartupCommand)) { return }
		if ($reg -and -not (Confirm-Action ("別の場所の ps1 が自動起動に登録されています。このファイルで登録し直しますか？`n`n" + $reg))) { $U.Startup.Checked = $false; return }
		Set-Startup $true
	}
	elseif ($reg) { Set-Startup $false }
}

function Show-Notify([string]$Title, [string]$Text, [string]$Icon = 'Info') {
	if ($script:Tray -and $Cfg.Notify) { $script:Tray.ShowBalloonTip(5000, $Title, $Text, $Icon) }
}

# ===== 記録 =====
function Start-Rec {
	if ($script:Phase) { return }
	[JigV1.E]::Stop()
	$script:Phase = 'count'
	$script:PhaseEnd = [Environment]::TickCount + $CountdownSec * 1000
	Set-RecButton $false
}

# 記録中は記録開始ボタンを押せなくする（キー入力でボタンが押されて記録が始まり直すのを防ぐ）
function Set-RecButton([bool]$On) {
	if ($U.RecBtn) { $U.RecBtn.Enabled = $On; $U.RecBtn.Text = $(if ($On) { '● 記録開始' } else { '記録中…' }) }
}

# タイマーから呼ぶ。記録が終わったら $true
function Step-Rec {
	$now = [Environment]::TickCount
	if ($script:Phase -eq 'count' -and ($now - $script:PhaseEnd) -ge 0) {
		[JigV1.H]::RecStart(); $script:Phase = 'rec'; $script:PhaseStart = $now
	}
	elseif ($script:Phase -eq 'rec' -and ([JigV1.H]::RecStopKey -or ($now - $script:PhaseStart) -ge $MaxRecordSec * 1000)) {
		$script:RecByLimit = -not [JigV1.H]::RecStopKey
		Stop-Rec $false
		return $true
	}
	$false
}

function Stop-Rec([bool]$ByButton) {
	if ($script:Phase -eq 'rec') {
		[JigV1.R]::FromRaw([JigV1.H]::RecStop(), $ByButton, $StopTrimMs)
		$script:RecDirty = $true
		$script:RecDate = (Get-Date).ToString('yyyy-MM-dd HH:mm')
	}
	$script:Phase = ''
	Set-RecButton $true
}

function Get-Status {
	$now = [Environment]::TickCount
	if ($script:Phase -eq 'count') { return ('記録開始まで {0} 秒' -f [Math]::Max(1, [Math]::Ceiling(($script:PhaseEnd - $now) / 1000))) }
	if ($script:Phase -eq 'rec') { return ('記録中 {0}（任意のキーで停止）・{1:N0} イベント' -f (Format-Ms ($now - $script:PhaseStart)), [JigV1.H]::RecCount) }
	$st = [JigV1.E]::State
	$grace = $st -eq 3   # 開始直後の猶予中は実行中として表示する
	if ($grace) { $st = 1 }
	$s = switch ($st) {
		1 {
			if ([JigV1.E]::Mode -eq 1) {
				$pat = @{ Toggle = '往復'; Circle = '円'; Random = 'ランダム' }[$Cfg.Pattern]
				$t = '実行中（{0} / {1}px）' -f $pat, $Cfg.Distance
				if (-not $grace -and $Cfg.IntervalSec -gt 0) { $t += '・次回移動まで {0}' -f (Format-Ms ([JigV1.E]::NextAt - $now)) }
				$t
			}
			elseif ($grace) { '再生中' }
			else {
				$l = if ($Cfg.Loop -eq 0) { '∞' } else { $Cfg.Loop }
				'再生中（ループ {0}/{1}）' -f [JigV1.E]::LoopNow, $l
			}
		}
		2 {
			$t = '手動操作で停止中・再開まで {0}' -f (Format-Ms ($Cfg.ResumeAfterSec * 1000 - ($now - [JigV1.H]::LastManual)))
			$t
		}
		default { '停止中' }
	}
	if (-not [JigV1.E]::HookOk) { $s += '（簡易検知）' }
	$s
}

# ===== GUI なし =====
function Invoke-Cli([string]$M) {
	if ($M -eq 'Play' -and [JigV1.R]::Count -eq 0) { throw '再生する記録がありません。先に -Mode Record -SaveSettings で記録してください。' }
	Set-Engine
	$script:CliMode = $M
	$script:Quit = $false
	$script:LastLine = 0
	try { [Console]::TreatControlCAsInput = $true } catch { }
	$script:Ctx = New-Object Windows.Forms.ApplicationContext
	$script:Timer = New-Object Windows.Forms.Timer
	$script:Timer.Interval = 200
	$script:Timer.add_Tick({
		try {
			while ([Console]::KeyAvailable) {
				$k = [Console]::ReadKey($true)
				if ($k.KeyChar -eq [char]3 -or $k.KeyChar -eq [char]4 -or (($k.Modifiers -band [ConsoleModifiers]::Control) -and ($k.Key -eq 'C' -or $k.Key -eq 'D'))) { $script:Quit = $true }
			}
		}
		catch { }
		if ($script:CliMode -eq 'Record') {
			if (Step-Rec) { $script:Quit = $true }
		}
		elseif ([JigV1.E]::Finished -and [JigV1.E]::State -eq 0) { Write-Host ''; Write-Host '再生が終わりました。'; $script:Quit = $true }
		Update-Power
		Update-Hook
		if (([Environment]::TickCount - $script:LastLine) -ge 1000) {
			$script:LastLine = [Environment]::TickCount
			try { [Console]::Write("`r" + (Get-Status).PadRight(60)) } catch { }
		}
		if ($script:Quit) { $script:Timer.Stop(); $script:Ctx.ExitThread() }
	})
	if (-not (Start-Hook)) {
		if ($M -eq 'Record') { throw '記録には低レベルフックが必要ですが、設定できませんでした。' }
		Write-Warning '低レベルフックを設定できませんでした。簡易検知で動作します。'
	}
	if ($M -eq 'Record') { Write-Host ('{0} 秒後に記録を開始します。任意のキー入力で停止します（最大 {1} 分）。' -f $CountdownSec, ($MaxRecordSec / 60)); Start-Rec }
	else { [JigV1.E]::Start($(if ($M -eq 'Play') { 2 } else { 1 })); Write-Host '開始しました。Ctrl+C または Ctrl+D で終了します。' }
	$script:Timer.Start()
	try { [Windows.Forms.Application]::Run($script:Ctx) }
	finally { $script:Timer.Stop(); Stop-All }
	Write-Host ''
	if ($M -eq 'Record') {
		if ($script:RecDirty -and [JigV1.R]::Count -gt 0) {
			Write-Host ('記録しました: {0:N0} イベント / {1}' -f [JigV1.R]::Count, (Format-Ms ([JigV1.R]::DurationMs)))
			if ($SaveSettings) {
				Save-Store (Get-SaveSet $SettingKeys) (Get-RecText) $script:RecDate
				Write-Host '設定と記録を保存しました。'
			}
			else { Write-Host '記録は保存していません。保存するには -SaveSettings を付けて記録してください。' }
		}
		else { Write-Host '記録はありません。' }
	}
	else { Save-LastMode $M }
}

# ===== GUI =====
function Add-Ctl($Parent, [string]$Type, [int]$X, [int]$Y, [string]$Text, [int]$W = 0, [int]$H = 0) {
	$c = New-Object "System.Windows.Forms.$Type"
	$c.Location = New-Object Drawing.Point($X, $Y)
	if ($W) { $c.Size = New-Object Drawing.Size($W, $H) } elseif ($Type -ne 'NumericUpDown') { $c.AutoSize = $true }
	if ($Text) { $c.Text = $Text }
	$Parent.Controls.Add($c)
	$c
}

function Add-Num($Parent, [int]$X, [int]$Y, [int]$Min, [int]$Max, [int]$W = 64) {
	$n = Add-Ctl $Parent 'NumericUpDown' $X $Y '' $W 23
	$n.Minimum = $Min; $n.Maximum = $Max; $n.TextAlign = 'Right'
	$n.add_ValueChanged({ Read-Gui })
	$n
}

function Add-Buttons($Page, [string]$Group) {
	$y = 262
	$b = Add-Ctl $Page 'Button' 10 $y '設定を保存' 100 28; $b.Tag = $Group; $b.add_Click({ if (Test-RealInput) { Save-Group $this.Tag } })
	$b = Add-Ctl $Page 'Button' 116 $y '設定を初期化' 100 28; $b.Tag = $Group; $b.add_Click({ if (Test-RealInput) { Reset-Group $this.Tag } })
	if ($Group -ne 'Common') {
		$b = Add-Ctl $Page 'Button' 268 $y '停止' 90 28; $b.add_Click({ if (Test-RealInput) { Stop-Run } })
		$b = Add-Ctl $Page 'Button' 364 $y $(if ($Group -eq 'Play') { '再生' } else { '開始' }) 90 28
		$b.Tag = $Group; $b.add_Click({ if (Test-RealInput) { Start-Run $this.Tag } })
	}
	else { $b = Add-Ctl $Page 'Button' 334 $y 'CLIの説明' 120 28; $b.add_Click({ Show-CliHelp }) }
}

function Write-Gui {
	$script:Loading = $true
	try {
		$U[$Cfg.Pattern].Checked = $true
		foreach ($k in 'Distance', 'IntervalSec', 'Loop', 'ResumeAfterSec') { $U[$k].Value = $Cfg[$k] }
		$U.Startup.Checked = [bool](Get-Startup)
		$U.Notify.Checked = $Cfg.Notify
	}
	finally { $script:Loading = $false }
	Update-RecInfo
}

function Read-Gui {
	if ($script:Loading -or -not $U.Count) { return }
	foreach ($k in 'Toggle', 'Circle', 'Random') { if ($U[$k].Checked) { $Cfg.Pattern = $k } }
	foreach ($k in 'Distance', 'IntervalSec', 'Loop', 'ResumeAfterSec') { $Cfg[$k] = [int]$U[$k].Value }
	$Cfg.Notify = $U.Notify.Checked
	Set-Engine
}

function Update-RecInfo {
	$n = [JigV1.R]::Count
	$U['I0'].Text = if ($n -eq 0) { 'なし' } elseif ($script:RecDirty) { '未保存' } else { '保存済み' }
	$U['I1'].Text = if ($n) { Format-Ms ([JigV1.R]::DurationMs) } else { '-' }
	$U['I2'].Text = if ($n) { '{0:N0}' -f $n } else { '-' }
	$U['I3'].Text = if ($n -and $script:RecDate) { ([datetime]$script:RecDate).ToString('MM/dd HH:mm') } else { '-' }
}

# 自分の画面への操作が、実際のマウス・キーボードによるものか
# （再生で送ったクリックがこのウインドウのボタンに当たっても反応しないようにする）
function Test-RealInput {
	if (-not [JigV1.E]::HookOk) { return $true }
	([Environment]::TickCount - [JigV1.H]::LastManual) -lt 1000
}

function Set-Note([string]$Msg) { $script:Note = $Msg; $script:NoteUntil = [Environment]::TickCount + 4000 }

function Show-Error($Err) {
	if ($script:Form -and $script:Form.Visible) { [void][Windows.Forms.MessageBox]::Show($script:Form, $Err.Exception.Message, 'Mouse Jiggler', 'OK', 'Warning') }
	elseif ($script:Tray) { $script:Tray.ShowBalloonTip(5000, 'Mouse Jiggler', $Err.Exception.Message, 'Warning') }
}

function Show-Main {
	$script:Form.Show()
	$script:Form.WindowState = 'Normal'
	$script:Form.Activate()
}

function Show-CliHelp {
	$t = try { (Get-Help -Name $SelfPath -Full | Out-String -Width 120).Trim() } catch { $_.Exception.Message }
	$w = New-Object Windows.Forms.Form
	$w.Text = 'CLIパラメータ'
	$w.Font = $script:Form.Font
	$w.StartPosition = 'CenterParent'
	$w.Size = New-Object Drawing.Size(820, 600)
	$w.MinimizeBox = $false
	$tb = New-Object Windows.Forms.TextBox
	$tb.Multiline = $true; $tb.ReadOnly = $true; $tb.WordWrap = $false; $tb.ScrollBars = 'Both'; $tb.Dock = 'Fill'
	$tb.Font = New-Object Drawing.Font('Consolas', 9.5)
	$tb.Text = $t -replace '\r?\n', "`r`n"
	$p = New-Object Windows.Forms.Panel; $p.Dock = 'Bottom'; $p.Height = 40
	$c = Add-Ctl $p 'Button' 8 6 'コピー' 90 28; $c.Tag = $tb; $c.add_Click({ [Windows.Forms.Clipboard]::SetText($this.Tag.Text) })
	$x = Add-Ctl $p 'Button' 104 6 '閉じる' 90 28; $x.add_Click({ $this.FindForm().Close() })
	$w.Controls.Add($tb); $w.Controls.Add($p)
	$w.CancelButton = $x
	[void]$w.ShowDialog($script:Form)
	$w.Dispose()
}

# 状態ごとの通知アイコン（ファイルを使わず描画する）
function New-TrayIcon([Drawing.Color]$Color) {
	$sz = [Windows.Forms.SystemInformation]::SmallIconSize
	$bmp = New-Object Drawing.Bitmap($sz.Width, $sz.Height)
	$g = [Drawing.Graphics]::FromImage($bmp)
	$g.SmoothingMode = 'AntiAlias'
	$m = [Math]::Max(1, [int]($sz.Width / 16))
	$g.FillEllipse((New-Object Drawing.SolidBrush($Color)), $m, $m, $sz.Width - 2 * $m - 1, $sz.Height - 2 * $m - 1)
	$k = $sz.Width / 16.0
	$pts = [Drawing.PointF[]]@(
		(New-Object Drawing.PointF((5 * $k), (3.5 * $k))), (New-Object Drawing.PointF((5 * $k), (12 * $k))),
		(New-Object Drawing.PointF((7.3 * $k), (9.8 * $k))), (New-Object Drawing.PointF((11 * $k), (9.8 * $k))))
	$g.FillPolygon([Drawing.Brushes]::White, $pts)
	$g.Dispose()
	[Drawing.Icon]::FromHandle($bmp.GetHicon())
}

function Update-Tray {
	$st = if ($script:Phase) { 3 } elseif ([JigV1.E]::State -eq 3) { 1 } else { [JigV1.E]::State }
	if ($st -ne $script:TrayState) { $script:Tray.Icon = $script:Icons[$st]; $script:TrayState = $st }
	$t = 'Mouse Jiggler - ' + (Get-Status)
	if ($t.Length -gt 63) { $t = $t.Substring(0, 62) + '…' }
	if ($script:Tray.Text -ne $t) { $script:Tray.Text = $t }
}

function Exit-App([bool]$Auto) {
	if (-not $Auto -and (Test-Dirty)) {
		$r = [Windows.Forms.MessageBox]::Show('保存していない設定または記録があります。保存しますか？', 'Mouse Jiggler', 'YesNoCancel', 'Question')
		if ($r -eq 'Cancel') { return }
		if ($r -eq 'Yes') {
			try {
				$rec = if ($script:RecDirty) { Get-RecText } else { $SavedRecord }
				$date = if ([JigV1.R]::Count) { $script:RecDate } else { '' }
				Save-Store (Get-SaveSet $GuiKeys) $rec $date
				Update-Startup
				$script:RecDirty = $false
			}
			catch { [void][Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Mouse Jiggler', 'OK', 'Warning'); return }
		}
	}
	$script:Exiting = $true
	$script:Timer.Stop()
	Stop-All
	Save-LastMode $script:LastMode
	$script:Form.Close()
	$script:Tray.Visible = $false
	$script:Ctx.ExitThread()
}

function Test-Dirty {
	if ($script:RecDirty) { return $true }
	if ($U.Startup -and $U.Startup.Checked -ne [bool](Get-Startup)) { return $true }
	foreach ($k in $GuiKeys) {
		$sv = if ($Saved.ContainsKey($k)) { $Saved[$k] } else { $Defaults[$k] }
		if ($Cfg[$k] -ne $sv) { return $true }
	}
	$false
}

function Start-Run([string]$Group) {
	Read-Gui
	if ($script:Phase) { return }
	$script:PlayNotified = $false
	if ($Group -eq 'Play') {
		if ([JigV1.R]::Count -eq 0) { [void][Windows.Forms.MessageBox]::Show($script:Form, '再生する記録がありません。', 'Mouse Jiggler'); return }
		[JigV1.E]::Start(2); $script:LastMode = 'Play'
	}
	else { [JigV1.E]::Start(1); $script:LastMode = 'Jiggle' }
}

function Stop-Run {
	if ($script:Phase) { Stop-Rec $true; Update-RecInfo } else { [JigV1.E]::Stop() }
}

function Start-RecGui {
	if ($script:Phase) { return }
	if (-not [JigV1.E]::HookOk) { [void][Windows.Forms.MessageBox]::Show($script:Form, '記録には低レベルフックが必要ですが、設定できませんでした。', 'Mouse Jiggler'); return }
	Start-Rec
}

function Save-Group([string]$Group) {
	Read-Gui
	try {
		$s = Get-SaveSet $GroupKeys[$Group]
		if ($Group -eq 'Play') {
			$rec = if ($script:RecDirty) { Get-RecText } else { $SavedRecord }
			$date = if ([JigV1.R]::Count) { $script:RecDate } else { '' }
			Save-Store $s $rec $date
			$script:RecDirty = $false
		}
		else { Save-Store $s $SavedRecord $SavedRecordDate }
		if ($Group -eq 'Common') { Update-Startup }
		Update-RecInfo
		Set-Note '保存しました。'
	}
	catch { Show-Error $_ }
}

function Reset-Group([string]$Group) {
	$msg = switch ($Group) {
		'Play'   { '記録操作の設定を初期値に戻し、記録を削除します。よろしいですか？' }
		'Common' { '共通設定を初期値に戻し、自動起動の登録を解除します。よろしいですか？' }
		default  { 'このタブの設定を初期値に戻します。よろしいですか？' }
	}
	if (-not (Confirm-Action $msg)) { return }
	foreach ($k in $GroupKeys[$Group]) { $Cfg[$k] = $Defaults[$k] }
	if ($Group -eq 'Play') {
		if ([JigV1.E]::Mode -eq 2) { [JigV1.E]::Stop() }
		[JigV1.R]::Clear(); $script:RecDirty = $true; $script:RecDate = ''
	}
	Write-Gui
	if ($Group -eq 'Common') { $U.Startup.Checked = $false }
	Save-Group $Group
}

function Reset-All {
	if (-not (Confirm-Action 'すべての設定と記録を初期化し、自動起動の登録も解除します。よろしいですか？')) { return }
	[JigV1.E]::Stop()
	if ($script:Phase) { Stop-Rec $false }
	foreach ($k in @($Defaults.Keys)) { $Cfg[$k] = $Defaults[$k] }
	[JigV1.R]::Clear(); $script:RecDirty = $false; $script:RecDate = ''; $script:LastMode = $Defaults.LastMode
	Write-Gui
	try { Save-Store @{} '' ''; Set-Startup $false; $U.Startup.Checked = $false; Set-Note '初期化しました。' } catch { Show-Error $_ }
}

function Invoke-Gui([string]$M) {
	if ([Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') { throw 'GUI は STA で実行してください（例: powershell.exe -STA -File .\Jiggler.ps1）。' }
	Set-Engine
	[Windows.Forms.Application]::EnableVisualStyles()
	$script:Loading = $true

	$f = New-Object Windows.Forms.Form
	$script:Form = $f
	$f.SuspendLayout()
	$f.AutoScaleDimensions = New-Object Drawing.SizeF(96, 96)
	$f.AutoScaleMode = 'Dpi'
	$f.Font = New-Object Drawing.Font('Yu Gothic UI', 9)
	$f.Text = 'Mouse Jiggler'
	$f.FormBorderStyle = 'FixedSingle'
	$f.MaximizeBox = $false
	$f.StartPosition = 'CenterScreen'
	$f.ClientSize = New-Object Drawing.Size(480, 370)
	$f.ShowInTaskbar = $true

	$tabs = New-Object Windows.Forms.TabControl
	$tabs.Dock = 'Fill'
	$bottom = New-Object Windows.Forms.Panel
	$bottom.Dock = 'Bottom'; $bottom.Height = 34
	$f.Controls.Add($tabs)
	$f.Controls.Add($bottom)
	$pages = foreach ($t in '規定操作', '記録操作', '共通設定') { $p = New-Object Windows.Forms.TabPage $t; $tabs.TabPages.Add($p); $p }

	# --- 規定操作 ---
	$g = Add-Ctl $pages[0] 'GroupBox' 10 8 '移動設定' 446 122
	[void](Add-Ctl $g 'Label' 14 28 '移動パターン')
	$U.Toggle = Add-Ctl $g 'RadioButton' 116 26 '往復'
	$U.Circle = Add-Ctl $g 'RadioButton' 186 26 '円'
	$U.Random = Add-Ctl $g 'RadioButton' 240 26 'ランダム'
	foreach ($k in 'Toggle', 'Circle', 'Random') { $U[$k].add_CheckedChanged({ Read-Gui }) }
	[void](Add-Ctl $g 'Label' 14 60 '移動幅')
	$U.Distance = Add-Num $g 116 57 1 100
	[void](Add-Ctl $g 'Label' 186 60 'px（1〜100）')
	[void](Add-Ctl $g 'Label' 14 92 '移動間隔')
	$U.IntervalSec = Add-Num $g 116 89 0 3600
	[void](Add-Ctl $g 'Label' 186 92 '秒（0〜3600）')
	Add-Buttons $pages[0] 'Jiggle'

	# --- 記録操作 ---
	$g = Add-Ctl $pages[1] 'GroupBox' 10 8 '移動設定' 446 60
	[void](Add-Ctl $g 'Label' 14 28 'ループ回数')
	$U.Loop = Add-Num $g 116 25 0 100000 72
	[void](Add-Ctl $g 'Label' 194 28 '（0 = 無限）')
	$g = Add-Ctl $pages[1] 'GroupBox' 10 76 '記録' 446 124
	$x = 14
	$i = 0
	foreach ($cap in '状態', '長さ', 'イベント数', '記録日時') {
		$l = Add-Ctl $g 'Label' $x 22 $cap; $l.ForeColor = [Drawing.Color]::DimGray
		$v = Add-Ctl $g 'Label' $x 40 '-'; $v.Font = New-Object Drawing.Font($f.Font, [Drawing.FontStyle]::Bold)
		$U["I$i"] = $v; $x += 106; $i++
	}
	$U.RecBtn = Add-Ctl $g 'Button' 14 78 '● 記録開始' 110 28; $U.RecBtn.add_Click({ if (Test-RealInput) { Start-RecGui } })
	[void](Add-Ctl $g 'Label' 132 84 ('{0}秒後に開始・任意のキー入力で停止' -f $CountdownSec))
	Add-Buttons $pages[1] 'Play'

	# --- 共通設定 ---
	$g = Add-Ctl $pages[2] 'GroupBox' 10 8 '手動操作の検知' 446 62
	[void](Add-Ctl $g 'Label' 14 29 '操作が止まってから')
	$U.ResumeAfterSec = Add-Num $g 142 26 1 3600
	[void](Add-Ctl $g 'Label' 212 29 '秒後に再開')
	$g = Add-Ctl $pages[2] 'GroupBox' 10 78 'オプション' 446 84
	$U.Startup = Add-Ctl $g 'CheckBox' 14 24 '起動時に自動で開始する'
	$U.Notify = Add-Ctl $g 'CheckBox' 14 50 '通知を表示する'
	$U.Notify.add_CheckedChanged({ Read-Gui })
	Add-Buttons $pages[2] 'Common'

	# --- ステータスバー ---
	$U.Status = Add-Ctl $bottom 'Label' 8 9 '停止中' 352 20
	$U.Status.AutoEllipsis = $true
	$b = Add-Ctl $bottom 'Button' 370 4 'すべて初期化' 102 26
	$b.ForeColor = [Drawing.Color]::Firebrick
	$b.add_Click({ if (Test-RealInput) { Reset-All } })

	$f.ResumeLayout($false)
	Write-Gui
	$tabs.SelectedIndex = if ($M -eq 'Jiggle') { 0 } else { 1 }

	$f.add_FormClosing({
		param($s, $e)
		if (-not $script:Exiting) { $e.Cancel = $true; $script:Form.Hide() }   # × は通知領域にしまうだけ
	})
	$f.add_Resize({ if ($script:Form.WindowState -eq 'Minimized') { $script:Form.Hide() } })

	# --- 通知領域 ---
	$script:Icons = @{
		0 = New-TrayIcon ([Drawing.Color]::Gray)
		1 = New-TrayIcon ([Drawing.Color]::FromArgb(16, 124, 16))
		2 = New-TrayIcon ([Drawing.Color]::FromArgb(202, 138, 0))
		3 = New-TrayIcon ([Drawing.Color]::FromArgb(196, 43, 28))
	}
	$script:TrayState = -1
	$menu = New-Object Windows.Forms.ContextMenuStrip
	$mi = $menu.Items.Add('表示'); $mi.Font = New-Object Drawing.Font($menu.Font, [Drawing.FontStyle]::Bold); $mi.add_Click({ Show-Main })
	[void]$menu.Items.Add('-')
	$mi = $menu.Items.Add('規定操作を開始'); $mi.add_Click({ if (Test-RealInput) { Start-Run 'Jiggle' } })
	$mi = $menu.Items.Add('記録操作を再生'); $mi.add_Click({ if (Test-RealInput) { Start-Run 'Play' } })
	$mi = $menu.Items.Add('停止'); $mi.add_Click({ if (Test-RealInput) { Stop-Run } })
	[void]$menu.Items.Add('-')
	$mi = $menu.Items.Add('終了'); $mi.add_Click({ if (Test-RealInput) { Exit-App $false } })
	$script:Tray = New-Object Windows.Forms.NotifyIcon
	$script:Tray.ContextMenuStrip = $menu
	$script:Tray.add_DoubleClick({ Show-Main })
	$script:Tray.add_BalloonTipClicked({ Show-Main })
	Update-Tray
	$script:Tray.Visible = $true

	$script:Timer = New-Object Windows.Forms.Timer
	$script:Timer.Interval = 250
	$script:Timer.add_Tick({
		$now = [Environment]::TickCount
		if (-not $script:Started) {
			# フックはメッセージループ内で設定する
			$script:Started = $true
			if (-not (Start-Hook)) { Show-Notify 'Mouse Jiggler' '低レベルフックを設定できませんでした。簡易検知で動作し、記録はできません。' 'Warning' }
			$reg = Get-Startup
			if ($reg -and $SelfPath -and $reg -notlike "*$SelfPath*") { Show-Notify 'Mouse Jiggler' ('自動起動には別の場所の ps1 が登録されています。このファイルで登録し直すには、共通設定で「起動時に自動で開始する」をオンにして保存してください。' + "`n" + $reg) 'Warning' }
		}
		if ($script:Phase -and (Step-Rec)) {
			Update-RecInfo
			if ($script:RecByLimit) { Show-Notify '記録を止めました' ('最大記録時間（{0} 分）に達したため記録を止めました。保存するには「設定を保存」を押してください。' -f ($MaxRecordSec / 60)) }
			Set-Note ('記録しました（{0:N0} イベント）。保存するには「設定を保存」を押してください。' -f [JigV1.R]::Count)
		}
		if (-not $script:PlayNotified -and [JigV1.E]::Mode -eq 2 -and [JigV1.E]::Finished -and [JigV1.E]::State -eq 0) {
			$script:PlayNotified = $true
			Show-Notify '再生が終わりました' ('記録操作の再生が終わりました（{0} 回）。' -f [JigV1.E]::LoopNow)
		}
		Update-Power
		Update-Hook
		Update-Tray
		if ($script:Form.Visible) { $U.Status.Text = if (($now - $script:NoteUntil) -lt 0) { $script:Note } else { Get-Status } }
	})

	[JigV1.N]::HideOwnConsole()
	$script:Ctx = New-Object Windows.Forms.ApplicationContext
	$script:Timer.Start()
	try { [Windows.Forms.Application]::Run($script:Ctx) }
	finally {
		$script:Timer.Stop()
		Stop-All
		if ($script:Tray) { $script:Tray.Visible = $false; $script:Tray.Dispose() }
		$f.Dispose(); $script:Form = $null
	}
}

# ===== メイン =====
if ($ShowConfig) {
	foreach ($k in $Defaults.Keys) {
		$base = if ($Saved.ContainsKey($k)) { $Saved[$k] } else { $Defaults[$k] }
		$src = if ($Cfg[$k] -ne $base) { '指定値' } elseif ($Saved.ContainsKey($k)) { '保存値' } else { '初期値' }
		Write-Host ('{0,-22}{1,-10}（{2}）' -f $k, $Cfg[$k], $src)
	}
	$reg = Get-Startup
	Write-Host ('{0,-22}{1}' -f 'Startup', $(if ($reg) { "登録あり: $reg" } else { '登録なし' }))
	if ([JigV1.R]::Count) { Write-Host ('記録: {0:N0} イベント / {1} / {2}' -f [JigV1.R]::Count, (Format-Ms ([JigV1.R]::DurationMs)), $SavedRecordDate) }
	else { Write-Host '記録: なし' }
	return
}

if ($Startup) {
	Set-Startup ($Startup -eq 'On')
	if ($Startup -eq 'On') { Write-Host ('自動起動に登録しました: {0}' -f (Get-Startup)) } else { Write-Host '自動起動の登録を解除しました。' }
	return
}

if ($Reset -or $ClearRecord -or $All) {
	$doSet = $Reset -or $All
	$doRec = $ClearRecord -or $All
	$what = @()
	if ($doSet) { $what += '設定' }
	if ($doRec) { $what += '記録' }
	if (-not (Confirm-Action ('保存されている{0}を初期化します。よろしいですか？' -f ($what -join 'と')))) { Write-Host 'キャンセルしました。'; return }
	$s = if ($doSet) { @{} } else { $Saved.Clone() }
	if ($doRec) { Save-Store $s '' '' } else { Save-Store $s $SavedRecord $SavedRecordDate }
	Write-Host '初期化しました。'
	return
}

$RunMode = if ($PSBoundParameters.ContainsKey('Mode')) { $Mode } else { $Cfg.LastMode }

if ($SaveSettings -and -not ($NoGui -and $RunMode -eq 'Record')) {
	Save-Store (Get-SaveSet $SettingKeys) $SavedRecord $SavedRecordDate
	Write-Host '設定を保存しました。'
}

try {
	if ($NoGui) { Invoke-Cli $RunMode } else { Invoke-Gui $RunMode }
}
finally { Stop-All }
