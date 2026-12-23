"""Portable thesis plotting defaults. No fonts or project data bundled."""
from pathlib import Path
import os
import warnings
import matplotlib
matplotlib.use("Agg")
from matplotlib import pyplot as plt, font_manager, cycler

PALETTE = {
    # 光域主色及光谱同系梯度
    "optical": "#A60000",
    "optical_dark": "#6B0F1A",
    "optical_mid": "#C84B31",
    "optical_light": "#DF8670",
    # 电域主色及次色
    "electric": "#0F4D92",
    "electric_sec": "#3A75B8",
    "electric_light": "#8CB4E0",
    # 控制 / 达标 / 第二稳态
    "control": "#1F6F5B",
    "teal": "#2B7A8B",
    # 警示 / 偏移 / 次优基线
    "warn": "#C87A12",
    # 失锁 / 告警 / 越限 / 严峻基线
    "alert": "#7A3B8C",
    # 中性结构与辅助灰阶
    "gray_dark": "#272727",
    "gray_mid": "#5C6670",
    "gray_light": "#D6DCE2",
    # 兼容旧键名（全部映射至统一语义色值）
    "blue_main": "#0F4D92",
    "blue_sec": "#3A75B8",
    "green": "#1F6F5B",
    "red": "#A60000",
    "amber": "#C87A12",
    "purple": "#7A3B8C",
}

METHOD_COLORS = {
    "B1": PALETTE["gray_mid"],
    "B2": PALETTE["alert"],
    "B3": PALETTE["teal"],
    "B4": PALETTE["warn"],
    "Affine": PALETTE["electric"],
    "AffineFrozen": PALETTE["electric"],
}

DUTY_COLORS = {
    0.3: PALETTE["electric"],
    0.5: PALETTE["alert"],
    0.7: PALETTE["control"],
}

OPTICAL_SPEC_COLORS = {
    0: PALETTE["optical_dark"],
    45: PALETTE["optical_light"],
    90: PALETTE["optical_mid"],
    180: PALETTE["optical"],
}



PALETTE.update(optical_bg="#FAF0F0", electric_bg="#EDF3FA", control_bg="#EEF6F3",
               warn_bg="#FCF4E8", alert_bg="#F5EEF7", block_bg="#F7F8FA", electrode="#D8DDE3")
SIZES = {"single": (4.6, 2.75), "pair": (7.2, 3.05), "quad": (7.2, 5.4)}

def _font(key, names):
    path = os.environ.get(key)
    if path:
        font_manager.fontManager.addfont(path)
        return font_manager.FontProperties(fname=path).get_name()
    for i, name in enumerate(names):
        try:
            font_manager.findfont(name, fallback_to_default=False)
        except ValueError:
            continue
        if i:
            warnings.warn(f"{names[0]} unavailable. Using {name}. Verify the rendered output.")
        return name
    raise RuntimeError(f"Install {names[0]} or set {key} to a licensed font file.")

def apply_thesis_style(font_size=9.5, box_axes=False):
    for app in ("Word","PowerPoint","Excel"):
        path=Path(f"/Applications/Microsoft {app}.app/Contents/Resources/DFonts/Simsun.ttc")
        if path.exists():
            font_manager.fontManager.addfont(str(path))
            break
    cjk=_font("PPTX_CJK_FONT",["SimSun","宋体","Noto Serif CJK SC","Source Han Serif SC","Songti SC","Noto Sans CJK SC"])
    roman=_font("PPTX_ROMAN_FONT",["Times New Roman","Liberation Serif","STIXGeneral"])
    plt.rcParams.update({
        "axes.prop_cycle": cycler(color=[PALETTE[n] for n in
            ("electric","control","optical","warn","alert","teal","gray_mid")]),
        "figure.figsize": SIZES["single"],
        "lines.linewidth": 1.25, "lines.markersize": 4.5,
        "text.color": PALETTE["gray_dark"], "axes.labelcolor": PALETTE["gray_dark"],
        "xtick.color": PALETTE["gray_dark"], "ytick.color": PALETTE["gray_dark"],
        "mathtext.cal": "STIXGeneral:italic", "mathtext.tt": "DejaVu Sans Mono",
        "font.family": [roman, cjk],
        "font.serif": [roman, cjk],
        "font.size": font_size,
        "axes.titlesize": font_size + 0.8,
        "axes.titleweight": "normal",
        "axes.labelsize": font_size,
        "xtick.labelsize": font_size - 0.5,
        "ytick.labelsize": font_size - 0.5,
        "legend.fontsize": font_size - 0.8,
        "axes.unicode_minus": False,
        "mathtext.fontset": "custom",
        "mathtext.rm": roman,
        "mathtext.it": roman+":italic",
        "mathtext.bf": roman+":bold",
        "mathtext.sf": "Arial",
        "mathtext.fallback": "stix",
        "pdf.fonttype": 42,
        "ps.fonttype": 42,
        "axes.linewidth": 0.9,
        "axes.edgecolor": PALETTE["gray_dark"],
        "axes.spines.top": box_axes,
        "axes.spines.right": box_axes,
        "axes.grid": True,
        "grid.color": PALETTE["gray_light"],
        "grid.alpha": 0.45,
        "grid.linewidth": 0.5,
        "legend.frameon": True,
        "legend.facecolor": "#FFFFFF",
        "legend.edgecolor": PALETTE["gray_light"],
        "legend.framealpha": 0.92,
        "savefig.dpi": 300,
        "savefig.facecolor": "white",
        "figure.facecolor": "white",
    })
    return cjk



def save_plot(fig, path):
    """Keep the designed canvas ratio and write paired PDF and PNG outputs."""
    path=Path(path)
    path.parent.mkdir(parents=True,exist_ok=True)
    fig.canvas.draw()
    for fmt in ("pdf","png"):
        fig.savefig(path.with_suffix("."+fmt),format=fmt,dpi=300,facecolor="white")
    plt.close(fig)

if __name__=="__main__":
    apply_thesis_style()
    fig,ax=plt.subplots(layout="constrained")
    for y,label,marker in [([0.4,0.8,1.7,2.4],"输入","o"),([0.3,0.6,1.1,1.6],"输出","s")]:
        ax.plot([1,2,3,4],y,marker=marker,label=label)
    ax.set(xlabel="采集序号", ylabel="电压（V）",xticks=[1,2,3,4])
    ax.legend()
    save_plot(fig,"example_plot.pdf")
