import pandas as pd
import math
import ezdxf
import tkinter as tk
from tkinter import filedialog, messagebox
import os

# --- 核心CAD生成函数 ---
def generate_cad_logic(excel_path, output_dxf):
    try:
        # 读取数据 (LINE表不再跳行)
        df_point = pd.read_excel(excel_path, sheet_name='POINT')
        df_line = pd.read_excel(excel_path, sheet_name='LINE')
        
        doc = ezdxf.new('R2010')
        doc.styles.new('SURVEY_ST', dxfattribs={'font': 'simsun.ttc', 'width': 0.7})
        msp = doc.modelspace()

        # --- 定义专业符号块 (使用 color=0 确保ByBlock颜色生效) ---
        # 1. 检查井块
        well_block = doc.blocks.new(name='WELL_SYMBOL')
        well_block.add_circle((0, 0), radius=0.3, dxfattribs={'color': 0}) 
        well_block.add_line((0, -0.3), (0, 0.3), dxfattribs={'color': 0})
        well_block.add_line((-0.3, 0), (0.3, 0), dxfattribs={'color': 0})

        # 2. 雨水箅块
        grate_block = doc.blocks.new(name='GRATE_SYMBOL')
        grate_block.add_lwpolyline([(-0.3, -0.2), (0.3, -0.2), (0.3, 0.2), (-0.3, 0.2)], close=True, dxfattribs={'color': 0})
        grate_block.add_line((-0.1, -0.2), (-0.1, 0.2), dxfattribs={'color': 0})
        grate_block.add_line((0.1, -0.2), (0.1, 0.2), dxfattribs={'color': 0})

        # 建立坐标字典
        points_dict = {}
        for _, row in df_point.iterrows():
            try:
                pid = str(row['井号']).strip().upper()
                pos = (float(row['X坐标']), float(row['Y坐标']), float(row.get('Z坐标', 0)))
                ptype = str(row.get('类型（中文表示）', '')).strip()
                points_dict[pid] = {'pos': pos, 'type': ptype}
            except: continue

        # 绘制点位
        for pid, info in points_dict.items():
            pos, ptype = info['pos'], info['type']
            # YS/探测点为青色(4)，WS为黄色(2)
            item_color = 4 if "YS" in pid else (2 if "WS" in pid else 4)

            if any(x in ptype for x in ["雨篦", "水口", "污水箅"]):
                msp.add_blockref('GRATE_SYMBOL', pos[:2], dxfattribs={'color': item_color})
            elif "井" in ptype:
                msp.add_blockref('WELL_SYMBOL', pos[:2], dxfattribs={'color': item_color})
            else:
                msp.add_circle(pos[:2], radius=0.1, dxfattribs={'color': item_color})

            # 标注井号
            mt = msp.add_mtext(pid, dxfattribs={'style': 'SURVEY_ST', 'char_height': 0.5, 'color': item_color})
            mt.dxf.insert = (pos[0] + 0.4, pos[1] + 0.4, 0)

        # 绘制管线及组合标注
        s_col, e_col = df_line.columns[0], df_line.columns[1]
        for _, row in df_line.iterrows():
            sid, eid = str(row[s_col]).strip().upper(), str(row[e_col]).strip().upper()
            flow = str(row.get('流向', '正向')).strip()
            material = str(row.get('管材', '')).strip()
            diameter = str(row.get('管径', '')).strip()

            if sid in points_dict and eid in points_dict:
                p_s, p_e = points_dict[sid]['pos'], points_dict[eid]['pos']
                if "反" in flow or "逆" in flow: p_s, p_e = p_e, p_s

                l_color = 4 if "YS" in sid else (2 if "WS" in sid else 7)
                msp.add_line(p_s, p_e, dxfattribs={'color': l_color})

                # 计算管中点及角度
                mid_p = ((p_s[0]+p_e[0])/2, (p_s[1]+p_e[1])/2)
                dx, dy = p_e[0]-p_s[0], p_e[1]-p_s[1]
                angle_rad = math.atan2(dy, dx)
                angle_deg = math.degrees(angle_rad)

                # 画箭头
                L, A = 0.5, math.radians(25)
                v1 = (mid_p[0]-L*math.cos(angle_rad+A), mid_p[1]-L*math.sin(angle_rad+A))
                v2 = (mid_p[0]-L*math.cos(angle_rad-A), mid_p[1]-L*math.sin(angle_rad-A))
                msp.add_lwpolyline([v1, mid_p, v2], close=False, dxfattribs={'color': l_color})

                # 组合标注 (管材 DN管径)
                if material and material.lower() != 'nan':
                    label = f"{material} DN{diameter}" if diameter and diameter.lower() != 'nan' else material
                    txt_angle = angle_deg + 180 if 90 < (angle_deg % 360) <= 270 else angle_deg
                    
                    offset = 0.45
                    off_x, off_y = -math.sin(angle_rad) * offset, math.cos(angle_rad) * offset
                    t_pos = (mid_p[0] - off_x, mid_p[1] - off_y) if 90 < (angle_deg % 360) <= 270 else (mid_p[0] + off_x, mid_p[1] + off_y)

                    txt = msp.add_mtext(label, dxfattribs={
                        'style': 'SURVEY_ST', 'char_height': 0.4, 'color': l_color,
                        'rotation': txt_angle, 'attachment_point': 5
                    })
                    txt.dxf.insert = t_pos

        doc.saveas(output_dxf)
        return True
    except Exception as e:
        return str(e)

# --- GUI 界面类 ---
class App:
    def __init__(self, root):
        self.root = root
        self.root.title("管网 CAD 自动化生成软件 V33")
        self.root.geometry("550x320")
        
        # 居中显示
        tk.Label(root, text="雨污水管网自动化制图系统", font=("微软雅黑", 14, "bold")).pack(pady=15)

        # 输入
        frame1 = tk.Frame(root)
        frame1.pack(pady=5)
        tk.Label(frame1, text="数据源 (Excel): ").pack(side=tk.LEFT)
        self.in_var = tk.StringVar()
        tk.Entry(frame1, textvariable=self.in_var, width=40).pack(side=tk.LEFT, padx=5)
        tk.Button(frame1, text="选择文件", command=self.load_file).pack(side=tk.LEFT)

        # 输出
        frame2 = tk.Frame(root)
        frame2.pack(pady=5)
        tk.Label(frame2, text="保存至 (DXF):  ").pack(side=tk.LEFT)
        self.out_var = tk.StringVar()
        tk.Entry(frame2, textvariable=self.out_var, width=40).pack(side=tk.LEFT, padx=5)
        tk.Button(frame2, text="指定位置", command=self.save_location).pack(side=tk.LEFT)

        # 执行
        self.run_btn = tk.Button(root, text="生成 CAD 图纸", command=self.start, 
                                 bg="#107C10", fg="white", font=("微软雅黑", 10, "bold"), width=20, height=2)
        self.run_btn.pack(pady=25)

    def load_file(self):
        p = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
        if p:
            self.in_var.set(p)
            self.out_var.set(p.replace(".xlsx", "_成果图.dxf"))

    def save_location(self):
        p = filedialog.asksaveasfilename(defaultextension=".dxf", filetypes=[("CAD files", "*.dxf")])
        if p: self.out_var.set(p)

    def start(self):
        if not self.in_var.get() or not self.out_var.get():
            messagebox.showwarning("提示", "请完整填写文件路径！")
            return
        
        self.run_btn.config(text="正在处理...", state=tk.DISABLED)
        self.root.update()
        
        res = generate_cad_logic(self.in_var.get(), self.out_var.get())
        
        if res is True:
            messagebox.showinfo("成功", "图纸生成完毕！")
        else:
            messagebox.showerror("失败", f"处理出错：\n{res}")
        
        self.run_btn.config(text="生成 CAD 图纸", state=tk.NORMAL)

if __name__ == "__main__":
    root = tk.Tk()
    App(root)
    root.mainloop()