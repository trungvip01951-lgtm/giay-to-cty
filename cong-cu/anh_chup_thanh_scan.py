# Biến ảnh chụp giấy tờ thành bản scan: nắn phẳng phối cảnh theo 4 góc (tay chọn), làm trắng nền. Sửa IM, toạ độ góc trong lời gọi lam() rồi chạy.
import numpy as np, sys
from PIL import Image, ImageFilter, ImageOps
IM='/tmp/claude-0/-home-user-giay-to-cty/a9f51351-1e75-5ecc-be4a-6bf6c9a9b1dd/images/'
W,H=1240,1754
def coeffs(dst,src):
    A=[];B=[]
    for (x,y),(u,v) in zip(dst,src):
        A+= [[x,y,1,0,0,0,-u*x,-u*y],[0,0,0,x,y,1,-v*x,-v*y]]; B+=[u,v]
    return np.linalg.solve(np.array(A,float),np.array(B,float)).tolist()
def lam(f,src,out):
    im=Image.open(IM+f).convert('RGB')
    w=im.transform((W,H),Image.PERSPECTIVE,coeffs([(0,0),(W,0),(W,H),(0,H)],src),Image.BICUBIC,fillcolor=(255,255,255))
    a=np.asarray(w).astype(np.float32)
    bg=np.asarray(w.filter(ImageFilter.GaussianBlur(25))).astype(np.float32)
    bg=np.maximum(bg,np.asarray(w.convert('L').filter(ImageFilter.MaxFilter(15)).filter(ImageFilter.GaussianBlur(20)).convert('RGB')).astype(np.float32))
    n=np.clip(a/np.maximum(bg,1)*255,0,255)
    n=np.clip((n-40)*255/(255-40),0,255)   # tăng tương phản, nền trắng
    Image.fromarray(n.astype(np.uint8)).save(out,quality=92)
lam('22.webp',[(45,470),(885,402),(865,1445),(0,1445)],'p1.jpg')
lam('23.webp',[(82,318),(878,262),(908,1528),(-20,1498)],'p2.jpg')
