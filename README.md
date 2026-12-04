# bowls-viandas[Panel de Pedidos.md](https://github.com/user-attachments/files/35878625/Panel.de.Pedidos.md)
[Panel de Pedidos.html](https://github.com/user-attachments/files/35878631/Panel.de.Pedidos.html)<!doctype html><html><head><meta charset=utf8><meta name=viewport content="width=device-width,initial-scale=1,viewport-fit=cover"><style>:root{color-scheme:light;box-sizing:border-box;padding-top:env(safe-area-inset-top,0px);padding-bottom:env(safe-area-inset-bottom,0px)}html{scroll-padding-top:env(safe-area-inset-top,0px)}body{margin:0;padding:0;font:14px -apple-system,BlinkMacSystemFont,sans-serif;background:#fff;color:#000}img{max-width:100%}[hidden]:not([hidden=until-found i]){display:none!important}</style></head><body>
<title>Panel de Pedidos</title>
<meta name="claude:viewport-fit-sides" content="cover">
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Barlow+Condensed:wght@600;700&family=Figtree:wght@400;500;600&display=swap">
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<style>
/* Layout: una columna de tarjetas de pedido ordenadas por hora de inicio, con resumen y filtros arriba. */
:root{
  --bg:#eef0f6; --surface:#ffffff; --ink:#1b1f33; --mut:#646a8a; --line:#d5d8ea; --field:#f6f7fc;
  --brand:#27325f; --brand-ink:#ffffff; --accent:#f8d548; --accent-ink:#27325f; --ok:#1f9d5a; --danger:#c0392b;
  --font-display:"Barlow Condensed","Arial Narrow",sans-serif;
  --font-body:"Figtree",system-ui,-apple-system,"Segoe UI",sans-serif;
}
@media (prefers-color-scheme: dark){
  :root:not([data-theme="light"]){
    --bg:#12152a; --surface:#1c2142; --ink:#eceefa; --mut:#9aa0c4; --line:#313865; --field:#252b52;
    --brand:#f8d548; --brand-ink:#27325f; --accent:#f8d548; --accent-ink:#27325f; --ok:#35c07a; --danger:#ff7b6b;
    color-scheme:dark;
  }
}
:root[data-theme="dark"]{
  --bg:#12152a; --surface:#1c2142; --ink:#eceefa; --mut:#9aa0c4; --line:#313865; --field:#252b52;
  --brand:#f8d548; --brand-ink:#27325f; --accent:#f8d548; --accent-ink:#27325f; --ok:#35c07a; --danger:#ff7b6b;
  color-scheme:dark;
}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--ink);font-family:var(--font-body);font-size:15px;
  padding-block:0 40px;padding-left:max(16px,env(safe-area-inset-left,0px));padding-right:max(16px,env(safe-area-inset-right,0px))}
.wrap{max-width:1000px;margin:0 auto;display:flex;flex-direction:column;gap:14px}
.top{display:flex;justify-content:space-between;align-items:center;gap:12px;padding-top:16px}
h1{font-family:var(--font-display);font-size:30px;letter-spacing:.04em;text-transform:uppercase;margin:0;line-height:1}
.live{font-size:12px;color:var(--mut);display:flex;align-items:center;gap:6px}
.dot{width:8px;height:8px;border-radius:50%;background:var(--ok)}
button,input,select,textarea{font:inherit;color:inherit}
.btn{background:var(--brand);color:var(--brand-ink);border:0;border-radius:10px;padding:10px 14px;cursor:pointer;font-weight:600}
.btn.sec{background:var(--surface);color:var(--ink);border:1px solid var(--line)}
.btn.acc{background:var(--accent);color:var(--accent-ink)}
.btn:disabled{opacity:.5;cursor:not-allowed}
:focus-visible{outline:3px solid var(--accent);outline-offset:2px}
.panel{background:var(--surface);border:1px dashed var(--line);border-radius:14px;padding:14px;display:flex;flex-direction:column;gap:10px}
.panel p{margin:0;color:var(--mut);font-size:14px}
.row{display:flex;flex-wrap:wrap;gap:8px;align-items:center}
.row>*{min-width:0}
input[type=file]{max-width:100%}
.ctl{padding:9px 10px;border-radius:10px;border:1px solid var(--line);background:var(--field)}
.stats{display:grid;grid-template-columns:repeat(auto-fit,minmax(120px,1fr));gap:8px}
.stat{background:var(--surface);border-radius:12px;padding:10px 12px}
.stat b{display:block;font-family:var(--font-display);font-size:28px;line-height:1.1;font-variant-numeric:tabular-nums}
.stat span{font-size:12px;color:var(--mut)}
.cads{display:flex;flex-wrap:wrap;gap:8px}
.cad{display:flex;align-items:center;gap:8px;background:var(--surface);border-radius:99px;padding:5px 12px 5px 6px;font-size:14px}
.cad input[type=color]{width:26px;height:26px;border:0;padding:0;background:none;cursor:pointer}
.cad input[type=text]{width:120px;border:1px solid transparent;background:transparent;padding:4px 6px;border-radius:6px}
.cad input[type=text]:hover,.cad input[type=text]:focus{border-color:var(--line);background:var(--field)}
.cad .x{border:0;background:none;color:var(--mut);cursor:pointer;font-size:18px;line-height:1;padding:0 2px}
.card{background:var(--surface);border-radius:14px;padding:12px;display:grid;grid-template-columns:auto 1fr;gap:12px;border-left:10px solid var(--line)}
.card.done{opacity:.6}
.chk{width:44px;height:44px;border-radius:12px;border:2px solid var(--line);background:var(--field);font-size:26px;font-weight:700;line-height:1;cursor:pointer;color:var(--mut);opacity:.9;display:flex;align-items:center;justify-content:center;padding:0}
.chk .t{opacity:.35}
.chk.on{background:var(--ok);border-color:var(--ok);color:#fff}
.chk.on .t{opacity:1}
.chk-l.on{color:var(--ok);font-weight:600}
.chks{display:flex;flex-direction:column;gap:10px}
.chk-l{font-size:12px;color:var(--mut);text-align:center;margin-top:4px}
.chkcol{display:flex;flex-direction:column;align-items:center}
.fields{display:grid;grid-template-columns:repeat(auto-fit,minmax(140px,1fr));gap:8px;min-width:0}
.fields label{font-size:11px;color:var(--mut);text-transform:uppercase;letter-spacing:.06em;display:block;margin-bottom:2px}
.fields input,.fields select,.fields textarea{width:100%;padding:8px;border:1px solid var(--line);border-radius:8px;background:var(--field)}
.wide{grid-column:1/-1}
.brand{display:flex;align-items:center;gap:12px;min-width:0}
.logo{height:56px;width:auto;max-width:42vw;border-radius:12px;display:block}
.hrow{display:flex;gap:8px;align-items:center;justify-content:space-between;flex-wrap:wrap;padding:8px 0;border-top:1px solid var(--line)}
.panel label.row{color:var(--ink);font-size:14px}
.fields textarea.has-nota{border-color:var(--accent);border-width:2px}
.tag{display:inline-block;padding:3px 12px;border-radius:99px;color:#fff;font-size:13px;font-weight:600}
.foot{display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap}
.empty{color:var(--mut);text-align:center;padding:28px 12px;background:var(--surface);border-radius:14px}
.note{background:var(--surface);border:1px solid var(--accent);border-radius:12px;padding:10px 12px;font-size:14px}
</style>

<div class="wrap">
  <div class="top">
    <div class="brand">
      <img class="logo" alt="Bowl's viandas saludables" src="data:image/jpeg;base64,/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAQDAwMDAgQDAwMEBAQFBgoGBgUFBgwICQcKDgwPDg4MDQ0PERYTDxAVEQ0NExoTFRcYGRkZDxIbHRsYHRYYGRj/2wBDAQQEBAYFBgsGBgsYEA0QGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBj/wAARCACgAVQDASIAAhEBAxEB/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUFBAQAAAF9AQIDAAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi4+Tl5ufo6erx8vP09fb3+Pn6/8QAHwEAAwEBAQEBAQEBAQAAAAAAAAECAwQFBgcICQoL/8QAtREAAgECBAQDBAcFBAQAAQJ3AAECAxEEBSExBhJBUQdhcRMiMoEIFEKRobHBCSMzUvAVYnLRChYkNOEl8RcYGRomJygpKjU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVmZ2hpanN0dXZ3eHl6goOEhYaHiImKkpOUlZaXmJmaoqOkpaanqKmqsrO0tba3uLm6wsPExcbHyMnK0tPU1dbX2Nna4uPk5ebn6Onq8vP09fb3+Pn6/9oADAMBAAIRAxEAPwD0qiiivw0+ZCiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooPC9KljtrqVN0dtMy+qxsR+gpqLew7NkVFOkilh/10Tx5/vqV/nTaGmtwasFFLj3pKQgooooAKKKKACiiigAooooAKKKKACiinIjSSBEVmY8BVGSaErgNoqWa2uLZwtzbywseiyoVJ/OoqbTTswasFFFOjjeWVYo1Lu5Cqo6kngChK4Fqx0nVNUEh07T7m6EYy/koW2/WqhDKSCCCOCDX0x4X0ODw94XttOiQCRUDTMOryEfMc/WvDPiFBb2/wASdUjtQAhdXIHQMVBb9a+gzLIngsLCvKWr3Xa521sL7KClfU5miiivnjjuFFFFAgooooAKKKKACiiigAooooAKKKKACiiigAooooAKsWFjdanqUFhZRGWeZwiKPX39qr16l8HNGWW9vddlQHygLeEnsTyx/LA/Gu7LcG8ZiYUF139OprRp+0monW+F/hzomhWqS3sEV/fnlppVyqn0UHoPfrW1q3ibw74dUR6lqEFs2PlhXlyPZRzWf498UHwx4XaW3Yfbbg+VbgjOD3bHoB+uK+eZ5prm5e4uJXlmc7nkc5LH1Jr7bMszoZMo4bDQXNb+r9Wz061aOHXLBan0Rp/irwh4puDpsE8N1K6k+RPCQWA68MK4D4j+ALTSLE67osZitw4E9uOQmeAy+gzjIpnwf0eWfxHc6y6kQ20ZiVj3duv5AfrXffEi7gtfhrqQmxmZBDGp7sSMfyJ/Cmks0y2dfFQSkk7P0Gv31FymtT54ooJyeBS4xX50eO0JRRRQIKKKKACiiigAooooAKKKKACu9+ETQ/8ACeukkYZ2tX8tiPunIzj8K4Ku2+FH/JSIv+veX+Qr0sndsbS/xI3w38WJ674y0my1Xwbfx3cSsYoHljcjlGUZBB/CvmscqCfSvpzxXJ5XgbV3zjFnLz/wE18x9BivoOMIxVam0tWmdWYWuha9H+FfhN9Q1YeIryPFrbNiAEf6yT1+i/z+lcX4c0yLWfFVhpc8jRxXEoR2XqFwScflXuPiPxRovgfw7Ha2qRNOibLayjP6tjovqe9cPD+Bpzk8XiGlCH5meEpLWpPZC+OvGcHhbR/LgZZNSnUiCI87O29vYfqa+fZpprm5kuLiVpZpGLu7HJZj1NWNS1K81fVpdS1CYzXEpyzHp7ADsB6VUrlzrN5ZhV00gtl+vqZ4nEe1emwUUUqqzuERSzH+FRk14qV9jmEorTh8OeIbiPfb6HqMi+q27Y/lVK5tLqymMN5bTW8g/glQqfyNaSpTiuaUWl6FOEluiGiiisyQooooAKKKKACiiigAooooAKKKKACiiigAr6E+GdkLL4bWDYw0+6dvfcTj9AK+ez90n2r6d8MQrB4M0qFRwtpFj/vkV9bwfTTxM5vovzZ6GXx99s8T+Jmtyav46nhVv9Hsf9HQdiR94/n/ACrB0HQdR8Rawmn6dCWYn55CPkiX+8x/zmuq8N+BLvxbrd7qN3ci3sBdyq7KcyO285AHb6mvZdH0TTNB08Wel2qQRDk45Zz6sepNXh8lr5niZYmvpBt+rXkVHDyrTc57DfD2h2nh7QINMtAdsYyznq7Hqx+teP8AxW8R/wBqeJV0e3Y/ZtPJD+jSnr+Q4/OvTNY+IHhfQ7o2t1qHmzg4aK3UyFfrjgfTNVJtL8HfEXR2v4EWR/ufaYx5c0bejf4GvocypRxOHeBwlSKa6X6LodVVc8PZ02rnz8KVhkVreJPD954a8QTaZdkMF+aKUDAkQ9G/x96zrW1uL29is7WNpZ5nCIi9STX5nVozp1HSkveWljxpRlF8r3Ie1Feu6P8ABu3ESy65qUjuRkw2oCqD6bjyf0qxP4W+FdrrJ0S4ufKvhhSj3LggkcDP3c+1e1DhvFuKlUtC/d2OhYKpa70PGqK9W1/4P+XA9x4dvXkZRn7NckZb2Vh3+v515ZNBNbXL29xE8UsbFXjcYKkdiK8/HZbiMFJKtG1+vR/Myq0J0/iQyiiiuAxCiiigAoorY8M+HrzxP4gi020BVD8002OIk7n6+grSlSlVmqcFdsqMXJ2Rj123woP/ABcmH/r3l/kKp+PPCkXhTXobe1lkktZ4t8ZkOWBHDA/z/GrfwqOPiXAPWCX+Qr1MDhqmGzGnSqKzUkb0YOFZRl3PXPHb+X8N9ZbOD9mYfngV839OK+h/iO+z4Y6qc9URfzda+eD9416/GD/2mmv7v6s3zB+8gXIOeQR3FISWcliSfU80UV8jd7HBfSwUUUUhF3R9Nk1jXrTTI22NcSrHu/ug9T+AzX0jpGg6RoGnJb2FpFCiD5pCBub1LNXzn4f1JdI8U6fqcgJS3nV3x/d6H9Ca+jNYifVvB17Fp0oZrm1YQup4bcvHPvX2/CUKXs6tS15r8rdPU9PAJWcupzt98VPCVlePbrPc3RQ4L28W5M+xJGfwrj/HPj/w54j8PGxtNNuZbjcGjnmUJ5R9RySeOMV5oyPFI0ciFHUlWUjBUjgg0leXi+JcViISpSSSem3+ZjUxk5Xiwooor5w4gooooAKKKKACiiigAooooAKKKKACiiigBrfcYn0r6l0PH/CMadj/AJ9ov/QRXy23KH6V9Q+H3D+EtMcdDaRH/wAcFfZ8HfxavovzPTy/eR4daeJ9U8GeNNUWyZZYTdSLJby/dfDnB9j71f8AEXxV1fWdMNjp9sNMRxiWRZN8jD0BwNo/WsDxvCbf4h6xHjH+ksw/EA/1rArxa+ZYvDSqYanNqN3+f3nNOvUg3BPQBkfzr2n4NWM0Hhq/vpMiO5uAEB7hRgn8zj8K8p8P6Fe+I9ei0yyX5m5kkI4iTux/zya+k9K0220jRrfTbNdsMCBF9T7n3PWvW4UwM54h4p/DH8WzfA025c7PNPjTbxeTpF3jEu6SLPquAf51zPwqtBdfEeGQrkW0MkvPY42j+dW/ixrsWp+KotNt33R2ClHIPBkbGR+AAH51n/DLVl0r4gQLKQI7xTbMT2J5X9Rj8azxlajPO1L7Kkr+q/4IqkovEp9D365uI7SxmupjiOJGkY+wGT/KvlrUr6XVNYutRnJL3MrSnPueB+WBX01rsMlz4X1G3hUtJJbSKoHclTgV8x2Nnc6jqMNhaRNJcSsEVB1z/wDW716HGEpt0qUdnf79DXH3fKke/wDw41G61P4eWct27SSRlod7dWCnAPvxx+FcD8YrK3t/E9lexIFluoG83H8RUgAn8Dj8K9X8P6RDoHhm00qEgiBMM/Tc3Vj+JzXhvxG8QReIPGsjWrh7W0X7PEwPDYOWYexP8q6M8ao5VClX1novmty8T7tBKW+ha+FUFhc+Pgl9AkrLAzwbxkBwRzj1xmtb4w6PZ2d/p+p2tusUlzvSYoMBiuCDj15PNcX4S1L+yPG2mXxfaiThXP8Ast8p/Q17L8TdEbWPAsksCb57NvtCAdSoGGH5c/hXl5bSjisorUoxXNF38+j/AMzGilOhKPVHjPhfQJ/Evia30yElVb55ZB/Ag6n+g9zXq/iX4YaRJ4UZNCsxBf26l0bJJmwOVY+p7H1pPhHoaWXhZ9akT99et8p9I1OBj6nJ/Ku3stXsNSuby3tJg8lnN5My91bGf8mvTyTJcP8AU08RFOVT70ulvzNsPh4qn7y1Z8tMCpIYEEcEHtXvnwx8PjSPBsd3LHtur7985PUL/CPy5/GuV8QfD2a6+K8It4mGm3zG4ldRxHjl1/HjH+97V6nf31louiTXt04itraPccdgOgHv0ArHIMneFxFWrXWkNE/1+4jDYfkk5S6Hj/xiu0m8YWlojZMFrlh6FmJ/kBWb8K/+SmW3/XGX/wBBrndb1WfXPEF3q1xw877gvXYvQL+AxXRfCzj4nWv/AFxl/wDQa8NYpYnN41o7Oat6XSOZVOfEKS7np3xTfZ8Mr0f3pIl/8fFfP1e8/Ftwnw5dc/fuYl/Un+leDV1cXO+Miv7q/Nl4/wCNegUUUV8qcAUUUUAFeufCfxYZE/4Ri/kyygvaMx6jun4dR7ZryOprS8uLC+hvbVyk8LiRGHqDmvRyvHywOIjVjt180b0Kvspcx6d8U/BrRSP4o0yIeWxH2yNex6CQf1/OvK/519VIqX2lKlzCNs8QEkZ6YYcj9a+X9StlstZvLNDlYZ3jBznIDED+Ve1xRl0KFSOJp6Ke68/+CdONopPnXUq0UUV8oeeFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAB6V9MeD5Fl8BaO6sD/okY49hivmeu78G/Emfw1pZ0u9s3vLRcmHY4Vo88kc9Rn8q+i4bzClg8RJ1nZSVrnbg6sacnzdTsPGfwyk17V7vWtP1ER3Mqg/Z5E+VmC4+92zgdq8+0j4eeKdVu/LOnPZxBsPNc/KB64HU/hW3o/wAWdTtteuJtUiNzp9xIXEKn5oAeyE9R7Gu8X4o+C2tfOOpSK2P9UYH3/TpXsOhk+Y1HXU+V3d1e1/PX9DocKFV817Gn4V8Kad4U0n7LaZkmfBmuHHzSH+g9BWH4+8eweH7N9N02VJdVkGMA5EAP8Te/oK5LxN8W7y9ia08OwvZRtwbmXHmEf7I6L9eTXmru8kjSSOzuxyzMckn1JpZjxBRw1H6tl/pfovTu/MK2KjBclIGZ3kaSRy7sSWZjkknuaEd45FkjYq6EMrDqCOQaSivh+Z3v1PLvrc9/8KfEHRdZ0iCPUL6C01BVCyxTNsDMP4lJ4IPWtqKDwtp1xLqsK6XbSSfNJcqUUn1+avmbI6Gk2r/dH5V9bR4smoKNWmpNbP8AU9COOaSUlc9X8efEuK4tpdF8OTFlcbZr1eBjuqfXufyrynjp0oorwMxzKtj6ntKr9F0RyVq0qruw/HHv6V9H+Cdbj8Q+CrS5Zg0yJ5E69cOowc/UYP4184Vv+FPF2o+E9Rae0CzQS4E1u5wr46Eeh967chzNYCu3U+CWj/zNcJXVOWuzPoW6ks9B8OTTRxJDbWkLOI1GFAAzgV4N4M8WS6J44/tG9lb7PeuVusnP3jnd+BP5ZrU8YfE2TxHoH9k2VhJZxSkGdnkDFgOdox2zXn455r0s8zuM69J4SWkNfK//AAxticSuZcj2Pqu4v7K105tQuLmKO2Rd5mLfKB65rwfx144m8UX32W0LxaXE2Y0PBlP99h/Idq5Rr29ewFi95cNaqdwgMhKA+u3pUFc+a8SVMbTVKmuVPfz/AOARXxjqR5VoHauv+GU8cHxLsTK4Xekkak9yV4FchUkUssEyTwSNHJGwZHU4KkdDXg4Sv7CtCra/K0/uOWnPlmpH0T458O3Xifw7DptrKkR+1RyO7dkGQSPU89K4L4leDtJ0Lwtp93pVqkJil8iVh96QEZBPqcj9aqad8YdctbNYb6wtr6RePOLGMn6gcZ/Ksfxb4/1LxXZxWc1rBaWqP5hSMlizDgEk/XpX2GZ5llmKozqLWpJJLTb/ACPRrVqM4t9TkqKKK+HPKCiiigDc8PeE9W8TpcNpRtmaAjeksuxuehxjpXbeFfhRqC6vFeeIjAkELBxbRvvMhHTJ6AfzrzvSNZ1HQtTW/wBLuWgmAwTjIYehHcV2w+MfiPyNhsNNL4xv2v19cZr6DK55XFKeLvzL5pnZQdBWc9z1jxHrtr4c8OXGpXLAbF2xp3dz91R+P6V8yyySTTyTSnMkjF2PqScmtPW/EeseIrtbjVrxptvCRgbUT6KP51lZzSz7OFmFSKpq0I7f5ixVf2rSWyCiiivAOQKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigdwooooEFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQO+gUUUUCCiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAi+0W/wBq+zfaIfOxu8reN+PXbnOKkzXlnxXibw74o8M/Ee2j/wCQddCzviB963kOOfplh+Ir06W6t4rF72SVRbpGZTJnjYBnP5c10zoJQhUi73/NdCuXRMUXFu1y1uLiEzKMmMONwHqRnIFLDPBcReZbzxTJnG6Jwwz6ZFeX/Ci3k1lPEvxDvY8T63cyLbZHK28eQoHtkf8AjtT/AAEwvwfQAAD7fc/+hCtq2DVOM3e7jZfN7/cNxPSJ7m3tY/MuriGBCcBpXCDPpkmpQQQCDkHpXi/xTsLn4g/Eey8A2EhWKwsZtSuSoyPNKYjU/X5R/wADrs/hR4hPiL4WabNcN/ploDY3SnqJI/l5+q7TSqYPkoRrX1e67J7ffYfJpc7D7RB9p+zGeIT43CLeN5Hrt6496lrwL4i2uvTftHpe+GHA1TT9GS+ijIz5wjJ3R/8AAlJGO/SvYvDHiSw8W+D7fXdOOI5kIeIn5opAMMh9wf0waK+CdOlCqndNa+QOFkma0dzbTQNNFcwyRrnLpIGUY65IOBUC6rpbEBdUsWJ6AXKHP615N8LQv/DOuvjAx5mo8Y/2Ki+Fvwy8Ca98I9G1XVvDltc3s8bmScs4ZsSMB0YDoBW0sFSp87qSdou2i/4IciPaQQyhgQQehHOaWvGtd065+Deq6f4g8PXt5L4YuLlbXUNKuZjKsG7pJGTyO/8ALnNeu3d7bWOmT6hcSBbeCJpnfoNqjcT+VctbDcijKDvF7f5CcbD1ubZ7lrZLiFplGWiWQF1Huucipa+Z9An1TRfE+h/F/UZGW217VJ7a6UjhIJDtQ/Tg/wDfAr6K1me7tfDmo3VigkuobaWSFcZ3OEJUY784rXF4L2EopO9/z6oJQsS3Oo6fZyCO8v7W3c9FmmVCfwJqwrK6hlIYEZBHIIrxH4ZeCvA/jjwMmteIok13Xbl3N7JcXDGWJ9xwAoI2jGCDjvXd+AvBepeCZNS04a2b7RJZfMsLaUMZLXrlSx4IPHT0z3oxGFpUuaPP70ejVr+gONjtKr3N9ZWQBvLy2tg3QzSqmfpk1Y57DJ9PWvC/h14f8M/EG41vVPHKLqniAX8kL2d1Mw+zxjhQiAjjqPbFZ4bDxqRlObso22V3qJRue4xSxTxLLDKkiNyHRgwP0IpxIVSzEAAZJJwBXC+EPh9ceCfF9/Lo+rEeHLpMrpU252gl4+ZWPbr74PtTfi/r02i/DC6t7Mk3+psunWyr1LScEj/gOfzo+rKVaNOlK6dv6foHLrodzDcQXMfmW08UyZxuicOPzBomuILaMSXE8UKE7Q0rhBn0ya8h+FdrN4E+IGtfDi8m3pJDFqVmxGN2VAkA/wA/w1f+PgB+GVnkA/8AE2tuo/3q1lgksRGipaO1n5MfL71j1Oo0ngkmeFJonkT76K4LJ9R1H4089K8v8FAf8NF/EIgD7tt/IVz06CnGcr/Cr/il+ouU9OkljhiaWaRI0UZZ3YKB9SelNkuraK3FxLcwRwtjEjyKFOenJOK5H4tAH4J+JARnNmev+8tcN8Q1Dfsn6KrKCPL08Y/CtsPhFVUW3a8rDjG57HHqOnzPsh1C0kb+6k6MfyBqzyDgjBrz8fBv4bz2CY8MQwO0YPmQTSI4JA5B3VkeHrnVvAHxXtfAOoapcalomqQtLpc9226WB1zmIt3HH8vem8NSnzKjJtrWzVtt7asOS+x6vUUFzbXKs1tcQzhThjE4cA+hweDXL/EnxEfC/wAMNV1SN8XLRfZ7YdzK/wAq4+mSfwrzr4XafefDv4lR+EdRkPla7pkV9GW4xcKvzp9fvD8BSo4L2lGVW+q2Xe2/3DULq57dNPDbxGW4mjhjHBeRwqj8TUKanpkjhItSspGPRUnQk/gDXAfHbB+CGokgH9/B1/66CpIvg/8ADSTw/DNP4ct7Xdboz3KTPGyZUEtuLYHrRTw9L2Sq1JNXbWiv280JRVrnohO0EtwB1zximwzQ3EIlt5opozwHjcMp/EV5X8I77Urr4Xa7b3d5Le2dnc3FvYXcpJMsIQ9CeoB6fUir/wACAB8DtNAAA8+fp/10NFbB+yU238LS++4OFj0Ke7tbUKbq6ggDcKZZFTP0yajXVNLdwianZMzHAVbhCSfYZry/4x6fZ6r4t8A6bqFutxa3GqtHLE2cOpCgjiuotfhJ8O9Pv4b608J2sNxBIsscgaTKsDkHlvUU1h6MaUZzk7yvsuz9RqKtdnYPIkUZkldURRks5AA+pNQ21/Y3hYWd7bXJX73kyq+Prg15N8Qja618c9A8K+Kbt7fw5LaNcLEZTFHcz5ICs3HoBj/GtPU/g9pltqGn618Pp4/DWpWsocyIXeGePurLnnP5HvTWEpRhF1J2cldaafNhyLqenUUDJHIAPfHSivPMwooooAKKKKAMjxToUPibwbqWhTgbbuBowT/C3VT+BArxmTxjf3v7OVt4ZViPENxeDw48efmVlOCx/wCAYH4176eRXBw/CrR4Pi0/jpb2cuZWuFsNg8pZmTaZAeuep+pr0sDiKcIuNXZPmXqunzNYNdTqNK0m30Hwha6LaqBFZ2ogXA64Xk/icn8a4H4HTw2vwVN1cOEhhvLqSRj0Cg5J/IV6g6B4mTOAylc+nFcPp/w3i0z4UXvge1126SO7aQte+SvmKrsCyhc46DH41FOrGdOcaj1k1+txX0Z5v8PvHcdprniLxdqHhrxJf3Ws3W6GaxsDLGkC52qGyPxx/dFavw08QW9t8bPEGkQ6fqWm2Guf8TC0t9QtzA6yry4CnsctyPSvXdB0i28PeGbHRLAsLezhWFM8FsdWOO5OT+NZHiXwbB4i8S6Fr66hNY3+jzGSKSNA/mKcZjbP8J5/M11yxtCpKcXGyate/bbQrnTZyb8ftgxnv/wj5/maj1H/AItf8SW1eMbPCniCTy7xAPksrsg4kx2Vu/4+grsm8HW5+Ko8c/b5vOFj9hFrsGzbnO7d1z7Vqa5oth4i8O3ei6nF5lrdRmNx3How9CDgg1j9agnBPWPKk/67oOZaHlXwtIP7OevkEEGTUeR/uV1PwXI/4UZoH/XOT/0a1XvC3gG18L/Dq78JQ6lPcw3PnZuJI1Vl8xdpwBxxXP6V8J9Z0bS4dL034o+I7WyhBCQQxRqqgnJx6ck1tWrUayqLnteSa0e1vQG07kXxzvI7rwdY+ELUCbVdXvoUgt15cKrZL47DOBn6+lHxq1aXR/hfb+G7IySXuqsliiQgs7RqBvKgcknAH410vhn4caD4a1aTWfNvdV1eQENqOoy+bKAeoXsv4VZ1Dwbb6n8StL8X3d/M7aZC0dvZbB5au2cyZ655/QVnTr0KcoRvdRu/V9vwQJrQ8v8AEviXRtW+EEnguz8F+MIvKto47WR9LICSR42sTnjJByfc16D8P/F0Gs/CCy1++mKtaW7R3rYLFWiGGJA56AN+Ndtlv7zfnXK+FfBFn4Tutb+x3kk9lqlybr7HLGNkBOdwU9wQcc+lTUxNGrSceWzvfe977ibTRgf8IH8OfHVovinQxJbSXTMy6lpMz2zswOCSvTOeuRTPh1q+u2vjzxJ4D1jV5Naj0lY5be/lAEm1v4HPcjI/I1IPhFBp91cHwr4w1/w7aXDl5LKzkVosn+7u5Wuj8I+C9H8GWM8GmefNPcv5l1eXT+ZNO3qx/E8e5q6len7OUefmT2TWq+f+QNnSE4BNedyeGPhn8TRNr1jEJblJTDJf2LvbTLIB/F0ycY5Ir0T3rz6++FNmPEF1rHhnxJrHhme7bfcx6e6+XKe52nof8TXJhakYtvncX0fT5iiZfhW71vwr8Z5Ph7d69c63pkunm8t5Ls7prUj+Fm7gj19R0rE8e+JoLj4/6PaTabqWp6d4dT7TPBp1uZ2+0OMrkDoB8vNejeEvAOkeE7y61JLm91PVLwYuNQv5N8rjrtHoOB09BT/Cng2Dwvqet6kNQnvr3V7n7RPPKgQgc4QAdhk12rE0Y1HV3ajbtdvd+WhSaueS+NfHtvL438M+NLHw54h0+TS5/Ju5dQsTDG8DnBG7J55bg+tdb8eJI5PhbYSxOHjfVbZlYfxA7iD+Vd/4m0K28UeEr/QL93EF3EYy68lDnIYZ7ggGub1r4cR678MNM8HXeu3QFg8TreiFTI/lghcrnHQj8qKeLoN0pfDyv10/4caa0O4JGOory7wmy2v7THji0nOyW6t7e4gU8eYgAyR69f51saf4F8T2erW13cfFHxDeQxSq7200UYSYA8o2Ox6VoeLPAOj+LLq21CWe807VbUFbfUbCXy5owf4Sf4h7H1Nc8HSpOUHO6krXSemqfWxLstCh8YrqC1+CWvmeQIZYRCgJ+87OMAe/B/KuS+JcEtr+y5pNvMpSSMWCspGCDgcV0ln8J7KTVbbUPFHiXW/EzWreZBBqEg8lGHQlB978a3/G3hGDxt4Rk0G5vpbON5o5vOiQOwKHOMHitaVajRdOCldKV27f0wVlZG9bEG0hA5Plr0/3RXlniOdPEX7S/hXS9NKzf2HFLd30iHIiz0Un1+7x71qf8K08QSx/Z734reKpbcrtMcflxkj0yOldL4V8GaB4N06S00S1ZGlIae4lbfLM3q7Hr9OlZxnSw7lOMuZ2aVk+ve4J2dzzL4ta9DdfE/w14clsb7ULHTnGp39tYQmaR+fkG0duOf8AerK+JHjuLVH0TxHpfhjxNYahol4Ljz73TzFF5RxuUtnjOB+Zr1vQ/BsGjeONd8VPqE15e6syg+YgUQRr0RcdR06+gra1bToNZ0G80i93Nb3cLQSDPZhjP1HX8K3hjqFJ048t+Vb3776WGpJHnfxovYNS/Z9uNQtGDwXDWs0ZHdWcEfzpIvgj4JvtDgV5NbR5oEJYag7AEqDnaeD9K1p/hnDdfB2P4fz69dSQRFdl4YV8wKr7lXbnHHT6VT/4Vr4kNuLZ/iz4nMG3ZsVI1+XGMAjpRSrxhTcKdXltJvrqtLdBKVupX+HetX1x4a8UeFb94Z28PSy2UV1DEI1mj2ttyq8BhtPT1qx8Cv8Akh+m/wDXef8A9GGuk8OeDNG8LeFpdD0hZVjm3ma4lbfLK7DBdj3NclpXwl1nQtLj03R/if4gs7SMkpDDDGFBJyT+JpVKtGsqkVLlu09U+i12uHMndFP4zafb6r4o8B6bdmTyLnU3ikMTlG2kLnDDofeum0X4WeE9A1+21fT31b7TbsWj8/UJJEzgjlTweDUfiP4dTeI9K8Pwz+K9Rhv9GYyJqKxI0s0hA+ds8A8dqbZeA/FNrqdvcz/FTxFdxRSK728sUYWUA5KnHY9KXto+wjThVta91rrr6B0tc0PEf/CD+Iteg8E+I4ba8v5IjcwWsyMG24OWRx0PB6HtXA+MfD9z8J9FTxX4O8QajBaxXEcc2kXkxngmVjjC7uQf85r0Hxh4C0fxi9rdXU11Y6jZnda6hZPsli5zjPcZ7VjW/wAKbabWLXUfFPinXPExtHEkEF/IBCrDoSq9aWGr06cVeenWLV7+nTX8AUlY7+CTzreOXaV3or7T1GRnH61IRQD60leU99DNu4UUUUhBRRRQAUUUUDTCk6mlooC4UUUUCDtRiiigAxzmjFFFABSGloouO4nPpS0UUXEFIAAMUtFABRRRQAUUUUDuFFFFAXCjtRRQDYUUUUCuFFFFAXCiiigAooooAKKKKACiiigdwooooEFFFFABRRRQB//Z">
      <h1>Panel de pedidos</h1>
    </div>
    <div class="live"><span class="dot"></span><span id="liveTxt">Conectando…</span></div>
  </div>

  <div id="note" class="note" hidden></div>

  <div class="panel">
    <b>Panel de notas</b>
    <textarea id="notas" class="ctl" rows="4" maxlength="5000" placeholder="Hacé clic acá para escribir una nota…" aria-label="Notas" style="width:100%;resize:vertical" disabled></textarea>
    <div class="row">
      <button class="btn" id="notasBtn" disabled>Guardar cambios</button>
      <p id="notasMsg" role="status"></p>
    </div>
  </div>

  <div class="panel">
    <b>Cargar pedidos desde Excel</b>
    <p>Subí un .xlsx, .xls o .csv con las columnas <b>cliente, pedido, guarnicion, precio, cadete, inicio, fin, nota</b> (la nota es opcional). Los pedidos entran en la fecha elegida abajo.</p>
    <div class="row">
      <input type="file" id="file" accept=".xls,.xlsx,.csv" class="ctl">
      <button class="btn" id="upBtn">Cargar a la lista</button>
      <button class="btn sec" id="tplBtn">Descargar planilla modelo</button>
    </div>
    <p id="upMsg" hidden></p>
  </div>

  <div class="row">
    <input type="date" id="fecha" class="ctl" aria-label="Fecha">
    <select id="fCad" class="ctl" aria-label="Filtrar por cadete"><option value="">Todos los cadetes</option></select>
    <select id="fEst" class="ctl" aria-label="Filtrar por estado">
      <option value="">Todos</option><option value="p">Pendientes</option><option value="l">Listos (sin salir)</option><option value="s">Salidos</option>
    </select>
    <button class="btn acc" id="addBtn">+ Pedido</button>
    <button class="btn sec" id="dlBtn">Excel del día</button>
    <button class="btn" id="closeBtn">Cerrar el día</button>
  </div>

  <div class="row">
    <input id="newCad" class="ctl" placeholder="Nombre del cadete" maxlength="40" aria-label="Nombre del cadete nuevo">
    <button class="btn sec" id="addCad">+ Cadete</button>
  </div>
  <div class="cads" id="cads"></div>
  <div id="dayBanner" class="note" hidden></div>
  <div id="closeBox" class="panel" hidden></div>
  <div class="stats" id="stats"></div>
  <div id="list"><div class="empty">Cargando pedidos…</div></div>

  <div class="panel">
    <b>Días cerrados</b>
    <p>Cada día que cerrás queda guardado acá para controlarlo. Los pedidos del día se conservan y se pueden ver o bajar en Excel.</p>
    <div id="histList"></div>
  </div>
</div>

<script>
(function(){
  const $ = id => document.getElementById(id);
  const PALETTE = ["#e63946","#2a9d8f","#f4a261","#457b9d","#8e44ad","#e67e22","#16a085","#d81b60","#5d6d7e","#7cb342"];
  let db=null, downloads=null, canWrite=true;
  let pedidos=[], cadetes={}, cierres={}; // cadetes: name -> color; cierres: fecha -> resumen
  let pending=false;

  const hoy=()=>{const d=new Date();d.setMinutes(d.getMinutes()-d.getTimezoneOffset());return d.toISOString().slice(0,10)};
  try{ $("fecha").value = localStorage.getItem("pp-fecha") || hoy(); }catch(e){ $("fecha").value=hoy(); }
  const esc=s=>String(s==null?"":s).replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
  const slug=n=>String(n).toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g,"").replace(/[^a-z0-9]+/g,"-").replace(/^-|-$/g,"")||"cadete";
  const colorDe=n=>cadetes[n]||"#9aa0b8";

  function showNote(t){ $("note").hidden=!t; $("note").textContent=t||""; }
  function setLive(t){ $("liveTxt").textContent=t; }

  function render(){
    const ae=document.activeElement;
    if(ae && $("list").contains(ae) && /INPUT|TEXTAREA|SELECT/.test(ae.tagName)){ pending=true; return; }
    pending=false;
    const f=$("fecha").value, fc=$("fCad").value, fe=$("fEst").value;
    const names=Object.keys(cadetes).sort((a,b)=>a.localeCompare(b,"es"));
    $("fCad").innerHTML='<option value="">Todos los cadetes</option>'+names.map(n=>`<option ${n===fc?"selected":""}>${esc(n)}</option>`).join("");
    $("cads").innerHTML=names.map(n=>`<span class="cad"><input type="color" value="${esc(cadetes[n])}" data-cad="${esc(n)}" aria-label="Color de ${esc(n)}" ${canWrite?"":"disabled"}><input type="text" value="${esc(n)}" data-ren="${esc(n)}" aria-label="Nombre del cadete" maxlength="40" ${canWrite?"":"disabled"}><button class="x" data-del="${esc(n)}" aria-label="Quitar a ${esc(n)}" ${canWrite?"":"disabled"}>×</button></span>`).join("");

    const day=pedidos.filter(p=>p.fecha===f);
    const list=day.filter(p=>(!fc||p.cadete===fc)&&(fe===""||(fe==="s"&&p.salio)||(fe==="l"&&p.listo&&!p.salio)||(fe==="p"&&!p.listo&&!p.salio)))
      .sort((a,b)=>(a.inicio||"99:99").localeCompare(b.inicio||"99:99"));
    const total=day.reduce((s,p)=>s+(+p.precio||0),0);
    $("stats").innerHTML=
      `<div class="stat"><b>${day.length}</b><span>pedidos</span></div>`+
      `<div class="stat"><b>${day.filter(p=>!p.listo&&!p.salio).length}</b><span>pendientes</span></div>`+
      `<div class="stat"><b>${day.filter(p=>p.listo&&!p.salio).length}</b><span>listos, sin salir</span></div>`+
      `<div class="stat"><b>${day.filter(p=>p.salio).length}</b><span>salidos</span></div>`+
      `<div class="stat"><b>$${total.toLocaleString("es-AR")}</b><span>total del día</span></div>`;

    const closed=!!cierres[f], can=canWrite&&!closed, dis=can?"":"disabled";
    $("addBtn").disabled=!can; $("upBtn").disabled=!can; $("closeBtn").disabled=!can;
    const bn=$("dayBanner");
    if(closed){
      const c=cierres[f]; bn.hidden=false;
      bn.innerHTML=`<b>Día cerrado</b> el ${fmtF(f)} a las ${hm(c.cerradoAt)}: ${c.pedidos} pedidos, $${(+c.total||0).toLocaleString("es-AR")}. `+(canWrite?`<button class="btn sec" id="reopen">Reabrir día</button>`:"");
    } else bn.hidden=true;
    renderHist();
    const cadOpts=sel=>'<option value=""></option>'+names.map(n=>`<option ${n===sel?"selected":""}>${esc(n)}</option>`).join("");
    $("list").innerHTML=list.length?list.map(p=>`
      <div class="card ${p.salio?"done":""}" style="border-left-color:${colorDe(p.cadete)}">
        <div class="chks">
          <div class="chkcol"><button class="chk ${p.listo?"on":""}" data-id="${p.id}" data-a="toggle" data-f="listo" aria-label="Marcar pedido listo" ${dis}><span class="t">&#10003;</span></button><span class="chk-l ${p.listo?"on":""}">Listo${p.listo&&p.listoAt?" "+hm(p.listoAt):""}</span></div>
          <div class="chkcol"><button class="chk ${p.salio?"on":""}" data-id="${p.id}" data-a="toggle" data-f="salio" aria-label="Marcar que lo llevó el cadete" ${dis}><span class="t">&#10003;</span></button><span class="chk-l ${p.salio?"on":""}">Salió${p.salio&&p.salioAt?" "+hm(p.salioAt):""}</span></div>
        </div>
        <div class="fields">
          <div><label>Cliente</label><input data-id="${p.id}" data-k="cliente" value="${esc(p.cliente)}" ${dis}></div>
          <div><label>Cadete</label><select data-id="${p.id}" data-k="cadete" ${dis}>${cadOpts(p.cadete)}</select></div>
          <div><label>Empieza</label><input type="time" data-id="${p.id}" data-k="inicio" value="${esc(p.inicio)}" ${dis}></div>
          <div><label>Termina</label><input type="time" data-id="${p.id}" data-k="fin" value="${esc(p.fin)}" ${dis}></div>
          <div><label>Precio</label><input type="number" inputmode="decimal" data-id="${p.id}" data-k="precio" value="${esc(p.precio)}" ${dis}></div>
          <div><label>Guarnición</label><input data-id="${p.id}" data-k="guarnicion" value="${esc(p.guarnicion)}" ${dis}></div>
          <div class="wide"><label>Pedido</label><textarea rows="2" data-id="${p.id}" data-k="pedido" ${dis}>${esc(p.pedido)}</textarea></div>
          <div class="wide"><label>Nota / indicaciones de entrega</label><textarea rows="2" class="${p.nota?"has-nota":""}" placeholder="Ej: entregar a las 13:30, tocar timbre 2B" data-id="${p.id}" data-k="nota" ${dis}>${esc(p.nota)}</textarea></div>
          <div class="wide foot">
            ${p.cadete?`<span class="tag" style="background:${colorDe(p.cadete)}">${esc(p.cadete)}</span>`:"<span></span>"}
            <button class="btn sec" data-id="${p.id}" data-a="del" ${dis}>Eliminar</button>
          </div>
        </div>
      </div>`).join(""):`<div class="empty">No hay pedidos para este filtro. Subí un Excel o tocá “+ Pedido”.</div>`;
  }
  $("list").addEventListener("focusout",()=>{ setTimeout(()=>{ if(pending) render(); },60); });

  async function ensureCad(name){
    name=String(name||"").trim(); if(!name||cadetes[name]) return;
    const color=PALETTE[Object.keys(cadetes).length%PALETTE.length];
    cadetes[name]=color;
    await db.collection("cadetes").doc(slug(name)).set({name,color});
  }

  $("list").addEventListener("change",async e=>{
    const t=e.target; if(!t.dataset.k||!db) return;
    let v=t.value; if(t.dataset.k==="precio") v=+v||0;
    try{
      await db.doc("pedidos/"+t.dataset.id).update({[t.dataset.k]:v});
      if(t.dataset.k==="cadete") await ensureCad(v);
    }catch(err){ showNote("No se pudo guardar el cambio. Revisá que tengas permiso de edición."); }
  });
  const delConfirm={};
  $("list").addEventListener("click",async e=>{
    const b=e.target.closest("button"); if(!b||!db) return;
    const id=b.dataset.id, p=pedidos.find(x=>x.id===id); if(!p) return;
    try{
      if(b.dataset.a==="toggle"){
        const campo=b.dataset.f||"salio", nuevo=!p[campo], now=Date.now();
        const prev={listo:!!p.listo,salio:!!p.salio,listoAt:p.listoAt||0,salioAt:p.salioAt||0}, patch={[campo]:nuevo};
        if(campo==="listo") patch.listoAt=nuevo?now:0;
        if(campo==="salio"){ patch.salioAt=nuevo?now:0; if(nuevo&&!p.listo){ patch.listo=true; patch.listoAt=now; } }
        if(campo==="listo"&&!nuevo){ patch.salio=false; patch.salioAt=0; }
        Object.assign(p,patch); render();
        try{ await db.doc("pedidos/"+id).update(patch); }
        catch(er){ Object.assign(p,prev); render(); showNote("No se pudo marcar el pedido ("+((er&&er.code)||"error")+"). Revisá que tengas permiso de edición."); }
      }
      if(b.dataset.a==="del"){
        if(!delConfirm[id]){ b.textContent="¿Seguro? Tocá otra vez"; delConfirm[id]=setTimeout(()=>{delete delConfirm[id];b.textContent="Eliminar"},3000); return; }
        clearTimeout(delConfirm[id]); delete delConfirm[id];
        await db.doc("pedidos/"+id).delete();
      }
    }catch(err){ showNote("No se pudo guardar el cambio. Revisá que tengas permiso de edición."); }
  });
  $("cads").addEventListener("change",async e=>{
    const t=e.target; if(!db) return;
    try{
      if(t.dataset.cad){ await db.collection("cadetes").doc(slug(t.dataset.cad)).set({name:t.dataset.cad,color:t.value}); }
      if(t.dataset.ren){
        const old=t.dataset.ren, nuevo=t.value.trim();
        if(!nuevo||nuevo===old){ t.value=old; return; }
        if(cadetes[nuevo]){ showNote("Ya hay un cadete con ese nombre."); t.value=old; return; }
        const color=cadetes[old];
        await db.collection("cadetes").doc(slug(nuevo)).set({name:nuevo,color});
        if(slug(nuevo)!==slug(old)) await db.collection("cadetes").doc(slug(old)).delete();
        for(const p of pedidos.filter(x=>x.cadete===old)) await db.doc("pedidos/"+p.id).update({cadete:nuevo});
      }
    }catch(err){ showNote("No se pudo guardar el cambio. Revisá que tengas permiso de edición."); }
  });
  $("cads").addEventListener("click",async e=>{
    const b=e.target.closest("button[data-del]"); if(!b||!db) return;
    const n=b.dataset.del;
    if(b.dataset.sure!=="1"){ b.dataset.sure="1"; b.textContent="¿Quitar?"; setTimeout(()=>{b.dataset.sure="";b.textContent="×"},3000); return; }
    try{ await db.collection("cadetes").doc(slug(n)).delete(); }catch(err){ showNote("No se pudo quitar al cadete."); }
  });
  async function agregarCadete(){
    const n=$("newCad").value.trim(); if(!n||!db) return;
    if(cadetes[n]){ showNote("Ya hay un cadete con ese nombre."); return; }
    try{ await ensureCad(n); $("newCad").value=""; showNote(""); }catch(err){ showNote("No se pudo agregar al cadete. Revisá tu permiso de edición."); }
  }
  $("addCad").onclick=agregarCadete;
  $("newCad").addEventListener("keydown",e=>{ if(e.key==="Enter") agregarCadete(); });
  ["fecha","fCad","fEst"].forEach(i=>$(i).addEventListener("change",()=>{
    if(i==="fecha"){ try{localStorage.setItem("pp-fecha",$("fecha").value)}catch(e){} }
    render();
  }));
  $("addBtn").onclick=async()=>{
    if(!db) return;
    try{ await db.collection("pedidos").add({fecha:$("fecha").value,cliente:"",pedido:"",guarnicion:"",precio:0,cadete:"",inicio:"",fin:"",nota:"",salio:false,creado:Date.now()}); }
    catch(err){ showNote("No se pudo agregar el pedido. Revisá que tengas permiso de edición."); }
  };

  /* ===== Cierre del día ===== */
  function addDays(iso,n){const d=new Date(iso+"T12:00:00Z");d.setUTCDate(d.getUTCDate()+n);return d.toISOString().slice(0,10);}
  function fmtF(iso){const a=String(iso).split("-");return a.length===3?a[2]+"/"+a[1]+"/"+a[0]:iso;}
  function hm(ts){return ts?new Date(ts).toLocaleTimeString("es-AR",{hour:"2-digit",minute:"2-digit"}):"";}
  const money=n=>"$"+(+n||0).toLocaleString("es-AR");

  function renderHist(){
    const ks=Object.keys(cierres).sort().reverse();
    $("histList").innerHTML=ks.length?ks.map(k=>{const c=cierres[k];
      return `<div class="hrow"><span><b>${fmtF(k)}</b> · ${c.pedidos} pedidos · ${money(c.total)}</span><span class="row"><button class="btn sec" data-ver="${k}">Ver</button><button class="btn sec" data-xl="${k}">Excel</button><button class="btn sec" data-delday="${k}" ${canWrite?"":"disabled"}>Eliminar</button></span></div>`;
    }).join(""):"<p>Todavía no cerraste ningún día.</p>";
  }
  $("histList").addEventListener("click",e=>{
    const b=e.target.closest("button"); if(!b) return;
    if(b.dataset.ver){ $("fecha").value=b.dataset.ver; try{localStorage.setItem("pp-fecha",b.dataset.ver)}catch(x){} render(); window.scrollTo({top:0,behavior:"smooth"}); }
    if(b.dataset.xl) exportDay(b.dataset.xl);
    if(b.dataset.delday) eliminarDia(b,b.dataset.delday);
  });
  async function eliminarDia(b,f){
    if(!db) return;
    const del=pedidos.filter(p=>p.fecha===f);
    if(b.dataset.sure!=="1"){
      b.dataset.sure="1"; b.textContent="¿Seguro? Borra "+del.length+" pedidos";
      setTimeout(()=>{ if(b.isConnected){ b.dataset.sure=""; b.textContent="Eliminar"; } },4000);
      return;
    }
    b.disabled=true; b.textContent="Eliminando…";
    try{
      for(const p of del) await db.doc("pedidos/"+p.id).delete();
      await db.doc("cierres/"+f).delete();
      showNote("Se eliminó el día "+fmtF(f)+" con sus "+del.length+" pedidos.");
    }catch(er){ b.disabled=false; b.textContent="Eliminar"; showNote("No se pudo eliminar el día. Revisá tu permiso de edición."); }
  }

  async function exportDay(f){
    if(!downloads) return showNote("La descarga no está disponible en esta vista.");
    const day=pedidos.filter(p=>p.fecha===f).sort((a,b)=>(a.inicio||"99:99").localeCompare(b.inicio||"99:99"));
    if(!day.length) return showNote("No hay pedidos ese día para bajar.");
    const rows=[["cliente","pedido","guarnicion","precio","cadete","inicio","fin","nota","listo","salio","hora de salida"]];
    day.forEach(p=>rows.push([p.cliente||"",p.pedido||"",p.guarnicion||"",+p.precio||0,p.cadete||"",p.inicio||"",p.fin||"",p.nota||"",p.listo?"sí":"no",p.salio?"sí":"no",p.salioAt?hm(p.salioAt):""]));
    const by={}; day.forEach(p=>{const k=p.cadete||"(sin cadete)"; by[k]=by[k]||{n:0,m:0}; by[k].n++; by[k].m+=+p.precio||0;});
    const res=[["cadete","pedidos","monto"]].concat(Object.keys(by).sort().map(k=>[k,by[k].n,by[k].m]));
    const wb=XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(rows),"Pedidos");
    XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(res),"Por cadete");
    const buf=XLSX.write(wb,{type:"array",bookType:"xlsx"});
    try{ await downloads.save({filename:"pedidos_"+f+".xlsx",data:buf}); }catch(er){ if(er&&er.code!=="declined") showNote("No se pudo bajar el archivo."); }
  }
  $("dlBtn").onclick=()=>exportDay($("fecha").value);

  $("closeBtn").onclick=()=>{
    const f=$("fecha").value, next=addDays(f,1), day=pedidos.filter(p=>p.fecha===f);
    const pend=day.filter(p=>!p.salio), sal=day.filter(p=>p.salio);
    $("closeBox").hidden=false;
    $("closeBox").innerHTML=`<b>Cerrar el día ${fmtF(f)}</b>
      <p>${day.length} pedidos: ${sal.length} salieron y ${pend.length} no. Total del día ${money(day.reduce((s,p)=>s+(+p.precio||0),0))}.</p>
      ${pend.length?`<label class="row"><input type="checkbox" id="carry" checked> Pasar los ${pend.length} pedidos sin salir al ${fmtF(next)}</label>`:""}
      <div class="row"><button class="btn acc" id="okClose">Confirmar cierre</button><button class="btn sec" id="noClose">Cancelar</button></div>`;
  };
  $("closeBox").addEventListener("click",async e=>{
    const b=e.target.closest("button"); if(!b||!db) return;
    if(b.id==="noClose"){ $("closeBox").hidden=true; return; }
    if(b.id!=="okClose") return;
    b.disabled=true; b.textContent="Guardando…";
    const f=$("fecha").value, next=addDays(f,1), day=pedidos.filter(p=>p.fecha===f);
    const pend=day.filter(p=>!p.salio), carry=!!($("carry")&&$("carry").checked)&&pend.length>0;
    const quedan=carry?day.filter(p=>p.salio):day;
    const by={}; quedan.forEach(p=>{const k=p.cadete||"(sin cadete)"; by[k]=by[k]||{cadete:k,pedidos:0,monto:0}; by[k].pedidos++; by[k].monto+=+p.precio||0;});
    const resumen={fecha:f,cerradoAt:Date.now(),pedidos:quedan.length,salidos:quedan.filter(p=>p.salio).length,sinSalir:quedan.filter(p=>!p.salio).length,pasadosAlSiguiente:carry?pend.length:0,total:quedan.reduce((s,p)=>s+(+p.precio||0),0),porCadete:Object.values(by)};
    try{
      await db.doc("cierres/"+f).set(resumen);
      if(carry) for(const p of pend) await db.doc("pedidos/"+p.id).update({fecha:next});
      $("closeBox").hidden=true;
      $("fecha").value=next; try{localStorage.setItem("pp-fecha",next)}catch(x){}
      showNote("Día "+fmtF(f)+" cerrado. Ya estás en el "+fmtF(next)+"."); render();
    }catch(er){ b.disabled=false; b.textContent="Confirmar cierre"; showNote("No se pudo cerrar el día. Revisá tu permiso de edición."); }
  });
  $("dayBanner").addEventListener("click",async e=>{
    if(e.target.id!=="reopen"||!db) return;
    try{ await db.doc("cierres/"+$("fecha").value).delete(); }catch(er){ showNote("No se pudo reabrir el día."); }
  });

  /* ===== Excel ===== */
  const norm=s=>String(s).toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g,"").replace(/[^a-z]/g,"");
  const MAP={cliente:["cliente","nombre","nombrecliente"],pedido:["pedido","descripcion","detalle","comida"],guarnicion:["guarnicion","guarni"],precio:["precio","importe","total","monto"],cadete:["cadete","repartidor","delivery"],inicio:["inicio","horainicio","desde","comienza"],fin:["fin","horafin","hasta","termina"],fecha:["fecha","dia"],nota:["nota","notas","observaciones","indicaciones","comentario","aclaracion","entrega"]};
  function hora(v){
    if(v===undefined||v==="") return "";
    if(typeof v==="number"){const m=Math.round((v%1)*1440);return String(Math.floor(m/60)%24).padStart(2,"0")+":"+String(m%60).padStart(2,"0");}
    const m=String(v).match(/(\d{1,2})[:.hH](\d{2})/); return m?m[1].padStart(2,"0")+":"+m[2]:String(v);
  }
  function fechaDe(v,fallback){
    if(v===undefined||v==="") return fallback;
    if(typeof v==="number"){const d=new Date(Math.round((v-25569)*86400000));return d.toISOString().slice(0,10);}
    const s=String(v).trim(); let m=s.match(/^(\d{4})-(\d{2})-(\d{2})/); if(m) return m[0];
    m=s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})$/);
    if(m){const y=m[3].length===2?"20"+m[3]:m[3];return y+"-"+m[2].padStart(2,"0")+"-"+m[1].padStart(2,"0");}
    return fallback;
  }
  function upMsg(t){ $("upMsg").hidden=!t; $("upMsg").textContent=t||""; }
  $("upBtn").onclick=async()=>{
    const f=$("file").files[0];
    if(!f) return upMsg("Elegí un archivo primero.");
    if(!db) return upMsg("Todavía no hay conexión con la base de datos.");
    try{
      const wb=XLSX.read(await f.arrayBuffer(),{type:"array"});
      const rows=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{defval:""});
      const base=$("fecha").value;
      const out=rows.map(r=>{
        const o={salio:false,creado:Date.now()}; const keys=Object.keys(r).map(k=>[norm(k),k]);
        for(const [field,alts] of Object.entries(MAP)){const hit=keys.find(([n])=>alts.includes(n)); o[field]=hit?r[hit[1]]:"";}
        o.fecha=fechaDe(o.fecha,base); o.inicio=hora(o.inicio); o.fin=hora(o.fin);
        o.precio=+String(o.precio).replace(/[^\d.,-]/g,"").replace(",",".")||0;
        o.cadete=String(o.cadete).trim(); o.cliente=String(o.cliente); o.pedido=String(o.pedido); o.guarnicion=String(o.guarnicion); o.nota=String(o.nota);
        return o;
      }).filter(o=>o.cliente||o.pedido);
      if(!out.length) return upMsg("No encontré pedidos. Revisá que los títulos de las columnas sean los del modelo.");
      for(const o of out) await ensureCad(o.cadete);
      let n=0;
      for(const o of out){ await db.collection("pedidos").add(o); n++; upMsg("Cargando… "+n+" de "+out.length); }
      $("file").value=""; upMsg(n+" pedidos cargados.");
    }catch(err){ upMsg("No se pudo cargar el archivo. Revisá el formato o tus permisos de edición."); }
  };
  $("tplBtn").onclick=async()=>{
    if(!downloads) return upMsg("La descarga no está disponible en esta vista.");
    const ws=XLSX.utils.aoa_to_sheet([["cliente","pedido","guarnicion","precio","cadete","inicio","fin","nota"],["Juan Pérez","Bowl de pollo grillado","Arroz",8500,"Lucas","12:00","12:30","Entregar a las 13:00"]]);
    const wb=XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb,ws,"Pedidos");
    const buf=XLSX.write(wb,{type:"array",bookType:"xlsx"});
    try{ await downloads.save({filename:"planilla_modelo.xlsx",data:buf}); }catch(err){ if(err&&err.code!=="declined") upMsg("No se pudo descargar la planilla."); }
  };

  /* ===== Notas ===== */
  let notasGuardadas="";
  const notasMsg=t=>{ $("notasMsg").textContent=t||""; };
  const notasCambiadas=()=>$("notas").value!==notasGuardadas;
  $("notas").addEventListener("input",()=>{ $("notasBtn").disabled=!notasCambiadas(); notasMsg(notasCambiadas()?"Cambios sin guardar":""); });
  $("notasBtn").onclick=async()=>{
    if(!db) return;
    const texto=$("notas").value;
    $("notasBtn").disabled=true; notasMsg("Guardando…");
    try{
      await db.doc("notas/general").set({texto,actualizado:Date.now()});
      notasGuardadas=texto;
      $("notasBtn").disabled=!notasCambiadas(); notasMsg(notasCambiadas()?"Cambios sin guardar":"Guardado");
    }catch(err){ $("notasBtn").disabled=false; notasMsg("No se pudo guardar. Revisá que tengas permiso de edición."); }
  };
  function escucharNotas(){
    db.collection("notas").onSnapshot(s=>{
      const d=s.docs.find(x=>x.id==="general"), texto=d?String(d.data().texto||""):"";
      const editando=notasCambiadas() && $("notas").value!==texto;
      const cambioAjeno=texto!==notasGuardadas;
      notasGuardadas=texto;
      if(!editando){ $("notas").value=texto; $("notasBtn").disabled=true; if(cambioAjeno) notasMsg(""); }
      else if(cambioAjeno) notasMsg("Alguien más cambió la nota. Si guardás, queda tu versión.");
      $("notas").disabled=false; $("notas").readOnly=!canWrite;
    },()=>{ notasMsg("No se pudieron leer las notas."); });
  }

  /* ===== Conexión ===== */
  async function boot(){
    const timer=setTimeout(()=>{ setLive("Sin respuesta del servidor todavía"); },10000);
    try{
      db=await claude.use("db"); downloads=await claude.use("downloads");
      const user=await claude.use("user");
      if(user){ const cw=user.can("data.write"); if(cw===false) canWrite=false; }
    }catch(e){}
    if(!db){ clearTimeout(timer); setLive("Sin conexión"); showNote("Esta vista no puede guardar datos. Abrí el link desde tu cuenta de Claude."); $("list").innerHTML='<div class="empty">No hay conexión con la base de datos.</div>'; return; }
    if(!canWrite){ showNote("Tenés permiso de solo lectura. Pedí acceso de edición para modificar pedidos."); $("addBtn").disabled=true;$("upBtn").disabled=true; }
    escucharNotas();
    db.collection("pedidos").onSnapshot(s=>{
      clearTimeout(timer); setLive("En vivo");
      pedidos=s.docs.map(d=>({id:d.id,...d.data()})); render();
    },e=>{ clearTimeout(timer); setLive("Sin acceso"); showNote("No se pudieron leer los pedidos."); });
    db.collection("cierres").onSnapshot(s=>{
      cierres={}; s.docs.forEach(d=>{cierres[d.id]=d.data();}); render();
    },()=>{});
    db.collection("cadetes").onSnapshot(s=>{
      cadetes={}; s.docs.forEach(d=>{const x=d.data(); cadetes[x.name]=x.color;}); render();
    },()=>{});
  }
  render(); boot();
})();
</script>


</body></html>
