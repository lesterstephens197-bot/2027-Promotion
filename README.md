# THD Promotion Pricing Workbench v2
- 逐链接可编辑：SSKU、提报售价、Initial Cost、Promo Cost、Cost折扣、目标IMU、佣金/退货/广告/售后费率、销量。
- SSKU价格组分析：链接数、前台价格区间、价差比例、Promo Cost区间、毛利率和风险判断。
- 同款链接分析：按 Brand + 公司SKU 比较同款多链接的最低/最高售价、价差、毛利差异。
- 汇率、毛利底线、Promo Funding比例及计提基数可调整。
- 导出含三个分析工作表的Excel。

## 运行
```bash
pip install -r requirements.txt
streamlit run app.py
```
将 app.py 和 requirements.txt 上传GitHub，再用Streamlit Community Cloud部署。

注意：SSKU空值不自动合并；同款默认按Brand+公司SKU分组。价格差异阈值（3%、10%）为可调整的初始管理规则，并非THD官方规则。请按公司财务确认Promo Funding计算口径。
