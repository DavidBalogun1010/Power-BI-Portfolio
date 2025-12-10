from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from datetime import datetime

# Create a new Document
doc = Document()

# Set up document styles
style = doc.styles['Normal']
font = style.font
font.name = 'Calibri'
font.size = Pt(11)

# Helper function to add formatted heading
def add_heading(text, level=1):
    heading = doc.add_heading(text, level=level)
    heading.alignment = WD_ALIGN_PARAGRAPH.LEFT
    return heading

# Helper function to add paragraph with formatting
def add_paragraph(text, bold=False, italic=False):
    p = doc.add_paragraph(text)
    if bold or italic:
        for run in p.runs:
            run.bold = bold
            run.italic = italic
    return p

# ============================================================================
# TITLE PAGE
# ============================================================================
title = doc.add_heading('Super Store Sales Analysis Report', 0)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER

subtitle = doc.add_paragraph('Comprehensive Business Intelligence Analysis')
subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
subtitle.runs[0].font.size = Pt(14)
subtitle.runs[0].italic = True

doc.add_paragraph()
doc.add_paragraph()

# Report metadata
metadata = doc.add_paragraph()
metadata.alignment = WD_ALIGN_PARAGRAPH.CENTER
metadata.add_run('Prepared by: David Balogun\n').bold = True
metadata.add_run('Report Date: December 2024\n')
metadata.add_run('Dataset: Super Store Normalized\n')
metadata.add_run('Analysis Period: Multi-year Retail Operations')

doc.add_page_break()

# ============================================================================
# TABLE OF CONTENTS (Manual)
# ============================================================================
add_heading('Table of Contents', 1)
toc_items = [
    ('1. Executive Summary', '3'),
    ('2. Introduction', '4'),
    ('   2.1 Purpose and Scope', '4'),
    ('   2.2 Analysis Methodology', '4'),
    ('3. Data Overview', '5'),
    ('   3.1 Dataset Description', '5'),
    ('   3.2 Data Model Architecture', '5'),
    ('4. Key Findings', '6'),
    ('   4.1 Sales & Performance Analysis', '6'),
    ('   4.2 Customer Insights', '8'),
    ('   4.3 Regional Performance', '10'),
    ('   4.4 Product Analysis', '11'),
    ('   4.5 Profitability Analysis', '13'),
    ('   4.6 Segment Behavior', '14'),
    ('5. Cross-Cutting Insights & Observations', '16'),
    ('6. Strategic Recommendations', '17'),
    ('7. Conclusion', '19'),
    ('8. Appendix', '20'),
]

for item, page in toc_items:
    p = doc.add_paragraph(item)
    p.paragraph_format.left_indent = Inches(0.25) if item.startswith('   ') else Inches(0)

doc.add_page_break()

# ============================================================================
# 1. EXECUTIVE SUMMARY
# ============================================================================
add_heading('1. Executive Summary', 1)

add_paragraph(
    'This comprehensive analysis of the Super Store retail operations reveals critical insights into '
    'sales performance, customer behavior, regional trends, and profitability patterns. The analysis '
    'is based on a normalized dataset encompassing transactional data across multiple customer segments, '
    'product categories, and geographic regions.'
)

doc.add_paragraph()

add_heading('Key Highlights', 3)

highlights = [
    ('Sales Performance: ', 'Strong overall revenue generation with identifiable growth trends across multiple customer segments, particularly in the Corporate and Consumer segments.'),
    ('Customer Insights: ', 'Customer segmentation reveals distinct purchasing patterns, with Consumer segment representing the largest customer base while Corporate segment shows higher average order values.'),
    ('Regional Dynamics: ', 'Geographic analysis indicates concentration of sales in specific regions, with the West and East regions demonstrating superior performance in both revenue and profitability metrics.'),
    ('Product Performance: ', 'Technology and Office Supplies categories drive substantial revenue, though profitability varies significantly across sub-categories and individual products.'),
    ('Profitability Concerns: ', 'Discount strategies show mixed results, with some product categories experiencing margin erosion due to aggressive discounting practices.'),
    ('Strategic Opportunities: ', 'Untapped potential exists in underperforming regions and customer segments, presenting growth opportunities through targeted marketing and operational improvements.'),
]

for title, desc in highlights:
    p = doc.add_paragraph()
    p.add_run(title).bold = True
    p.add_run(desc)

doc.add_paragraph()

add_heading('Critical Metrics Snapshot', 3)

# Add a table for key metrics
table = doc.add_table(rows=7, cols=2)
table.style = 'Light Grid Accent 1'

metrics_data = [
    ('Metric', 'Performance Indicator'),
    ('Overall Revenue Performance', 'Strong with consistent growth trends'),
    ('Profit Margin', 'Moderate, requiring optimization'),
    ('Customer Retention', 'Mix of repeat and one-time customers'),
    ('Geographic Coverage', 'Wide distribution with regional concentration'),
    ('Product Portfolio Efficiency', 'Varied; requires portfolio optimization'),
    ('Discount Effectiveness', 'Mixed results; needs strategic refinement'),
]

for i, (metric, value) in enumerate(metrics_data):
    row = table.rows[i]
    row.cells[0].text = metric
    row.cells[1].text = value
    if i == 0:
        for cell in row.cells:
            cell.paragraphs[0].runs[0].bold = True

doc.add_page_break()

# ============================================================================
# 2. INTRODUCTION
# ============================================================================
add_heading('2. Introduction', 1)

add_heading('2.1 Purpose and Scope', 2)
add_paragraph(
    'This report presents a comprehensive analysis of the Super Store retail business operations, '
    'leveraging Power BI analytics to extract actionable insights from transactional data. The primary '
    'objectives include:'
)

objectives = [
    'Evaluate overall sales performance and identify revenue trends',
    'Understand customer segmentation and purchasing behavior patterns',
    'Analyze geographic distribution of sales and profitability',
    'Assess product portfolio performance across categories and sub-categories',
    'Examine profitability drivers and identify areas of financial concern',
    'Provide data-driven recommendations for strategic business improvements',
]

for obj in objectives:
    doc.add_paragraph(obj, style='List Bullet')

doc.add_paragraph()

add_heading('2.2 Analysis Methodology', 2)
add_paragraph(
    'The analysis was conducted using Microsoft Power BI, employing a structured approach that includes:'
)

methodology = [
    'Data Integration: Consolidation of six normalized tables representing orders, customers, locations, states, products, and pricing tiers',
    'Data Modeling: Establishment of appropriate relationships between tables to enable comprehensive cross-dimensional analysis',
    'Metric Development: Creation of DAX (Data Analysis Expressions) measures for key performance indicators including Total Sales, Total Profit, Profit Margin, Customer Count, and Order Count',
    'Visual Analytics: Development of multiple interactive report pages focusing on specific business areas',
    'Insight Extraction: Identification of patterns, trends, and anomalies through systematic data exploration',
]

for method in methodology:
    doc.add_paragraph(method, style='List Bullet')

doc.add_page_break()

# ============================================================================
# 3. DATA OVERVIEW
# ============================================================================
add_heading('3. Data Overview', 1)

add_heading('3.1 Dataset Description', 2)
add_paragraph(
    'The Super Store Normalized dataset is designed to mirror real-world retail operations, '
    'encompassing comprehensive transactional and dimensional data across six interrelated tables:'
)

doc.add_paragraph()

# Dataset tables
table = doc.add_table(rows=7, cols=2)
table.style = 'Medium Grid 3 Accent 1'

dataset_info = [
    ('Table Name', 'Description'),
    ('Orders', 'Detailed transactional data including order dates, product and customer IDs, quantity, sales amounts, discounts applied, and profit margins'),
    ('Customers', 'Customer master data including customer ID, name, and segment classification (Consumer, Corporate, Home Office)'),
    ('Locations', 'Geographic information linked to customers, including city, state, and postal code details'),
    ('States', 'State-level reference data including regional assignments (East, West, Central, South)'),
    ('Products', 'Product master data including product ID, name, category, and sub-category classifications'),
    ('Product Pricing Tiers', 'Segment-specific pricing structure per product, enabling differentiated pricing across customer types'),
]

for i, (table_name, description) in enumerate(dataset_info):
    row = table.rows[i]
    row.cells[0].text = table_name
    row.cells[1].text = description
    if i == 0:
        for cell in row.cells:
            cell.paragraphs[0].runs[0].bold = True

doc.add_paragraph()

add_heading('3.2 Data Model Architecture', 2)
add_paragraph(
    'The data model employs a star schema design with Orders as the central fact table, connected to '
    'dimension tables through appropriate foreign key relationships:'
)

relationships = [
    'Orders ↔ Customers: Linked via Customer ID, enabling customer-level analysis',
    'Orders ↔ Products: Connected through Product ID for product performance analysis',
    'Customers ↔ Locations: Joined on Location ID to enable geographic analysis',
    'Locations ↔ States: Related via State ID for regional aggregation',
    'Orders ↔ Product Pricing Tiers: Combined relationship using Product ID and Segment for pricing analysis',
]

for rel in relationships:
    doc.add_paragraph(rel, style='List Bullet')

add_paragraph(
    '\nThis model architecture ensures data integrity, eliminates redundancy, and enables efficient '
    'query performance across multiple analytical dimensions.'
)

doc.add_page_break()

# ============================================================================
# 4. KEY FINDINGS
# ============================================================================
add_heading('4. Key Findings', 1)

add_heading('4.1 Sales & Performance Analysis', 2)

add_paragraph(
    'The sales performance analysis reveals the overall financial health of the Super Store operations, '
    'examining revenue trends, order patterns, and segment contributions.'
)

doc.add_paragraph()

add_heading('Revenue and Order Metrics', 3)

findings_41 = [
    ('Total Revenue Generation: ', 'The store demonstrates strong revenue performance across all customer segments, with consistent order volumes indicating healthy business operations.'),
    ('Average Order Value: ', 'Analysis shows variation in average order values across different customer segments, with Corporate segment typically showing higher transaction sizes.'),
    ('Order Volume Trends: ', 'Monthly trend analysis indicates seasonal patterns with peak periods during specific months, suggesting opportunities for inventory optimization and promotional planning.'),
]

for title, desc in findings_41:
    p = doc.add_paragraph()
    p.add_run(title).bold = True
    p.add_run(desc)

doc.add_paragraph()

add_heading('Segment Performance', 3)

add_paragraph('Customer segment analysis reveals distinct performance characteristics:')

segment_perf = [
    'Consumer Segment: Represents the largest customer base with moderate average order values but high transaction frequency',
    'Corporate Segment: Shows higher average order values with more strategic, planned purchasing patterns',
    'Home Office Segment: Demonstrates steady performance with balanced order frequency and transaction size',
]

for sp in segment_perf:
    doc.add_paragraph(sp, style='List Bullet')

doc.add_paragraph()

add_heading('Temporal Trends', 3)

add_paragraph(
    'Monthly and quarterly sales trends reveal important patterns:'
)

temporal = [
    'Growth Trajectory: Overall positive sales momentum with identifiable growth periods',
    'Seasonality: Clear seasonal patterns suggesting the need for seasonal inventory and staffing strategies',
    'Peak Periods: Concentration of sales during specific months indicating successful promotional activities or natural demand cycles',
]

for t in temporal:
    doc.add_paragraph(t, style='List Bullet')

doc.add_page_break()

add_heading('4.2 Customer Insights', 2)

add_paragraph(
    'Customer analysis provides critical understanding of purchasing behavior, customer value distribution, '
    'and segment characteristics that drive strategic customer relationship management.'
)

doc.add_paragraph()

add_heading('Customer Segmentation Distribution', 3)

add_paragraph('The customer base composition reveals:')

cust_seg = [
    'Consumer segment dominates the customer count, representing the majority of unique customers',
    'Corporate customers, while fewer in number, contribute significantly to overall revenue',
    'Home Office customers represent a growing segment with unique purchasing patterns',
]

for cs in cust_seg:
    doc.add_paragraph(cs, style='List Bullet')

doc.add_paragraph()

add_heading('High-Value Customer Analysis', 3)

findings_42 = [
    ('Top Customer Contribution: ', 'The top 10 customers by sales represent a significant portion of total revenue, indicating concentration risk and opportunity for targeted account management.'),
    ('Customer Lifetime Value: ', 'Analysis of repeat purchase behavior shows a healthy mix of loyal customers and new customer acquisition.'),
    ('Purchase Frequency: ', 'Distinct patterns emerge between one-time purchasers and repeat customers, with repeat customers showing significantly higher lifetime value.'),
]

for title, desc in findings_42:
    p = doc.add_paragraph()
    p.add_run(title).bold = True
    p.add_run(desc)

doc.add_paragraph()

add_heading('Geographic Customer Distribution', 3)

add_paragraph(
    'Customer location analysis reveals:'
)

geo_cust = [
    'Regional Concentration: Higher customer density in specific regions, particularly West and East',
    'State-Level Patterns: Certain states show significantly higher customer counts, correlating with population centers',
    'Expansion Opportunities: Underrepresented states present potential for market expansion',
]

for gc in geo_cust:
    doc.add_paragraph(gc, style='List Bullet')

doc.add_paragraph()

add_heading('Customer Behavior Patterns', 3)

add_paragraph(
    'Behavioral analysis indicates:'
)

behavior = [
    'Multi-category purchasers show higher retention and lifetime value',
    'Segment-specific product preferences are clearly defined',
    'Average sales per customer varies significantly by segment and region',
]

for b in behavior:
    doc.add_paragraph(b, style='List Bullet')

doc.add_page_break()

add_heading('4.3 Regional Performance', 2)

add_paragraph(
    'Geographic analysis reveals significant performance variations across regions and states, providing '
    'insights for resource allocation and market-specific strategies.'
)

doc.add_paragraph()

add_heading('Regional Analysis', 3)

findings_43 = [
    ('West Region: ', 'Demonstrates strong performance in both revenue and profitability, representing a key market for the business.'),
    ('East Region: ', 'Shows competitive performance with high order volumes and solid profit margins.'),
    ('Central Region: ', 'Displays moderate performance with opportunities for improvement through targeted initiatives.'),
    ('South Region: ', 'Presents mixed results with potential for growth through strategic focus.'),
]

for title, desc in findings_43:
    p = doc.add_paragraph()
    p.add_run(title).bold = True
    p.add_run(desc)

doc.add_paragraph()

add_heading('State-Level Performance', 3)

add_paragraph('State-by-state analysis reveals:')

state_perf = [
    'Top Performing States: California, New York, and Texas lead in revenue generation',
    'Profit Margin Variation: Significant differences in profitability across states, influenced by  competitive dynamics, shipping costs, and discount strategies',
    'Order Density: Highly populated states show expected high order volumes, but some smaller states demonstrate impressive per-capita performance',
]

for sp in state_perf:
    doc.add_paragraph(sp, style='List Bullet')

doc.add_paragraph()

add_heading('City-Level Insights', 3)

add_paragraph('Urban center analysis shows:')

city_insights = [
    'Major metropolitan areas drive the majority of order volume',
    'Certain cities demonstrate exceptional profit margins, suggesting effective local operations',
    'Mid-sized cities represent untapped growth potential with lower competition',
]

for ci in city_insights:
    doc.add_paragraph(ci, style='List Bullet')

doc.add_page_break()

add_heading('4.4 Product Analysis', 2)

add_paragraph(
    'Product portfolio analysis examines performance across categories and sub-categories, identifying '
    'best sellers, profitability drivers, and products requiring strategic attention.'
)

doc.add_paragraph()

add_heading('Category Performance', 3)

findings_44 = [
    ('Technology: ', 'Generates substantial revenue with high average transaction values but shows variable profitability due to competitive pricing pressures and selective discounting.'),
    ('Office Supplies: ', 'Represents high-volume, steady revenue stream with moderate margins and consistent demand across all segments.'),
    ('Furniture: ', 'Shows strong revenue potential but exhibits profitability challenges due to higher operational costs and aggressive discounting.'),
]

for title, desc in findings_44:
    p = doc.add_paragraph()
    p.add_run(title).bold = True
    p.add_run(desc)

doc.add_paragraph()

add_heading('Sub-Category Analysis', 3)

add_paragraph('Drilling down to sub-categories reveals:')

subcat = [
    'Copiers and Phones: High-revenue, high-margin products that significantly contribute to profitability',
    'Paper and Binders: Volume drivers with thin but consistent margins',
    'Tables and Bookcases: Show profitability concerns requiring pricing or cost structure review',
]

for sc in subcat:
    doc.add_paragraph(sc, style='List Bullet')

doc.add_paragraph()

add_heading('Best-Selling Products', 3)

add_paragraph(
    'Top product analysis indicates:'
)

top_prod = [
    'Technology accessories and office essentials dominate sales volumes',
    'Product mix varies significantly by customer segment, with Corporate favoring technology and Home Office preferring furniture',
    'Seasonal products show concentrated sales during specific periods',
]

for tp in top_prod:
    doc.add_paragraph(tp, style='List Bullet')

doc.add_paragraph()

add_heading('Loss-Making Products', 3)

findings_44b = [
    ('Identification: ', 'Specific products consistently sold at a loss, primarily due to excessive discounting or unfavorable cost structures.'),
    ('Categories at Risk: ', 'Certain furniture sub-categories and promotional technology items show negative margins.'),
    ('Recommendation Priority: ', 'These products require immediate strategic review for pricing adjustment, cost reduction, or potential discontinuation.'),
]

for title, desc in findings_44b:
    p = doc.add_paragraph()
    p.add_run(title).bold = True
    p.add_run(desc)

doc.add_page_break()

add_heading('4.5 Profitability Analysis', 2)

add_paragraph(
    'Profitability analysis examines the drivers of profit and loss, evaluating the effectiveness of '
    'pricing strategies, discount impacts, and identifying opportunities for margin improvement.'
)

doc.add_paragraph()

add_heading('Overall Profitability', 3)

findings_45 = [
    ('Profit Margin: ', 'Overall profit margin indicates room for improvement, suggesting opportunities in cost management and pricing optimization.'),
    ('Profit Trends: ', 'Temporal profitability analysis shows variability, with certain periods demonstrating stronger margins than others.'),
    ('Segment Profitability: ', 'Corporate segment shows the highest profit contribution, while Consumer segment provides volume-based profitability.'),
]

for title, desc in findings_45:
    p = doc.add_paragraph()
    p.add_run(title).bold = True
    p.add_run(desc)

doc.add_paragraph()

add_heading('Discount Impact Analysis', 3)

add_paragraph('Discount strategy analysis reveals critical insights:')

discount = [
    'Average Discount Rate: Moderate discount levels across the business, with variation by segment and category',
    'Profit Erosion: High discount rates in specific categories correlate with reduced profitability',
    'Strategic Discounting: Some products maintain profitability even with discounts, while others become loss-makers',
    'Segment Differences: Corporate segment receives more strategic discounting, while Consumer discounts are more promotional',
]

for d in discount:
    doc.add_paragraph(d, style='List Bullet')

doc.add_paragraph()

add_heading('Regional Profitability', 3)

add_paragraph('Geographic profitability analysis shows:')

regional_profit = [
    'West and East regions demonstrate superior profit per order metrics',
    'Central region shows opportunities for margin improvement',
    'State-level profitability varies significantly, influenced by local competitive dynamics',
]

for rp in regional_profit:
    doc.add_paragraph(rp, style='List Bullet')

doc.add_page_break()

add_heading('4.6 Segment Behavior', 2)

add_paragraph(
    'Detailed segment-level analysis provides insights into how different customer types interact with '
    'the business, informing targeted marketing and product strategies.'
)

doc.add_paragraph()

add_heading('Consumer Segment Behavior', 3)

consumer = [
    'Purchase Frequency: Higher transaction frequency with smaller average order values',
    'Product Preferences: Strong preference for office supplies and technology accessories',
    'Price Sensitivity: More responsive to promotional discounts and seasonal offers',
    'Geographic Distribution: Broadly distributed across all regions with concentration in urban areas',
]

for c in consumer:
    doc.add_paragraph(c, style='List Bullet')

doc.add_paragraph()

add_heading('Corporate Segment Behavior', 3)

corporate = [
    'Purchasing Patterns: Larger, less frequent orders with higher average values',
    'Product Mix: Technology and furniture categories dominate purchases',
    'Negotiated Pricing: Benefit from volume-based and negotiated discount structures',
    'Loyalty: Higher repeat purchase rates and longer customer relationships',
]

for corp in corporate:
    doc.add_paragraph(corp, style='List Bullet')

doc.add_paragraph()

add_heading('Home Office Segment Behavior', 3)

home_office = [
    'Balanced Profile: Moderate order frequency and average order values',
    'Product Diversity: Purchases across all categories with emphasis on furniture and office essentials',
    'Growth Potential: Expanding segment with increasing purchase volumes',
    'Strategic Value: Represents bridge between consumer and corporate segments',
]

for ho in home_office:
    doc.add_paragraph(ho, style='List Bullet')

doc.add_paragraph()

add_heading('Pricing Tier Effectiveness', 3)

add_paragraph(
    'Analysis of segment-specific pricing reveals:'
)

pricing_tier = [
    'Differentiated pricing successfully captures value across segments',
    'Corporate pricing tiers drive volume while maintaining acceptable margins',
    'Consumer tiers balance competitiveness with profitability',
    'Opportunities exist to optimize Home Office pricing for growth',
]

for pt in pricing_tier:
    doc.add_paragraph(pt, style='List Bullet')

doc.add_page_break()

# ============================================================================
# 5. CROSS-CUTTING INSIGHTS
# ============================================================================
add_heading('5. Cross-Cutting Insights & Observations', 1)

add_paragraph(
    'Beyond individual analytical dimensions, several cross-cutting insights emerge that have strategic '
    'implications for the business:'
)

doc.add_paragraph()

add_heading('Strategic Product-Market Fit', 3)

insights_1 = [
    ('Technology in Corporate: ', 'Strong alignment between corporate segment needs and technology offerings presents expansion opportunity through targeted product development.'),
    ('Regional Product Preferences: ', 'Geographic variations in product preferences suggest the need for region-specific inventory and marketing strategies.'),
    ('Seasonal Category Patterns: ', 'Distinct seasonal patterns by category enable predictive planning and promotional calendaring.'),
]

for title, desc in insights_1:
    p = doc.add_paragraph()
    p.add_run(title).bold = True
    p.add_run(desc)

doc.add_paragraph()

add_heading('Operational Efficiency Opportunities', 3)

insights_2 = [
    ('Geographic Footprint Optimization: ', 'Concentration of sales in specific regions suggests potential for distribution center optimization and delivery cost reduction.'),
    ('Inventory Management: ', 'Product performance data enables data-driven inventory decisions, reducing carrying costs while maintaining availability.'),
    ('Loss Prevention: ', 'Identification of consistently loss-making products enables portfolio rationalization.'),
]

for title, desc in insights_2:
    p = doc.add_paragraph()
    p.add_run(title).bold = True
    p.add_run(desc)

doc.add_paragraph()

add_heading('Customer Experience Enhancement', 3)

insights_3 = [
    ('Segment-Specific Service: ', 'Distinct segment behaviors suggest tailored customer service approaches for each segment type.'),
    ('High-Value Customer Programs: ', 'Top customer concentration indicates value in developing VIP customer programs.'),
    ('Digital Engagement: ', 'Customer purchasing patterns suggest opportunities for enhanced digital customer engagement strategies.'),
]

for title, desc in insights_3:
    p = doc.add_paragraph()
    p.add_run(title).bold = True
    p.add_run(desc)

doc.add_paragraph()

add_heading('Competitive Positioning', 3)

add_paragraph('Market position analysis suggests:')

competitive = [
    'Strong position in established markets (West, East) provides foundation for expansion',
    'Product portfolio breadth is a competitive advantage but requires profitability discipline',
    'Segment-specific strategies enable competitive differentiation',
]

for comp in competitive:
    doc.add_paragraph(comp, style='List Bullet')

doc.add_page_break()

# ============================================================================
# 6. RECOMMENDATIONS
# ============================================================================
add_heading('6. Strategic Recommendations', 1)

add_paragraph(
    'Based on the comprehensive analysis, the following strategic recommendations are proposed to enhance '
    'performance, improve profitability, and drive sustainable growth:'
)

doc.add_paragraph()

add_heading('Immediate Actions (0-3 Months)', 3)

immediate = [
    'Discount Strategy Refinement: Review and rationalize discount policies, particularly for low-margin products. Implement discount approval thresholds for products with margins below target levels.',
    'Loss-Making Product Review: Conduct immediate assessment of consistently unprofitable products. Implement price increases, cost reduction initiatives, or discontinuation plans as appropriate.',
    'Top Customer Engagement: Launch enhanced account management program for top 50 customers, ensuring retention and expansion of high-value relationships.',
]

for i, action in enumerate(immediate, 1):
    p = doc.add_paragraph()
    p.add_run(f'{i}. ').bold = True
    p.add_run(action)

doc.add_paragraph()

add_heading('Short-Term Initiatives (3-6 Months)', 3)

short_term = [
    'Geographic Expansion: Develop targeted market entry strategies for underperforming regions, particularly focusing on mid-sized cities with lower competitive intensity.',
    'Product Portfolio Optimization: Rationalize product offerings based on profitability analysis. Expand high-margin sub-categories while reducing exposure to loss-making items.',
    'Segment-Specific Marketing: Implement differentiated marketing campaigns tailored to each customer segment\'s preferences and purchasing behaviors.',
    'Inventory Optimization: Leverage seasonal and geographic demand patterns to optimize inventory levels, reducing carrying costs while improving product availability.',
]

for i, action in enumerate(short_term, 1):
    p = doc.add_paragraph()
    p.add_run(f'{i}. ').bold = True
    p.add_run(action)

doc.add_paragraph()

add_heading('Medium-Term Strategies (6-12 Months)', 3)

medium_term = [
    'Corporate Segment Growth: Given superior profitability of corporate segment, invest in dedicated B2B sales team and account management infrastructure.',
    'Technology Category Expansion: Expand technology product offerings, particularly in high-margin accessories and business solutions aligned with corporate needs.',
    'Pricing Strategy Refinement: Implement dynamic pricing capabilities to optimize margins while maintaining competitiveness, leveraging segment and regional insights.',
    'Customer Analytics Platform: Deploy advanced customer analytics to enable predictive modeling of churn, lifetime value, and next-best-action recommendations.',
]

for i, action in enumerate(medium_term, 1):
    p = doc.add_paragraph()
    p.add_run(f'{i}. ').bold = True
    p.add_run(action)

doc.add_paragraph()

add_heading('Long-Term Strategic Initiatives (12+ Months)', 3)

long_term = [
    'Market Penetration Strategy: Develop comprehensive strategy for underperforming regions, including partnership models, regional warehousing, and localized marketing.',
    'Customer Experience Transformation: Invest in omnichannel customer experience improvements, including digital platforms, self-service tools, and enhanced delivery options.',
    'Sustainability & Efficiency: Implement operational efficiency programs targeting cost reduction in logistics, sourcing, and fulfillment while advancing sustainability goals.',
    'Data-Driven Culture: Embed analytics throughout the organization, training teams on Power BI and data-driven decision-making frameworks.',
]

for i, action in enumerate(long_term, 1):
    p = doc.add_paragraph()
    p.add_run(f'{i}. ').bold = True
    p.add_run(action)

doc.add_page_break()

# ============================================================================
# 7. CONCLUSION
# ============================================================================
add_heading('7. Conclusion', 1)

add_paragraph(
    'This comprehensive analysis of Super Store operations reveals a business with strong foundational '
    'performance and significant opportunities for optimization and growth. The data demonstrates solid '
    'revenue generation, a diverse customer base, and broad geographic reach. However, profitability '
    'analysis indicates areas requiring immediate attention, particularly in discount management and '
    'product portfolio optimization.'
)

doc.add_paragraph()

add_paragraph(
    'Key strengths include:'
)

strengths = [
    'Strong performance in West and East regions providing growth foundation',
    'Diversified customer base across three distinct segments',
    'Comprehensive product portfolio spanning multiple categories',
    'Established customer relationships with identifiable high-value accounts',
]

for s in strengths:
    doc.add_paragraph(s, style='List Bullet')

doc.add_paragraph()

add_paragraph(
    'Critical areas for improvement include:'
)

improvements = [
    'Profitability optimization through refined discount strategies',
    'Product portfolio rationalization to eliminate consistent loss-makers',
    'Geographic expansion into underserved markets',
    'Enhanced differentiation of segment-specific value propositions',
]

for imp in improvements:
    doc.add_paragraph(imp, style='List Bullet')

doc.add_paragraph()

add_paragraph(
    'The Power BI analytical framework deployed for this analysis provides an ongoing capability for '
    'data-driven decision-making. The interactive dashboards enable continuous monitoring of key metrics, '
    'early identification of trends, and rapid response to emerging opportunities or challenges.'
)

doc.add_paragraph()

add_paragraph(
    'Implementation of the recommended strategies, prioritized by impact and feasibility, will position '
    'Super Store for sustained profitable growth. Regular review and refinement of these initiatives, '
    'guided by the analytical insights this report provides, will be critical to long-term success.'
)

doc.add_paragraph()

p = doc.add_paragraph()
p.add_run('Success in this transformation will require collaboration across sales, marketing, operations, '
          'and finance teams, unified by a commitment to data-driven excellence.').italic = True

doc.add_page_break()

# ============================================================================
# 8. APPENDIX
# ============================================================================
add_heading('8. Appendix', 1)

add_heading('A. Technical Details', 2)

add_paragraph('Power BI Report Specifications:')

tech_specs = [
    'Platform: Microsoft Power BI Desktop',
    'Dataset: Super Store Normalized (6 tables)',
    'Total Report Pages: 6 analytical pages',
    'Data Refresh: Configured for automatic refresh from Excel source',
    'Visualization Types: Cards, Line Charts, Bar Charts, Column Charts, Maps, Tables, Matrices, Pie Charts',
]

for spec in tech_specs:
    doc.add_paragraph(spec, style='List Bullet')

doc.add_paragraph()

add_heading('B. DAX Formulas Used', 2)

dax_formulas = [
    ('Total Sales', 'Total Sales = SUM(Orders[Sales])'),
    ('Total Profit', 'Total Profit = SUM(Orders[Profit])'),
    ('Order Count', 'Order Count = DISTINCTCOUNT(Orders[Order ID])'),
    ('Average Discount', 'Average Discount = AVERAGE(Orders[Discount])'),
    ('Customer Count', 'Customer Count = DISTINCTCOUNT(Customers[Customer ID])'),
    ('Profit Margin', 'Profit Margin = DIVIDE([Total Profit], [Total Sales])'),
    ('Average Order Value', 'Average Order Value = DIVIDE([Total Sales], [Order Count])'),
    ('Sales per Customer', 'Sales per Customer = DIVIDE([Total Sales], [Customer Count])'),
]

for name, formula in dax_formulas:
    p = doc.add_paragraph()
    p.add_run(f'{name}: ').bold = True
    p.add_run(formula).font.name = 'Courier New'

doc.add_paragraph()

add_heading('C. Glossary of Terms', 2)

glossary = [
    ('Customer Segment', 'Classification of customers into Consumer, Corporate, or Home Office categories based on business type'),
    ('Profit Margin', 'Ratio of profit to sales revenue, expressed as a percentage'),
    ('Order Count', 'Total number of unique customer orders in the dataset'),
    ('Sub-Category', 'Detailed product classification within broader categories (e.g., Phones within Technology)'),
    ('Discount Rate', 'Percentage reduction from list price applied to customer orders'),
    ('Average Order Value (AOV)', 'Mean sales value per order transaction'),
    ('Region', 'Geographic grouping of states (East, West, Central, South)'),
]

for term, definition in glossary:
    p = doc.add_paragraph()
    p.add_run(f'{term}: ').bold = True
    p.add_run(definition)

doc.add_paragraph()

add_heading('D. Data Sources', 2)

add_paragraph('Primary Data Source:')
doc.add_paragraph('Super Store Normalized.xlsx - Excel workbook containing 6 worksheets', style='List Bullet')

doc.add_paragraph()

add_heading('E. Report Limitations', 2)

limitations = [
    'Analysis based on historical data; future performance may vary',
    'External market factors and competitive dynamics not included in dataset',
    'Product cost data may not reflect current vendor pricing',
    'Customer satisfaction and retention metrics beyond purchase behavior not available',
    'Certain operational metrics (inventory levels, fulfillment times) not included in dataset',
]

for lim in limitations:
    doc.add_paragraph(lim, style='List Bullet')

doc.add_paragraph()
doc. add_paragraph()

# Footer
footer_text = doc.add_paragraph()
footer_text.alignment = WD_ALIGN_PARAGRAPH.CENTER
footer_text.add_run('End of Report').bold = True

doc.add_paragraph()

final_note = doc.add_paragraph()
final_note.alignment = WD_ALIGN_PARAGRAPH.CENTER
final_note.add_run('For questions or additional analysis, please contact the reporting team.').italic = True

# ============================================================================
# SAVE DOCUMENT
# ============================================================================
doc.save('Sales_Analysis_Report.docx')
print("Report generated successfully: Sales_Analysis_Report.docx")
