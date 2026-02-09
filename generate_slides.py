#!/usr/bin/env python3
"""
Universal Adaptive Slide Generator
Converts CSV/Excel files into high-end Marp-compatible Markdown presentations
with adaptive intelligence, strategic insights, and Swiss International Design.
"""

import pandas as pd
import json
import os
import sys
from pathlib import Path
from typing import Dict, List, Tuple, Optional
import openai
from datetime import datetime

# Configuration
DEFAULT_LLM_MODEL = "gpt-4o-mini"  # Can be changed to gpt-4o for better results
MARP_THEME = "default"
CHART_COLORS = ["#FF4500", "#1A1A1A", "#4A4A4A", "#7A7A7A", "#AAAAAA"]


class AdaptiveSlideGenerator:
    """Main class for generating adaptive slides from CSV data."""
    
    def __init__(self, csv_path: str, api_key: Optional[str] = None):
        """
        Initialize the generator.
        
        Args:
            csv_path: Path to CSV/Excel file
            api_key: OpenAI API key (or set OPENAI_API_KEY env var)
        """
        self.csv_path = Path(csv_path)
        self.api_key = api_key or os.getenv("OPENAI_API_KEY")
        
        if not self.api_key:
            raise ValueError(
                "OpenAI API key required. Set OPENAI_API_KEY environment variable "
                "or pass api_key parameter."
            )
        
        self.client = openai.OpenAI(api_key=self.api_key)
        
        # Load data - handle multiple sheets
        self.sheets = self._load_data()
        # For backward compatibility, use first sheet as primary df
        if isinstance(self.sheets, dict):
            self.df = list(self.sheets.values())[0]
            self.sheet_names = list(self.sheets.keys())
        else:
            self.df = self.sheets
            self.sheet_names = ["Sheet1"]
        self.domain = None
        self.column_mapping = {}
        self.insights = []
        self.sheet_analyses = {}  # Store analysis per sheet
        self.has_financial_metrics = False  # Whether to show revenue/cost sections
        
    def _load_data(self) -> pd.DataFrame | Dict[str, pd.DataFrame]:
        """Load CSV or Excel file. Returns DataFrame for CSV, dict of sheet_name->DataFrame for Excel."""
        if self.csv_path.suffix.lower() == '.csv':
            return pd.read_csv(self.csv_path)
        elif self.csv_path.suffix.lower() in ['.xlsx', '.xls']:
            # Load all sheets
            excel_file = pd.ExcelFile(self.csv_path)
            if len(excel_file.sheet_names) == 1:
                return pd.read_excel(self.csv_path)
            else:
                # Multiple sheets - return dict
                return {name: pd.read_excel(self.csv_path, sheet_name=name) for name in excel_file.sheet_names}
        else:
            raise ValueError(f"Unsupported file format: {self.csv_path.suffix}")
    
    def _detect_domain_and_map_columns(self, df: Optional[pd.DataFrame] = None) -> Tuple[str, Dict[str, str], bool]:
        """
        Use LLM to detect report domain and map columns to standard keys.
        
        Args:
            df: DataFrame to analyze (defaults to self.df)
        
        Returns:
            Tuple of (domain, column_mapping, has_financial_metrics)
        """
        if df is None:
            df = self.df
        # Prepare sample data for LLM
        sample_data = df.head(3).to_dict('records')
        columns = list(df.columns)
        
        prompt = f"""Analyze this data report and:

1. Detect the EXACT "Report Domain" from these specific categories:
   - "SEO" (if columns contain: URL, keyword, task, backlink, domain, page, title, meta, ranking, position, search volume, organic traffic, SERP)
   - "Performance Marketing" or "Paid Advertising" (if columns contain: spend, cost, impressions, clicks, conversions, ROAS, ROI, CPC, CPM, campaign, ad set)
   - "Social Media" (if columns contain: post, engagement, likes, shares, followers, reach, impressions, social platform names)
   - "E-commerce Analytics" (if columns contain: product, SKU, sales, revenue, orders, cart, checkout, inventory)
   - "Content Marketing" (if columns contain: article, blog, content, views, engagement, author, publish date)
   - "Email Marketing" (if columns contain: email, open rate, click rate, unsubscribe, campaign, subject)
   - "Analytics" or "Web Analytics" (if columns contain: pageviews, sessions, bounce rate, user, device, browser, traffic source)
   
   Be VERY specific. If you see URLs, tasks, keywords, rankings → it's SEO. If you see spend, cost, ROAS → it's Performance Marketing.

2. Map the raw column headers to standard metric keys. Use these standard keys:
   - spend, amount_spent, cost (only for paid advertising)
   - impressions, views
   - clicks, link_clicks
   - conversions, purchases, sales
   - revenue, conversion_value, sales_value
   - roas, roi, return_on_ad_spend
   - ctr, click_through_rate
   - cpc, cost_per_click
   - cpm, cost_per_mille
   - campaign_name, campaign
   - date, reporting_starts, reporting_ends
   - status, delivery, active_status
   - url, page_url, link (for SEO)
   - keyword, search_term (for SEO)
   - task, action_item (for SEO)
   - ranking, position (for SEO)
   - domain, website (for SEO)

3. Return JSON format:
{{
  "domain": "detected domain name (be specific: SEO, Performance Marketing, etc.)",
  "has_financial_metrics": true/false (true only if domain is Performance Marketing/E-commerce with spend/revenue),
  "column_mapping": {{
    "raw_column_name": "standard_key",
    ...
  }}
}}

Sample data columns: {columns}
Sample data (first 3 rows): {json.dumps(sample_data, default=str, indent=2)}

Return ONLY valid JSON, no markdown formatting."""
        
        try:
            response = self.client.chat.completions.create(
                model=DEFAULT_LLM_MODEL,
                messages=[
                    {"role": "system", "content": "You are a data analyst expert at mapping marketing metrics to standard keys."},
                    {"role": "user", "content": prompt}
                ],
                temperature=0.3,
                response_format={"type": "json_object"}
            )
            
            result = json.loads(response.choices[0].message.content)
            domain = result.get("domain", "Marketing Analytics")
            has_financial = result.get("has_financial_metrics", False)
            mapping = result.get("column_mapping", {})
            return domain, mapping, has_financial
            
        except Exception as e:
            print(f"Warning: LLM analysis failed: {e}")
            print("Using fallback domain detection...")
            # Fallback: improved keyword matching
            col_lower_all = " ".join([c.lower() for c in columns])
            has_seo_keywords = any(x in col_lower_all for x in ['url', 'keyword', 'task', 'backlink', 'domain', 'ranking', 'position', 'serp', 'organic'])
            has_financial_keywords = any(x in col_lower_all for x in ['spent', 'cost', 'revenue', 'roas', 'roi', 'cpc', 'cpm'])
            
            if has_seo_keywords and not has_financial_keywords:
                domain = "SEO"
                has_financial = False
            elif has_financial_keywords:
                domain = "Performance Marketing"
                has_financial = True
            else:
                domain = "Analytics"
                has_financial = False
            
            mapping = {}
            for col in columns:
                col_lower = col.lower()
                if any(x in col_lower for x in ['spent', 'cost', 'amount']) and has_financial:
                    mapping[col] = 'spend'
                elif 'impression' in col_lower:
                    mapping[col] = 'impressions'
                elif 'click' in col_lower and 'ctr' not in col_lower:
                    mapping[col] = 'clicks'
                elif 'purchase' in col_lower or 'conversion' in col_lower:
                    mapping[col] = 'conversions'
                elif 'roas' in col_lower or 'roi' in col_lower:
                    mapping[col] = 'roas'
                elif 'campaign' in col_lower or 'name' in col_lower:
                    mapping[col] = 'campaign_name'
                elif 'url' in col_lower or 'link' in col_lower:
                    mapping[col] = 'url'
                elif 'keyword' in col_lower or 'search' in col_lower:
                    mapping[col] = 'keyword'
                elif 'task' in col_lower:
                    mapping[col] = 'task'
                else:
                    mapping[col] = col.lower().replace(' ', '_')
            
            return domain, mapping, has_financial
    
    def _generate_strategic_insights_for_sheet(self, df: pd.DataFrame, domain: str, num_slides: int = 3) -> List[Dict]:
        """Generate insights for a specific sheet/DataFrame."""
        numeric_cols = df.select_dtypes(include=['number']).columns
        summary_stats = {}
        for col in numeric_cols[:10]:
            summary_stats[col] = {
                "sum": float(df[col].sum()),
                "mean": float(df[col].mean()),
                "max": float(df[col].max()),
                "min": float(df[col].min())
            }
        
        # Domain-specific focus
        if domain == "SEO":
            focus_areas = "SEO performance, keyword rankings, URL optimization, task completion, organic traffic growth"
            metric_context = "URLs, keywords, tasks, rankings"
        elif domain == "Performance Marketing":
            focus_areas = "Budget allocation efficiency, campaign optimization, ROAS/ROI analysis, conversion funnel"
            metric_context = "Spend, conversions, ROAS"
        else:
            focus_areas = "Performance trends, optimization opportunities, key metrics analysis"
            metric_context = "Key performance indicators"
        
        prompt = f"""You are a senior {domain} strategist analyzing this report.

Data Summary:
- Total rows: {len(df)}
- Columns: {list(df.columns)}
- Summary statistics: {json.dumps(summary_stats, indent=2)}

Generate {num_slides} strategic insight slides. Each slide should have:
1. **Observation**: A key data finding or pattern specific to {domain}
2. **Implication**: What this means for the business
3. **Action**: Specific, actionable recommendation

Focus on: {focus_areas}
Context: {metric_context}

Return JSON format:
{{
  "insights": [
    {{
      "title": "Slide title",
      "observation": "Key finding",
      "implication": "Business impact",
      "action": "Recommended action"
    }},
    ...
  ]
}}

Return ONLY valid JSON, no markdown formatting."""
        
        try:
            response = self.client.chat.completions.create(
                model=DEFAULT_LLM_MODEL,
                messages=[
                    {"role": "system", "content": f"You are a senior {domain} strategist providing actionable insights."},
                    {"role": "user", "content": prompt}
                ],
                temperature=0.7,
                response_format={"type": "json_object"}
            )
            
            result = json.loads(response.choices[0].message.content)
            return result.get("insights", [])
        except Exception as e:
            print(f"Warning: Insight generation failed: {e}")
            return []
    
    def _generate_strategic_insights(self, num_slides: int = 5) -> List[Dict]:
        """
        Generate strategic insight blocks for slides using LLM.
        
        Args:
            num_slides: Number of insight slides to generate
            
        Returns:
            List of insight dictionaries with observation, implication, action
        """
        # Prepare summary statistics
        numeric_cols = self.df.select_dtypes(include=['number']).columns
        summary_stats = {}
        for col in numeric_cols[:10]:  # Limit to first 10 numeric columns
            summary_stats[col] = {
                "sum": float(self.df[col].sum()),
                "mean": float(self.df[col].mean()),
                "max": float(self.df[col].max()),
                "min": float(self.df[col].min())
            }
        
        # Get top campaigns by spend
        spend_col = None
        for col in self.df.columns:
            if 'spent' in col.lower() or 'cost' in col.lower() or 'amount' in col.lower():
                spend_col = col
                break
        
        top_campaigns = []
        if spend_col:
            campaign_col = None
            for col in self.df.columns:
                if 'campaign' in col.lower() or 'name' in col.lower():
                    campaign_col = col
                    break
            
            if campaign_col:
                top_campaigns = self.df.nlargest(5, spend_col)[[campaign_col, spend_col]].to_dict('records')
        
        # Domain-specific focus
        if self.domain == "SEO":
            focus_areas = "SEO performance, keyword rankings, URL optimization, task completion, organic traffic growth"
            metric_context = "URLs, keywords, tasks, rankings"
        elif self.domain == "Performance Marketing":
            focus_areas = "Budget allocation efficiency, campaign optimization, ROAS/ROI analysis, conversion funnel"
            metric_context = "Spend, conversions, ROAS"
        else:
            focus_areas = "Performance trends, optimization opportunities, key metrics analysis"
            metric_context = "Key performance indicators"
        
        prompt = f"""You are a senior {self.domain} strategist analyzing this report.

Data Summary:
- Total rows: {len(self.df)}
- Columns: {list(self.df.columns)}
- Summary statistics: {json.dumps(summary_stats, indent=2)}
- Top campaigns by spend: {json.dumps(top_campaigns, default=str, indent=2) if top_campaigns else "N/A"}

Generate {num_slides} strategic insight slides. Each slide should have:
1. **Observation**: A key data finding or pattern specific to {self.domain}
2. **Implication**: What this means for the business
3. **Action**: Specific, actionable recommendation

Focus on: {focus_areas}
Context: {metric_context}

Return JSON format:
{{
  "insights": [
    {{
      "title": "Slide title",
      "observation": "Key finding",
      "implication": "Business impact",
      "action": "Recommended action"
    }},
    ...
  ]
}}

Return ONLY valid JSON, no markdown formatting."""
        
        try:
            response = self.client.chat.completions.create(
                model=DEFAULT_LLM_MODEL,
                messages=[
                    {"role": "system", "content": "You are a senior marketing strategist providing actionable insights."},
                    {"role": "user", "content": prompt}
                ],
                temperature=0.7,
                response_format={"type": "json_object"}
            )
            
            result = json.loads(response.choices[0].message.content)
            return result.get("insights", [])
            
        except Exception as e:
            print(f"Warning: Insight generation failed: {e}")
            # Fallback insights
            return [
                {
                    "title": "Budget Allocation Analysis",
                    "observation": f"Total spend across {len(self.df)} campaigns",
                    "implication": "Review budget distribution for optimization",
                    "action": "Reallocate budget to top-performing campaigns"
                },
                {
                    "title": "Performance Trends",
                    "observation": "Campaign performance varies significantly",
                    "implication": "Opportunity to scale winners and pause losers",
                    "action": "Implement automated bid adjustments"
                }
            ]
    
    def _create_chart_js_code(self, chart_type: str, data: Dict, chart_id: str) -> str:
        """Generate Unicode-based visual charts that work in Marp preview."""
        colors = CHART_COLORS
        labels = data.get('labels', [])
        values = data.get('values', [])
        
        if not labels or not values:
            return ""
        
        max_value = max(values)
        max_bar_length = 40  # Maximum bar length in characters
        
        if chart_type == "bar":
            # Create Unicode bar chart using markdown table
            chart_rows = []
            for i, (label, value) in enumerate(zip(labels[:8], values[:8])):  # Limit to 8
                # Don't truncate - let CSS handle wrapping for better readability
                bar_length = int((value / max_value) * max_bar_length) if max_value > 0 else 0
                bar = "█" * bar_length
                formatted_value = f"₹{value:,.0f}" if value > 1000 else f"{value:.2f}"
                
                chart_rows.append(f"| **{label}** | `{bar}` | **{formatted_value}** |")
            
            return f"""
<div class="chart-container">

| Campaign | Visualization | Value |
|:---------|:-------------|:------|
{chr(10).join(chart_rows)}

</div>"""
        
        elif chart_type == "line":
            # Create simple markdown table for line chart data
            chart_rows = []
            for i, (label, value) in enumerate(zip(labels[:8], values[:8])):
                short_label = label[:25] + "..." if len(label) > 25 else label
                formatted_value = f"{value:.2f}"
                chart_rows.append(f"| **{short_label}** | **{formatted_value}** |")
            
            return f"""
<div class="chart-container">

| Campaign | Value |
|:---------|:------|
{chr(10).join(chart_rows)}

</div>"""
        
        elif chart_type == "doughnut":
            # Create visual pie/donut chart using Unicode circle segments
            total = sum(values)
            if total == 0:
                return ""
            
            # Create pie chart visualization using Unicode characters
            pie_chart_html = []
            pie_chart_html.append('<div class="pie-chart-container">')
            # Dynamic title based on chart context
            chart_title = "Distribution by Status"
            pie_chart_html.append(f'<h3>{chart_title}</h3>')
            pie_chart_html.append('<div class="pie-chart-wrapper">')
            
            # Calculate angles for pie segments
            current_angle = 0
            pie_segments = []
            
            for i, (label, value) in enumerate(zip(labels[:8], values[:8])):  # Limit to 8 segments
                percentage = (value / total * 100) if total > 0 else 0
                angle = (value / total * 360) if total > 0 else 0
                
                # Use Unicode circle segments to create pie chart
                pie_segments.append({
                    'label': label,
                    'value': value,
                    'percentage': percentage,
                    'angle': angle,
                    'start_angle': current_angle
                })
                current_angle += angle
            
            # Create visual pie chart using CSS and Unicode
            pie_chart_html.append('<div class="pie-chart-visual">')
            pie_chart_html.append('<div class="pie-chart-legend">')
            
            # Color palette for pie segments
            colors = ["#FF4500", "#1A1A1A", "#4A4A4A", "#7A7A7A", "#AAAAAA", "#CCCCCC", "#E0E0E0", "#F0F0F0"]
            
            # Determine if values are financial (check if any value > 100, likely currency)
            is_financial = any(v > 100 for v in values)
            
            for i, segment in enumerate(pie_segments):
                color = colors[i % len(colors)]
                # Format value based on type
                if is_financial:
                    value_str = f"₹{segment['value']:,.0f}"
                else:
                    value_str = f"{segment['value']:,.0f}" if segment['value'] >= 1 else f"{segment['value']:.2f}"
                
                pie_chart_html.append(f'''
<div class="pie-segment-item">
  <span class="pie-color-indicator" style="background-color: {color};"></span>
  <span class="pie-label"><strong>{segment['label']}</strong></span>
  <span class="pie-value">{value_str}</span>
  <span class="pie-percentage">{segment['percentage']:.1f}%</span>
</div>''')
            
            pie_chart_html.append('</div>')  # Close pie-chart-legend
            pie_chart_html.append('</div>')  # Close pie-chart-visual
            pie_chart_html.append('</div>')  # Close pie-chart-wrapper
            pie_chart_html.append('</div>')  # Close pie-chart-container
            
            return '\n'.join(pie_chart_html)
        
        return ""
    
    def _prepare_chart_data(self) -> List[Dict]:
        """Prepare data for charts - domain-aware."""
        charts = []
        
        # Find name/label column (campaign, URL, task, etc.)
        name_col = None
        for col in self.df.columns:
            col_lower = col.lower()
            if 'campaign' in col_lower or 'name' in col_lower or 'url' in col_lower or 'task' in col_lower or 'keyword' in col_lower:
                name_col = col
                break
        
        # Financial charts (only if domain supports it)
        if self.has_financial_metrics:
            # Find spend column
            spend_col = None
            for col in self.df.columns:
                if 'spent' in col.lower() or 'cost' in col.lower() or 'amount' in col.lower():
                    spend_col = col
                    break
            
            # Chart 1: Top campaigns by spend
            if spend_col and name_col:
                top_items = self.df.nlargest(10, spend_col)
                charts.append({
                    "type": "bar",
                    "id": "chart_spend",
                    "data": {
                        "labels": top_items[name_col].head(8).tolist(),
                        "values": top_items[spend_col].head(8).tolist(),
                        "label": "Amount Spent"
                    }
                })
            
            # Chart 2: ROAS if available
            roas_col = None
            for col in self.df.columns:
                if 'roas' in col.lower():
                    roas_col = col
                    break
            
            if roas_col and name_col:
                top_roas = self.df[self.df[roas_col].notna()].nlargest(8, roas_col)
                if len(top_roas) > 0:
                    charts.append({
                        "type": "bar",
                        "id": "chart_roas",
                        "data": {
                            "labels": top_roas[name_col].tolist(),
                            "values": top_roas[roas_col].tolist(),
                            "label": "ROAS"
                        }
                    })
            
            # Chart 3: Spend distribution by status
            if spend_col:
                delivery_col = None
                for col in self.df.columns:
                    if 'delivery' in col.lower() or 'status' in col.lower() or 'active' in col.lower():
                        delivery_col = col
                        break
                
                if delivery_col:
                    spend_by_status = self.df.groupby(delivery_col)[spend_col].sum()
                    charts.append({
                        "type": "doughnut",
                        "id": "chart_status",
                        "data": {
                            "labels": spend_by_status.index.tolist(),
                            "values": spend_by_status.values.tolist()
                        }
                    })
        
        # SEO-specific charts
        elif self.domain == "SEO":
            # Chart: Top URLs by task count or keyword count
            if name_col:
                # Count items per URL/keyword
                if 'url' in name_col.lower():
                    url_counts = self.df[name_col].value_counts().head(8)
                    charts.append({
                        "type": "bar",
                        "id": "chart_urls",
                        "data": {
                            "labels": url_counts.index.tolist(),
                            "values": url_counts.values.tolist(),
                            "label": "Tasks per URL"
                        }
                    })
                elif 'keyword' in name_col.lower():
                    keyword_counts = self.df[name_col].value_counts().head(8)
                    charts.append({
                        "type": "bar",
                        "id": "chart_keywords",
                        "data": {
                            "labels": keyword_counts.index.tolist(),
                            "values": keyword_counts.values.tolist(),
                            "label": "Occurrences"
                        }
                    })
            
            # Chart: Task status distribution
            status_col = None
            for col in self.df.columns:
                if 'status' in col.lower() or 'state' in col.lower() or 'complete' in col.lower():
                    status_col = col
                    break
            
            if status_col:
                status_counts = self.df[status_col].value_counts()
                charts.append({
                    "type": "doughnut",
                    "id": "chart_status",
                    "data": {
                        "labels": status_counts.index.tolist(),
                        "values": status_counts.values.tolist()
                    }
                })
        
        return charts
    
    def generate_marp_presentation(self, output_path: str = "presentation.md") -> str:
        """
        Generate Marp-compatible Markdown presentation.
        
        Args:
            output_path: Output file path
            
        Returns:
            Path to generated file
        """
        # Step 1: Analyze all sheets if multiple
        if isinstance(self.sheets, dict):
            print(f"📑 Analyzing {len(self.sheets)} sheets...")
            all_insights = []
            all_domains = []
            for sheet_name, sheet_df in self.sheets.items():
                print(f"  📊 Analyzing sheet: {sheet_name}")
                domain, mapping, has_financial = self._detect_domain_and_map_columns(sheet_df)
                all_domains.append(domain)
                self.sheet_analyses[sheet_name] = {
                    "domain": domain,
                    "mapping": mapping,
                    "has_financial": has_financial,
                    "df": sheet_df
                }
                # Generate insights for this sheet
                num_insights = min(3, max(2, len(sheet_df) // 10))
                sheet_insights = self._generate_strategic_insights_for_sheet(sheet_df, domain, num_insights)
                for insight in sheet_insights:
                    insight["sheet"] = sheet_name
                all_insights.extend(sheet_insights)
            
            # Determine primary domain (most common or Performance Marketing if present)
            if "Performance Marketing" in all_domains:
                self.domain = "Performance Marketing"
            elif "SEO" in all_domains:
                self.domain = "SEO"
            else:
                self.domain = max(set(all_domains), key=all_domains.count) if all_domains else "Analytics"
            
            # Check if any sheet has financial metrics
            self.has_financial_metrics = any(a["has_financial"] for a in self.sheet_analyses.values())
            
            # Use primary sheet's mapping
            primary_sheet = list(self.sheets.keys())[0]
            self.column_mapping = self.sheet_analyses[primary_sheet]["mapping"]
            self.insights = all_insights[:8]  # Limit total insights
            print(f"✓ Combined insights from all sheets. Primary domain: {self.domain}")
        else:
            # Single sheet (CSV or single-sheet Excel)
            print("🔍 Detecting report domain and mapping columns...")
            self.domain, self.column_mapping, self.has_financial_metrics = self._detect_domain_and_map_columns()
            print(f"✓ Domain: {self.domain}")
            
            # Step 2: Generate strategic insights
            print("💡 Generating strategic insights...")
            num_slides = min(6, max(3, len(self.df) // 5))
            self.insights = self._generate_strategic_insights(num_slides)
            print(f"✓ Generated {len(self.insights)} insight slides")
        
        # Step 3: Prepare chart data
        charts = self._prepare_chart_data()
        
        # Step 4: Generate Marp Markdown
        print("📊 Generating Marp presentation...")
        
        marp_content = self._build_marp_content(charts)
        
        # Write to file
        output_file = Path(output_path)
        output_file.write_text(marp_content, encoding='utf-8')
        
        print(f"✅ Presentation generated: {output_file.absolute()}")
        return str(output_file.absolute())
    
    def _get_domain_metrics(self) -> Dict:
        """Get domain-appropriate metrics for the title slide."""
        metrics = {
            "total_items": len(self.df),
            "total_spend": None,
            "total_revenue": None,
            "avg_roas": None,
            "total_urls": None,
            "total_tasks": None,
            "total_keywords": None,
        }
        
        # Financial metrics (only if domain supports it)
        if self.has_financial_metrics:
            spend_col = None
            for col in self.df.columns:
                if 'spent' in col.lower() or 'cost' in col.lower() or 'amount' in col.lower():
                    spend_col = col
                    break
            if spend_col:
                metrics["total_spend"] = self.df[spend_col].sum()
            
            roas_col = None
            for col in self.df.columns:
                if 'roas' in col.lower():
                    roas_col = col
                    break
            if roas_col and self.df[roas_col].notna().any():
                metrics["avg_roas"] = self.df[roas_col].mean()
            
            revenue_col = None
            for col in self.df.columns:
                if 'conversion value' in col.lower() or 'revenue' in col.lower() or 'sales' in col.lower():
                    revenue_col = col
                    break
            if revenue_col:
                metrics["total_revenue"] = self.df[revenue_col].sum()
        
        # SEO metrics
        if self.domain == "SEO":
            url_col = None
            for col in self.df.columns:
                if 'url' in col.lower() or 'link' in col.lower():
                    url_col = col
                    break
            if url_col:
                metrics["total_urls"] = self.df[url_col].nunique() if url_col else len(self.df)
            
            task_col = None
            for col in self.df.columns:
                if 'task' in col.lower():
                    task_col = col
                    break
            if task_col:
                metrics["total_tasks"] = len(self.df[task_col].dropna())
            
            keyword_col = None
            for col in self.df.columns:
                if 'keyword' in col.lower() or 'search' in col.lower():
                    keyword_col = col
                    break
            if keyword_col:
                metrics["total_keywords"] = self.df[keyword_col].nunique() if keyword_col else len(self.df)
        
        return metrics
    
    def _build_marp_content(self, charts: List[Dict]) -> str:
        """Build the complete Marp Markdown content."""
        # Get file name for title
        file_name = self.csv_path.stem.replace('_', ' ').replace('-', ' ')
        
        # Get domain-appropriate metrics
        metrics = self._get_domain_metrics()
        
        content = f"""---
marp: true
theme: default
paginate: true
header: '**{self.domain} Report**'
footer: 'Generated with Strique.io'
style: |
  @import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700;800&display=swap');
  
  :root {{
    --bg-color: #ffffff;
    --text-color: #1A1A1A;
    --accent-color: #FF4500;
    --grid-gap: 2rem;
    /* Reserved space so main content never overlaps header/footer */
    --header-safe: 4.5rem;
    --footer-safe: 4.5rem;
    --content-side-padding: clamp(2rem, 5vw, 4rem);
  }}
  
  * {{
    margin: 0;
    padding: 0;
    box-sizing: border-box;
  }}
  
  /* Outer area: section = full slide (header + content zone + footer) */
  section {{
    font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;
    background: var(--bg-color);
    color: var(--text-color);
    font-size: clamp(14px, 2vw, 18px);
    line-height: 1.6;
    padding-top: var(--header-safe);
    padding-bottom: var(--footer-safe);
    padding-left: var(--content-side-padding);
    padding-right: var(--content-side-padding);
  }}
  
  /* Inner box: layout only, same look as outer (no shadow, same background) */
  section .slide-content {{
    background: var(--bg-color);
    padding: clamp(1.5rem, 4vw, 2.5rem);
    min-height: 1px;
  }}
  
  h1 {{
    font-size: clamp(2rem, 5vw, 4rem);
    font-weight: 800;
    color: var(--text-color);
    margin-bottom: clamp(1rem, 3vw, 2rem);
    letter-spacing: -0.02em;
  }}
  
  h2 {{
    font-size: clamp(1.5rem, 4vw, 2.5rem);
    font-weight: 700;
    color: var(--text-color);
    margin-bottom: clamp(0.75rem, 2vw, 1.5rem);
    letter-spacing: -0.01em;
  }}
  
  h3 {{
    font-size: clamp(1.25rem, 3vw, 1.75rem);
    font-weight: 600;
    color: var(--accent-color);
    margin-bottom: clamp(0.5rem, 1.5vw, 1rem);
  }}
  
  p {{
    font-size: clamp(1rem, 2vw, 1.25rem);
    line-height: 1.7;
    margin-bottom: clamp(0.75rem, 2vw, 1rem);
  }}
  
  .metric-grid {{
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
    gap: var(--grid-gap);
    margin: clamp(1.5rem, 4vw, 3rem) 0;
  }}
  
  .metric-card {{
    background: white;
    padding: clamp(1rem, 3vw, 2rem);
    border-radius: 12px;
    box-shadow: 0 2px 8px rgba(0,0,0,0.08);
    text-align: center;
    transition: transform 0.2s, box-shadow 0.2s;
    min-width: 0;
    overflow: hidden;
  }}
  
  .metric-card:hover {{
    transform: translateY(-4px);
    box-shadow: 0 4px 16px rgba(0,0,0,0.12);
  }}
  
  .metric-value {{
    font-size: clamp(1.75rem, 4vw, 3rem);
    font-weight: 800;
    color: var(--accent-color);
    margin-bottom: 0.5rem;
    word-wrap: break-word;
    overflow-wrap: break-word;
    max-width: 100%;
    overflow: hidden;
    text-overflow: ellipsis;
  }}
  
  .metric-label {{
    font-size: clamp(0.875rem, 2vw, 1rem);
    color: #666;
    font-weight: 500;
    text-transform: uppercase;
    letter-spacing: 0.05em;
  }}
  
  .insight-card {{
    background: white;
    padding: clamp(1.5rem, 4vw, 2.5rem);
    border-radius: 16px;
    box-shadow: 0 4px 12px rgba(0,0,0,0.1);
    margin-bottom: clamp(1rem, 3vw, 2rem);
    border-left: 4px solid var(--accent-color);
  }}
  
  .insight-section {{
    margin-bottom: clamp(1rem, 2.5vw, 1.5rem);
  }}
  
  .insight-section h4 {{
    font-size: clamp(0.875rem, 2vw, 1rem);
    font-weight: 600;
    text-transform: uppercase;
    letter-spacing: 0.1em;
    color: #666;
    margin-bottom: 0.5rem;
  }}
  
  .insight-section p {{
    font-size: clamp(1rem, 2vw, 1.25rem);
    color: var(--text-color);
  }}
  
  .action-highlight {{
    background: var(--accent-color);
    color: white;
    padding: 0.5rem 1rem;
    border-radius: 6px;
    font-weight: 600;
    display: inline-block;
    margin-top: 0.5rem;
  }}
  
  table {{
    width: 100%;
    border-collapse: collapse;
    margin: clamp(0.75rem, 2vw, 1.5rem) 0;
    background: white;
    border-radius: 12px;
    overflow: hidden;
    box-shadow: 0 2px 8px rgba(0,0,0,0.08);
    font-size: clamp(0.75rem, 1.5vw, 0.875rem);
  }}
  
  th {{
    background: var(--text-color);
    color: white;
    padding: clamp(0.5rem, 1.5vw, 0.75rem);
    text-align: left;
    font-weight: 600;
    font-size: clamp(0.75rem, 1.5vw, 0.875rem);
    text-transform: uppercase;
    letter-spacing: 0.03em;
  }}
  
  td {{
    padding: clamp(0.5rem, 1.5vw, 0.75rem);
    border-bottom: 1px solid #eee;
    font-size: clamp(0.75rem, 1.5vw, 0.875rem);
    word-wrap: break-word;
    overflow-wrap: break-word;
    max-width: 200px;
    line-height: 1.4;
  }}
  
  td:first-child {{
    max-width: 250px;
    font-weight: 500;
  }}
  
  tr:hover {{
    background: #f9f9f9;
  }}
  
  .chart-container {{
    margin: clamp(1.5rem, 4vw, 3rem) 0;
    background: white;
    padding: clamp(1rem, 3vw, 2rem);
    border-radius: 12px;
    box-shadow: 0 2px 8px rgba(0,0,0,0.08);
  }}
  
  .pie-chart-container {{
    margin: clamp(1.5rem, 4vw, 3rem) 0;
    background: white;
    padding: clamp(1.5rem, 3vw, 2.5rem);
    border-radius: 12px;
    box-shadow: 0 2px 8px rgba(0,0,0,0.08);
  }}
  
  .pie-chart-container h3 {{
    font-size: clamp(1.25rem, 3vw, 1.75rem);
    font-weight: 700;
    color: var(--text-color);
    margin-bottom: clamp(1rem, 2vw, 1.5rem);
    text-align: center;
  }}
  
  .pie-chart-wrapper {{
    display: flex;
    flex-direction: column;
    gap: 1rem;
  }}
  
  .pie-chart-visual {{
    display: flex;
    justify-content: center;
    align-items: center;
    min-height: 200px;
  }}
  
  .pie-chart-legend {{
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
    gap: clamp(0.75rem, 2vw, 1rem);
    margin-top: clamp(1rem, 2vw, 1.5rem);
  }}
  
  .pie-segment-item {{
    display: flex;
    align-items: center;
    gap: 0.75rem;
    padding: 0.75rem;
    background: #f9f9f9;
    border-radius: 8px;
    border-left: 4px solid var(--accent-color);
  }}
  
  .pie-color-indicator {{
    width: 20px;
    height: 20px;
    border-radius: 50%;
    flex-shrink: 0;
  }}
  
  .pie-label {{
    flex: 1;
    font-weight: 600;
    color: var(--text-color);
    font-size: clamp(0.875rem, 2vw, 1rem);
  }}
  
  .pie-value {{
    font-weight: 700;
    color: var(--accent-color);
    font-size: clamp(0.875rem, 2vw, 1rem);
    margin-left: auto;
    margin-right: 0.5rem;
  }}
  
  .pie-percentage {{
    font-weight: 600;
    color: #666;
    font-size: clamp(0.875rem, 2vw, 1rem);
    min-width: 50px;
    text-align: right;
  }}
  
  .chart-container table {{
    width: 100%;
    border-collapse: collapse;
    margin: 1rem 0;
    background: transparent;
  }}
  
  .chart-container td {{
    padding: 0.75rem 1rem;
    border-bottom: 1px solid #eee;
    font-size: 0.95rem;
    word-wrap: break-word;
    overflow-wrap: break-word;
  }}
  
  .chart-container td:first-child {{
    max-width: 250px;
    word-wrap: break-word;
    overflow-wrap: break-word;
  }}
  
  .chart-container td:nth-child(2) {{
    font-family: 'Courier New', monospace;
    color: var(--accent-color);
    font-size: 1.1rem;
    letter-spacing: 0.05em;
    width: 50%;
    overflow-x: auto;
    white-space: nowrap;
  }}
  
  .chart-container td:nth-child(3),
  .chart-container td:last-child {{
    text-align: right;
    font-weight: 700;
    color: var(--text-color);
    white-space: nowrap;
  }}
  
  .share-header {{
    position: fixed;
    top: 0;
    left: 0;
    right: 0;
    background: var(--text-color);
    color: white;
    padding: 1rem 2rem;
    display: flex;
    justify-content: space-between;
    align-items: center;
    z-index: 1000;
    box-shadow: 0 2px 8px rgba(0,0,0,0.1);
  }}
  
  .share-buttons {{
    display: flex;
    gap: 1rem;
  }}
  
  .share-button {{
    background: var(--accent-color);
    color: white;
    border: none;
    padding: 0.75rem 1.5rem;
    border-radius: 6px;
    font-weight: 600;
    cursor: pointer;
    font-size: 0.875rem;
    transition: background 0.2s;
  }}
  
  .share-button:hover {{
    background: #e63900;
  }}
  
  @media print {{
    .share-header {{
      display: none;
    }}
    
    section {{
      page-break-after: always;
    }}
  }}
  
  @media (max-width: 768px) {{
    .metric-grid {{
      grid-template-columns: 1fr;
    }}
    
    .share-header {{
      flex-direction: column;
      gap: 1rem;
      padding: 1rem;
    }}
    
    .share-buttons {{
      width: 100%;
      flex-direction: column;
    }}
    
    .share-button {{
      width: 100%;
    }}
  }}

---
<!-- _class: lead -->
<!-- _paginate: false -->

# {file_name}

## {self.domain} Performance Report

**Generated:** {datetime.now().strftime('%B %d, %Y')}

<div class="metric-grid">
  <div class="metric-card">
    <div class="metric-value">{metrics["total_items"]}</div>
    <div class="metric-label">{'Items' if self.domain == 'SEO' else 'Campaigns'}</div>
  </div>"""
        
        # Domain-appropriate metrics
        if self.domain == "SEO":
            if metrics["total_urls"]:
                content += f"""
  <div class="metric-card">
    <div class="metric-value">{metrics["total_urls"]}</div>
    <div class="metric-label">URLs</div>
  </div>"""
            if metrics["total_tasks"]:
                content += f"""
  <div class="metric-card">
    <div class="metric-value">{metrics["total_tasks"]}</div>
    <div class="metric-label">Tasks</div>
  </div>"""
            if metrics["total_keywords"]:
                content += f"""
  <div class="metric-card">
    <div class="metric-value">{metrics["total_keywords"]}</div>
    <div class="metric-label">Keywords</div>
  </div>"""
        elif self.has_financial_metrics:
            if metrics["total_spend"]:
                content += f"""
  <div class="metric-card">
    <div class="metric-value">₹{metrics["total_spend"]:,.0f}</div>
    <div class="metric-label">Total Spend</div>
  </div>"""
            if metrics["avg_roas"]:
                content += f"""
  <div class="metric-card">
    <div class="metric-value">{metrics["avg_roas"]:.2f}x</div>
    <div class="metric-label">Avg ROAS</div>
  </div>"""
        
        content += """
</div>

---
"""
        
        # Executive Summary Slide
        content += f"""
# Executive Summary

## Key Performance Overview

<div class="metric-grid">
  <div class="metric-card">
    <div class="metric-value">{metrics["total_items"]}</div>
    <div class="metric-label">Total {'Items' if self.domain == 'SEO' else 'Campaigns'}</div>
  </div>"""
        
        # Domain-appropriate metrics for executive summary
        if self.domain == "SEO":
            if metrics["total_urls"]:
                content += f"""
  <div class="metric-card">
    <div class="metric-value">{metrics["total_urls"]}</div>
    <div class="metric-label">Unique URLs</div>
  </div>"""
            if metrics["total_tasks"]:
                content += f"""
  <div class="metric-card">
    <div class="metric-value">{metrics["total_tasks"]}</div>
    <div class="metric-label">Total Tasks</div>
  </div>"""
            if metrics["total_keywords"]:
                content += f"""
  <div class="metric-card">
    <div class="metric-value">{metrics["total_keywords"]}</div>
    <div class="metric-label">Keywords Tracked</div>
  </div>"""
        elif self.has_financial_metrics:
            if metrics["total_spend"]:
                content += f"""
  <div class="metric-card">
    <div class="metric-value">₹{metrics["total_spend"]:,.0f}</div>
    <div class="metric-label">Total Investment</div>
  </div>"""
            if metrics["total_revenue"]:
                content += f"""
  <div class="metric-card">
    <div class="metric-value">₹{metrics["total_revenue"]:,.0f}</div>
    <div class="metric-label">Total Revenue</div>
  </div>"""
            if metrics["avg_roas"]:
                content += f"""
  <div class="metric-card">
    <div class="metric-value">{metrics["avg_roas"]:.2f}x</div>
    <div class="metric-label">Average ROAS</div>
  </div>"""
        
        content += """
</div>

---
"""
        
        # Chart slides
        for i, chart in enumerate(charts):
            chart_html = self._create_chart_js_code(chart["type"], chart["data"], chart["id"])
            
            # Domain-appropriate chart titles
            if "spend" in chart["id"]:
                chart_title = "Top Campaigns by Spend" if self.has_financial_metrics else "Top Items"
            elif "roas" in chart["id"]:
                chart_title = "Top Campaigns by ROAS"
            elif "urls" in chart["id"]:
                chart_title = "Top URLs by Task Count"
            elif "keywords" in chart["id"]:
                chart_title = "Top Keywords"
            elif "status" in chart["id"]:
                chart_title = "Distribution by Status" if self.domain == "SEO" else "Spend Distribution by Status"
            else:
                chart_title = "Performance Overview"
            
            content += f"""
# {chart_title}

{chart_html}

---
"""
        
        # Strategic Insights Slides
        for i, insight in enumerate(self.insights, 1):
            # Ensure insight has valid content
            if not insight or not isinstance(insight, dict):
                continue
            
            title = insight.get('title', 'Key Finding') or 'Key Finding'
            observation = insight.get('observation', 'N/A') or 'N/A'
            implication = insight.get('implication', 'N/A') or 'N/A'
            action = insight.get('action', 'N/A') or 'N/A'
            
            # Skip if all fields are empty or N/A
            if observation == 'N/A' and implication == 'N/A' and action == 'N/A':
                continue
            
            content += f"""
# Strategic Insight {i}

## {title}

<div class="insight-card">
  <div class="insight-section">
    <h4>📊 Observation</h4>
    <p>{observation}</p>
  </div>
  
  <div class="insight-section">
    <h4>💡 Implication</h4>
    <p>{implication}</p>
  </div>
  
  <div class="insight-section">
    <h4>🎯 Action</h4>
    <p>{action}</p>
    <span class="action-highlight">Recommended Action</span>
  </div>
</div>

---
"""
        
        # Top Performers Table - Domain-aware
        name_col = None
        for col in self.df.columns:
            col_lower = col.lower()
            if 'campaign' in col_lower or 'name' in col_lower or 'url' in col_lower or 'task' in col_lower or 'keyword' in col_lower:
                name_col = col
                break
        
        # Initialize financial columns
        spend_col = None
        roas_col = None
        if self.has_financial_metrics:
            for col in self.df.columns:
                col_lower = col.lower()
                if ('spent' in col_lower or 'cost' in col_lower or 'amount' in col_lower) and 'per' not in col_lower:
                    spend_col = col
                elif 'roas' in col_lower or ('roi' in col_lower and 'return' in col_lower):
                    roas_col = col
        
        if name_col:
            # Determine sort column and table title
            if self.has_financial_metrics and spend_col:
                sort_col = spend_col
                table_title = "Top Performing Campaigns"
            elif self.domain == "SEO":
                # For SEO, sort by count or status
                sort_col = None
                for col in self.df.columns:
                    if 'count' in col.lower() or 'total' in col.lower():
                        sort_col = col
                        break
                if not sort_col:
                    # Use first numeric column or just show all
                    numeric_cols = self.df.select_dtypes(include=['number']).columns
                    sort_col = numeric_cols[0] if len(numeric_cols) > 0 else None
                table_title = "Top Items" if not sort_col else "Top Performing Items"
            else:
                # Other domains - use first numeric column
                numeric_cols = self.df.select_dtypes(include=['number']).columns
                sort_col = numeric_cols[0] if len(numeric_cols) > 0 else None
                table_title = "Top Items"
            
            if sort_col:
                top_performers = self.df.nlargest(15, sort_col)  # Get more rows for pagination
            else:
                top_performers = self.df.head(15)  # Get more rows for pagination
            
            content += f"""
# {table_title}

<table>
  <thead>
    <tr>
      <th>{name_col.replace('_', ' ').title()}</th>"""
            
            # Add relevant columns based on domain
            display_cols = [name_col]
            
            if self.has_financial_metrics:
                if spend_col:
                    display_cols.append(spend_col)
                if roas_col:
                    display_cols.append(roas_col)
                
                # Add clicks if available
                clicks_col = None
                for col in self.df.columns:
                    if 'click' in col.lower() and 'ctr' not in col.lower() and 'cpc' not in col.lower():
                        clicks_col = col
                        break
                
                if clicks_col:
                    display_cols.append(clicks_col)
                
                # Add conversions if available
                conv_col = None
                for col in self.df.columns:
                    if 'purchase' in col.lower() or ('conversion' in col.lower() and 'value' not in col.lower()):
                        conv_col = col
                        break
                
                if conv_col:
                    display_cols.append(conv_col)
            elif self.domain == "SEO":
                # SEO columns: URL, keyword, task, status
                for col in self.df.columns:
                    col_lower = col.lower()
                    if col != name_col and (
                        'url' in col_lower or 'keyword' in col_lower or 
                        'task' in col_lower or 'status' in col_lower or
                        'ranking' in col_lower or 'position' in col_lower
                    ):
                        if col not in display_cols:
                            display_cols.append(col)
                            if len(display_cols) >= 5:  # Limit columns
                                break
            else:
                # Other domains - show first few numeric/text columns
                for col in self.df.columns:
                    if col != name_col and len(display_cols) < 4:
                        display_cols.append(col)
                
            for col in display_cols[1:]:
                col_display = col.replace('_', ' ').title()
                content += f"\n      <th>{col_display}</th>"
            
            content += """
    </tr>
  </thead>
  <tbody>"""
            
            # Paginate table rows - max 5 rows per slide to prevent overflow
            rows_per_slide = 5
            all_rows = list(top_performers.iterrows())
            total_rows = len(all_rows)
            
            # Process rows in chunks
            for slide_num in range(0, total_rows, rows_per_slide):
                slide_rows = all_rows[slide_num:slide_num + rows_per_slide]
                
                # If this is not the first slide, start a new table with header
                if slide_num > 0:
                    content += f"""
# {table_title} (Continued)

<table>
  <thead>
    <tr>
      <th>{name_col.replace('_', ' ').title()}</th>"""
                    for col in display_cols[1:]:
                        col_display = col.replace('_', ' ').title()
                        content += f"\n      <th>{col_display}</th>"
                    content += """
    </tr>
  </thead>
  <tbody>"""
                
                # Add rows for this slide
                for _, row in slide_rows:
                    content += f"\n    <tr>"
                    campaign_name = str(row[name_col]) if not pd.isna(row[name_col]) else "N/A"
                    content += f"\n      <td><strong>{campaign_name}</strong></td>"
                    for col in display_cols[1:]:
                        val = row[col]
                        if pd.isna(val):
                            val = "N/A"
                        elif isinstance(val, (int, float)):
                            if self.has_financial_metrics and ('spent' in col.lower() or 'cost' in col.lower() or 'amount' in col.lower()):
                                val = f"₹{val:,.0f}"
                            elif isinstance(val, float):
                                val = f"{val:.2f}"
                            else:
                                val = f"{val:,}"
                        content += f"\n      <td>{val}</td>"
                    content += "\n    </tr>"
                
                # Close table for this slide
                content += """
  </tbody>
</table>

---
"""
        
        # Final slide
        content += """
<!-- _class: lead -->
<!-- _paginate: false -->

# Thank You

## Questions & Discussion

**Report Generated with Strique.io**

*Adaptive Intelligence • Swiss Design • Strategic Insights*

"""
        
        # Wrap each slide's content in inner box so it never overlaps header/footer
        parts = content.split("\n---\n")
        if len(parts) > 1:
            wrapped = [parts[0]]  # frontmatter
            for slide_body in parts[1:]:
                slide_body = slide_body.strip()
                if slide_body:
                    wrapped.append('<div class="slide-content">\n\n' + slide_body + "\n\n</div>")
                else:
                    # Skip empty parts to prevent blank slides
                    continue
            content = "\n---\n".join(wrapped)
        
        # Prevent blank slide: strip any trailing slide separator
        content = content.rstrip()
        for suffix in ("\n---\n", "\n---", "\n\n---"):
            if content.endswith(suffix):
                content = content[:-len(suffix)].rstrip()
                break
        
        return content


def _load_env_file():
    """Load environment variables from .env file if it exists."""
    env_file = Path(".env")
    if env_file.exists():
        with open(env_file, 'r') as f:
            for line in f:
                line = line.strip()
                if line and not line.startswith('#') and '=' in line:
                    key, value = line.split('=', 1)
                    os.environ[key.strip()] = value.strip()


def main():
    """Main entry point."""
    import argparse
    
    # Load .env file if it exists
    _load_env_file()
    
    parser = argparse.ArgumentParser(
        description="Universal Adaptive Slide Generator - Convert CSV to Marp presentations"
    )
    parser.add_argument(
        "csv_file",
        nargs="?",
        default=None,
        help="Path to CSV/Excel file (or will auto-detect in current directory)"
    )
    parser.add_argument(
        "-o", "--output",
        default="presentation.md",
        help="Output Markdown file path (default: presentation.md)"
    )
    parser.add_argument(
        "--api-key",
        help="OpenAI API key (or set OPENAI_API_KEY env var)"
    )
    
    args = parser.parse_args()
    
    # Get API key - check args, env var, or prompt interactively
    api_key = args.api_key or os.getenv("OPENAI_API_KEY")
    if not api_key:
        print("\n🔑 OpenAI API Key Required")
        print("=" * 60)
        print("The script needs your OpenAI API key to generate insights.")
        print("You can get one at: https://platform.openai.com/api-keys")
        print("\n💡 Terminal Paste Tips:")
        print("   - Cmd+V (standard paste)")
        print("   - Right-click → Paste")
        print("   - Edit menu → Paste")
        print("   - Shift+Insert (alternative)")
        print("=" * 60)
        api_key = input("\nEnter your OpenAI API key: ").strip()
        
        if not api_key:
            print("❌ API key is required. Exiting.")
            sys.exit(1)
        
        if not api_key.startswith("sk-"):
            print("⚠️  Warning: API keys usually start with 'sk-'. Please verify.")
            confirm = input("Continue anyway? (y/n): ").strip().lower()
            if confirm != 'y':
                sys.exit(1)
    
    # Auto-detect CSV if not provided
    csv_file = args.csv_file
    if not csv_file:
        csv_files = list(Path(".").glob("*.csv")) + list(Path(".").glob("*.xlsx")) + list(Path(".").glob("*.xls"))
        if csv_files:
            csv_file = str(csv_files[0])
            print(f"\n📁 Auto-detected CSV file: {csv_file}")
        else:
            print("❌ No CSV/Excel file found. Please specify a file.")
            sys.exit(1)
    
    if not Path(csv_file).exists():
        print(f"❌ File not found: {csv_file}")
        sys.exit(1)
    
    try:
        generator = AdaptiveSlideGenerator(csv_file, api_key=api_key)
        output_path = generator.generate_marp_presentation(args.output)
        
        print("\n" + "="*60)
        print("✅ SUCCESS!")
        print("="*60)
        print(f"\n📄 Presentation generated: {output_path}")
        print("\n📖 Next Steps:")
        print("1. Install Marp extension in VS Code/Cursor")
        print("2. Open the .md file and use 'Marp: Preview' command")
        print("3. Export to PDF/PPTX using 'Marp: Export' command")
        print("\n💡 Tip: The presentation includes interactive Chart.js visualizations")
        print("   and is fully responsive for mobile and desktop viewing.")
        
    except Exception as e:
        print(f"❌ Error: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()
