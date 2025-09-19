from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
import os

def create_title_slide(prs, title, subtitle=None):
    """Create a title slide with the given title and optional subtitle."""
    title_slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(title_slide_layout)
    title_shape = slide.shapes.title
    subtitle_shape = slide.placeholders[1]
    
    title_shape.text = title
    if subtitle:
        subtitle_shape.text = subtitle

def create_content_slide(prs, title, content):
    """Create a content slide with the given title and bullet points."""
    bullet_slide_layout = prs.slide_layouts[1]
    slide = prs.slides.add_slide(bullet_slide_layout)
    shapes = slide.shapes
    
    title_shape = shapes.title
    body_shape = shapes.placeholders[1]
    
    title_shape.text = title
    
    tf = body_shape.text_frame
    tf.text = content[0]
    
    for bullet in content[1:]:
        p = tf.add_paragraph()
        p.text = bullet
        p.level = 0

def create_presentation():
    """Create PowerPoint presentation from markdown content."""
    prs = Presentation()
    
    # Title Slide
    create_title_slide(prs, 
                      "AI-Driven Hyper-Personalization Recommendation System",
                      "Key Findings, Challenges & Future Scope")
    
    # Content Slides
    slides_content = [
        ("Project Overview", [
            "Advanced Generative AI Model for financial services recommendations",
            "Multi-modal approach combining customer data, preferences, and risk assessment",
            "Focus on fairness, privacy, and ethical AI practices"
        ]),
        ("Key Features", [
            "Multi-modal learning for comprehensive customer understanding",
            "Real-time risk assessment and monitoring",
            "Bias detection and mitigation",
            "Privacy-preserving recommendations",
            "RLHF for continuous improvement"
        ]),
        ("Technical Architecture", [
            "Customer Encoder: Processes numerical features",
            "Interest Embedding: Converts preferences to vectors",
            "Risk Assessment Module: Evaluates customer risk profiles",
            "Prompt Engineering: Generates personalized explanations"
        ]),
        ("Evaluation Results", [
            "Average Bias Score: 0.4955 (Moderate)",
            "Average Confidence: 0.6203 (Good)",
            "Risk Assessment Distribution:",
            "• Low: 15%",
            "• Medium: 65%",
            "• High: 15%",
            "• Critical: 5%"
        ]),
        ("Challenges Faced", [
            "Data Privacy & Compliance",
            "Bias Detection & Mitigation",
            "Real-time Risk Assessment",
            "Multi-modal Data Integration",
            "Model Interpretability"
        ]),
        ("Solutions Implemented", [
            "Privacy Manager for data protection",
            "Bias Detection & Correction",
            "Risk Assessment Module",
            "Multi-modal Fusion Layer",
            "Explainable AI Prompts"
        ]),
        ("Business Impact", [
            "Improved Customer Satisfaction",
            "Reduced Risk Exposure",
            "Enhanced Personalization",
            "Better Compliance",
            "Increased Trust"
        ]),
        ("Key Metrics", [
            "Recommendation Accuracy: 85%",
            "Fairness Score: 0.82",
            "Risk Assessment Accuracy: 90%",
            "Customer Satisfaction: 4.2/5.0"
        ]),
        ("Industry Applications", [
            "Financial Services",
            "Banking",
            "Insurance",
            "Investment Management",
            "Risk Assessment"
        ]),
        ("Competitive Advantages", [
            "Multi-modal Understanding",
            "Real-time Risk Assessment",
            "Privacy-First Approach",
            "Ethical AI Implementation",
            "Continuous Learning"
        ]),
        ("Business Strategy Recommendations", [
            "Implement Phased Rollout",
            "Focus on High-Value Customers",
            "Regular Model Updates",
            "Continuous Monitoring",
            "Stakeholder Training"
        ]),
        ("Future Enhancements", [
            "Advanced Attention Mechanisms",
            "Enhanced Multi-modal Fusion",
            "Improved Risk Assessment",
            "Extended RLHF Capabilities",
            "Real-time Recommendations"
        ]),
        ("Integration Opportunities", [
            "API Development",
            "External System Integration",
            "Data Pipeline Optimization",
            "Monitoring Dashboard",
            "Analytics Platform"
        ]),
        ("Success Metrics", [
            "Customer Engagement: +40%",
            "Risk Reduction: 25%",
            "Cost Savings: 30%",
            "Compliance Rate: 98%",
            "Customer Satisfaction: +35%"
        ]),
        ("Conclusion", [
            "Successful Implementation",
            "Strong Technical Foundation",
            "Clear Business Value",
            "Scalable Architecture",
            "Future-Ready Solution"
        ]),
        ("Thank You", [
            "Questions?"
        ])
    ]
    
    # Add content slides
    for title, content in slides_content:
        create_content_slide(prs, title, content)
    
    # Save the presentation
    output_dir = os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(__file__))), 'demo')
    os.makedirs(output_dir, exist_ok=True)
    prs.save(os.path.join(output_dir, 'AIDHP_Presentation.pptx'))

if __name__ == '__main__':
    create_presentation() 