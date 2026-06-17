import json
import pandas as pd
import numpy as np

def generate_excel_data():
    """Generates a sample Excel workbook with sales and employee data."""
    np.random.seed(42)
    n_rows = 100

    sales_data = pd.DataFrame({
        'Product': np.random.choice(['Laptop', 'Smartphone', 'Tablet', 'Monitor', 'Keyboard'], n_rows),
        'Region': np.random.choice(['North', 'East', 'South', 'West'], n_rows),
        'Units Sold': np.random.randint(10, 100, n_rows),
        'Revenue': np.random.uniform(100.0, 2000.0, n_rows),
        'Profit Margin': np.random.uniform(0.05, 0.40, n_rows),
        'Customer Rating': np.random.choice([1, 2, 3, 4, 5], n_rows, p=[0.05, 0.1, 0.2, 0.45, 0.2])
    })

    employee_data = pd.DataFrame({
        'Department': np.random.choice(['HR', 'Engineering', 'Marketing', 'Sales', 'Finance'], 50),
        'Years of Experience': np.random.randint(1, 15, 50),
        'Monthly Salary': np.random.uniform(3000.0, 12000.0, 50),
        'Performance Score': np.random.choice(['Low', 'Medium', 'High', 'Excellent'], 50, p=[0.1, 0.4, 0.3, 0.2])
    })

    output_path = 'sample_data.xlsx'
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        sales_data.to_excel(writer, sheet_name='Sales Performance', index=False)
        employee_data.to_excel(writer, sheet_name='Employee Directory', index=False)

    print(f"Sample Excel file generated: {output_path}")

def generate_json_data():
    """Generates a sample JSON file containing Human and AI text samples."""
    # We provide a set of diverse, characteristic paragraphs.
    human_texts = [
        "Honestly, I've always loved gardening. It's not just about planting seeds and waiting for them to grow; it's about the dirt under your fingernails, the smell of wet earth after a sudden summer shower, and that quiet joy when you spot the first tiny green shoot breaking through. I remember my grandmother teaching me how to prune roses in her backyard. She'd talk to the bushes like they were old friends, and honestly, now I do the exact same thing.",
        "We went to that new Italian joint downtown last night. The service was pretty slow, and they actually got my order wrong at first, but the lasagna was incredible. Seriously, it tasted like it was made from scratch by someone's nonna. The atmosphere was loud and cramped, but in a cozy way that makes you want to stay for hours drinking cheap red wine. Definitely going back, despite the wait.",
        "It's funny how we spend so much time planning for the future, yet the moments that define us are almost always unexpected. I was running to catch the subway last week, slipped on a patch of ice, and dropped my folder. Papers flew everywhere. A complete stranger helped me gather them, we started talking, and we ended up grabbing coffee. We've been talking every day since. Life is weird like that.",
        "I can't stand the new office layout. Open-plan offices are supposed to 'foster collaboration,' but they really just foster headaches. You can hear every single phone call, every keyboard click, and someone is always heating up leftovers that smell weird. I find myself wearing noise-canceling headphones all day, which defeats the whole purpose of being in the same room. I miss having an actual door.",
        "Hiking up Mount Rainier was one of the hardest things I've done in years. My legs were burning, my boots were rubbing a blister on my left heel, and at about the halfway mark, I wanted to turn around. But when we finally got above the tree line and saw the clouds rolling in below us, it felt like standing on the edge of the world. It makes you realize how small your daily worries really are."
    ]

    ai_texts = [
        "Gardening is a therapeutic activity that offers numerous physical and mental health benefits. Engaging in soil cultivation encourages mindfulness and reduces stress hormones. Furthermore, observing the growth cycle of flora provides individuals with a profound sense of accomplishment. Research suggests that soil microbes, such as Mycobacterium vaccae, may play a role in elevating mood, making outdoor horticulture a highly recommended practice for overall well-being.",
        "The newly opened Italian dining establishment in the downtown district offers an authentic culinary experience. Although service latency was observed during peak dining hours, the quality of the gastronomy remained exceptionally high. The lasagna, in particular, demonstrated traditional preparation methods and rich flavor profiles. The rustic interior design, while compact, successfully fosters an intimate and welcoming atmosphere for patrons.",
        "Human life is often characterized by a tension between meticulous planning and serendipitous occurrences. While individuals strive to establish predictable trajectories, critical life events frequently arise from chance encounters. For instance, a minor accident in public transit can serve as the catalyst for establishing significant social connections. These non-linear dynamics highlight the inherent unpredictability and complexity of human existence.",
        "The contemporary open-plan office layout is designed to enhance organizational communication and collaborative workflows. However, empirical studies indicate that such environments often lead to increased acoustic distractions and reduced individual concentration. The lack of acoustic privacy frequently prompts employees to utilize noise-canceling technology, paradoxically leading to self-isolation. Balancing collaborative spaces with quiet zones is crucial for optimizing productivity.",
        "Ascending Mount Rainier presents a rigorous physical challenge that demands substantial endurance. Hikers frequently encounter steep gradients and physiological fatigue during the ascent. Nevertheless, reaching the subalpine zone offers panoramic vistas that justify the physical exertion. From a psychological perspective, overcoming such physical challenges can enhance self-efficacy and provide a broader perspective on personal adversity."
    ]

    data = {
        "original": human_texts,
        "sampled": ai_texts
    }

    output_path = 'sample_text_data.json'
    with open(output_path, 'w', encoding='utf-8') as f:
        json.dump(data, f, indent=4)

    print(f"Sample JSON file generated: {output_path}")

if __name__ == '__main__':
    generate_excel_data()
    generate_json_data()
