#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import json
import re
from docx import Document
import PyPDF2
from pathlib import Path
import arabic_reshaper
from bidi.algorithm import get_display

def extract_docx_content(file_path):
    """Extract text content from DOCX file"""
    doc = Document(file_path)
    content = []
    for paragraph in doc.paragraphs:
        if paragraph.text.strip():
            content.append(paragraph.text.strip())
    
    # Also extract from tables if any
    for table in doc.tables:
        for row in table.rows:
            row_data = []
            for cell in row.cells:
                if cell.text.strip():
                    row_data.append(cell.text.strip())
            if row_data:
                content.append(' | '.join(row_data))
    
    return '\n'.join(content)

def extract_pdf_content(file_path):
    """Extract text content from PDF file"""
    content = []
    try:
        with open(file_path, 'rb') as file:
            pdf_reader = PyPDF2.PdfReader(file)
            for page_num in range(len(pdf_reader.pages)):
                page = pdf_reader.pages[page_num]
                text = page.extract_text()
                if text.strip():
                    content.append(text.strip())
    except Exception as e:
        print(f"Error reading PDF {file_path}: {e}")
    
    return '\n'.join(content)

def parse_nutrition_content(content):
    """Parse nutrition science content into structured format"""
    sections = {
        "meal_planning_principles": [],
        "food_groups": {},
        "portion_sizes": {},
        "nutritional_guidelines": [],
        "meal_timing": {},
        "special_diets": {}
    }
    
    # Parse different sections based on common patterns in Arabic nutrition books
    lines = content.split('\n')
    current_section = None
    
    for line in lines:
        line = line.strip()
        if not line:
            continue
            
        # Detect food groups (المجموعات الغذائية)
        if 'المجموعات الغذائية' in line or 'مجموعة' in line:
            current_section = 'food_groups'
        # Detect portion sizes (الحصص الغذائية)
        elif 'الحصص' in line or 'حجم الحصة' in line:
            current_section = 'portion_sizes'
        # Detect meal timing (توقيت الوجبات)
        elif 'توقيت' in line or 'الوجبات' in line:
            current_section = 'meal_timing'
        # Detect nutritional guidelines
        elif 'السعرات' in line or 'البروتين' in line or 'الدهون' in line:
            current_section = 'nutritional_guidelines'
            
        # Add content to appropriate section
        if current_section == 'food_groups':
            if 'مجموعة' in line:
                group_name = line.split('مجموعة')[-1].strip()
                sections['food_groups'][group_name] = []
            elif sections['food_groups']:
                last_group = list(sections['food_groups'].keys())[-1]
                sections['food_groups'][last_group].append(line)
        elif current_section == 'portion_sizes':
            sections['portion_sizes'][line] = line
        elif current_section == 'nutritional_guidelines':
            sections['nutritional_guidelines'].append(line)
        elif current_section == 'meal_timing':
            sections['meal_timing'][line] = line
    
    return sections

def parse_recipe(text_block):
    """Parse a single recipe from text"""
    recipe = {
        "name": "",
        "name_ar": "",
        "category": "",
        "servings": 1,
        "prep_time": "",
        "cook_time": "",
        "ingredients": [],
        "instructions": [],
        "nutritional_info": {
            "calories": 0,
            "protein": 0,
            "carbs": 0,
            "fat": 0,
            "fiber": 0
        },
        "alternatives": [],
        "tags": []
    }
    
    lines = text_block.split('\n')
    current_section = None
    
    for line in lines:
        line = line.strip()
        if not line:
            continue
            
        # Recipe name (usually first non-empty line or after وصفة)
        if 'وصفة' in line or (not recipe['name_ar'] and not any(keyword in line for keyword in ['المقادير', 'المكونات', 'الطريقة'])):
            recipe['name_ar'] = line.replace('وصفة', '').strip()
            recipe['name'] = line.replace('وصفة', '').strip()  # Will be translated later if needed
            
        # Ingredients section
        elif 'المقادير' in line or 'المكونات' in line:
            current_section = 'ingredients'
        # Instructions section
        elif 'الطريقة' in line or 'طريقة التحضير' in line:
            current_section = 'instructions'
        # Nutritional info
        elif 'السعرات' in line or 'القيمة الغذائية' in line:
            current_section = 'nutrition'
        # Servings
        elif 'الحصص' in line or 'عدد الأشخاص' in line:
            match = re.search(r'\d+', line)
            if match:
                recipe['servings'] = int(match.group())
        # Time
        elif 'وقت التحضير' in line:
            recipe['prep_time'] = line.split(':')[-1].strip() if ':' in line else line
        elif 'وقت الطهي' in line:
            recipe['cook_time'] = line.split(':')[-1].strip() if ':' in line else line
            
        # Add to appropriate section
        elif current_section == 'ingredients' and line:
            # Parse ingredient with amount
            ingredient = {"item": line, "amount": "", "unit": "", "alternatives": []}
            # Try to extract amount and unit
            match = re.search(r'(\d+[\d\s/]*)\s*(\S+)', line)
            if match:
                ingredient['amount'] = match.group(1)
                ingredient['unit'] = match.group(2)
            recipe['ingredients'].append(ingredient)
            
        elif current_section == 'instructions' and line:
            # Clean and add instruction step
            if re.match(r'^\d+[\.\-\)]', line):
                recipe['instructions'].append(line)
            elif recipe['instructions'] and not re.match(r'^\d+', line):
                recipe['instructions'][-1] += ' ' + line
            else:
                recipe['instructions'].append(line)
                
        elif current_section == 'nutrition' and line:
            # Extract nutritional values
            if 'سعر' in line or 'كالوري' in line:
                match = re.search(r'\d+', line)
                if match:
                    recipe['nutritional_info']['calories'] = int(match.group())
            elif 'بروتين' in line:
                match = re.search(r'\d+', line)
                if match:
                    recipe['nutritional_info']['protein'] = int(match.group())
            elif 'كربوهيدرات' in line or 'نشويات' in line:
                match = re.search(r'\d+', line)
                if match:
                    recipe['nutritional_info']['carbs'] = int(match.group())
            elif 'دهون' in line:
                match = re.search(r'\d+', line)
                if match:
                    recipe['nutritional_info']['fat'] = int(match.group())
            elif 'ألياف' in line:
                match = re.search(r'\d+', line)
                if match:
                    recipe['nutritional_info']['fiber'] = int(match.group())
    
    return recipe

def extract_recipes_from_content(content, category):
    """Extract all recipes from content"""
    recipes = []
    
    # Split content into potential recipe blocks
    # Recipes usually start with وصفة or a recipe name
    recipe_blocks = re.split(r'(?=وصفة\s+\d+|وصفة:|^[^\n]{3,50}$)', content, flags=re.MULTILINE)
    
    for block in recipe_blocks:
        if len(block.strip()) > 50:  # Minimum content for a valid recipe
            recipe = parse_recipe(block)
            if recipe['name_ar'] and (recipe['ingredients'] or recipe['instructions']):
                recipe['category'] = category
                # Add relevant tags based on category
                if 'كيتو' in category:
                    recipe['tags'] = ['keto', 'low-carb', 'high-fat']
                elif 'البحر' in category:
                    recipe['tags'] = ['mediterranean', 'healthy', 'balanced']
                elif 'منخفض' in category:
                    recipe['tags'] = ['low-carb', 'diabetic-friendly']
                elif 'حلو' in category:
                    recipe['tags'] = ['dessert', 'sweet', 'treats']
                
                recipes.append(recipe)
    
    return recipes

def create_meal_plan_generator(nutrition_data, all_recipes):
    """Create structured meal plan generator JSON"""
    meal_plan_generator = {
        "version": "1.0",
        "diet_types": {
            "keto": {
                "name": "نظام الكيتو",
                "name_en": "Keto Diet",
                "description": "نظام غذائي منخفض الكربوهيدرات وعالي الدهون",
                "macros": {
                    "carbs_percentage": 5,
                    "protein_percentage": 20,
                    "fat_percentage": 75
                },
                "meal_structure": {
                    "breakfast": {
                        "calories_percentage": 25,
                        "options": [],
                        "alternatives_count": 3
                    },
                    "lunch": {
                        "calories_percentage": 35,
                        "options": [],
                        "alternatives_count": 3
                    },
                    "dinner": {
                        "calories_percentage": 30,
                        "options": [],
                        "alternatives_count": 3
                    },
                    "snacks": {
                        "calories_percentage": 10,
                        "options": [],
                        "alternatives_count": 2
                    }
                }
            },
            "mediterranean": {
                "name": "حمية البحر الأبيض المتوسط",
                "name_en": "Mediterranean Diet",
                "description": "نظام غذائي متوازن غني بالخضروات والفواكه وزيت الزيتون",
                "macros": {
                    "carbs_percentage": 45,
                    "protein_percentage": 20,
                    "fat_percentage": 35
                },
                "meal_structure": {
                    "breakfast": {
                        "calories_percentage": 25,
                        "options": [],
                        "alternatives_count": 3
                    },
                    "lunch": {
                        "calories_percentage": 35,
                        "options": [],
                        "alternatives_count": 3
                    },
                    "dinner": {
                        "calories_percentage": 30,
                        "options": [],
                        "alternatives_count": 3
                    },
                    "snacks": {
                        "calories_percentage": 10,
                        "options": [],
                        "alternatives_count": 2
                    }
                }
            },
            "low_carb": {
                "name": "نظام منخفض الكربوهيدرات",
                "name_en": "Low Carb Diet",
                "description": "نظام غذائي يحد من الكربوهيدرات مع التركيز على البروتينات والدهون الصحية",
                "macros": {
                    "carbs_percentage": 25,
                    "protein_percentage": 35,
                    "fat_percentage": 40
                },
                "meal_structure": {
                    "breakfast": {
                        "calories_percentage": 25,
                        "options": [],
                        "alternatives_count": 3
                    },
                    "lunch": {
                        "calories_percentage": 35,
                        "options": [],
                        "alternatives_count": 3
                    },
                    "dinner": {
                        "calories_percentage": 30,
                        "options": [],
                        "alternatives_count": 3
                    },
                    "snacks": {
                        "calories_percentage": 10,
                        "options": [],
                        "alternatives_count": 2
                    }
                }
            }
        },
        "calorie_targets": [1200, 1500, 1800, 2000, 2500, 3000],
        "meal_timing": {
            "breakfast": "6:00 AM - 9:00 AM",
            "morning_snack": "10:00 AM - 11:00 AM",
            "lunch": "12:00 PM - 2:00 PM",
            "afternoon_snack": "3:00 PM - 4:00 PM",
            "dinner": "6:00 PM - 8:00 PM",
            "evening_snack": "9:00 PM - 10:00 PM"
        },
        "portion_guide": nutrition_data.get('portion_sizes', {}),
        "food_groups": nutrition_data.get('food_groups', {}),
        "week_plan_template": {
            "days": ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"],
            "meals_per_day": {
                "breakfast": {
                    "main_dish": "",
                    "sides": [],
                    "beverage": "",
                    "alternatives": []
                },
                "lunch": {
                    "main_dish": "",
                    "sides": [],
                    "beverage": "",
                    "alternatives": []
                },
                "dinner": {
                    "main_dish": "",
                    "sides": [],
                    "beverage": "",
                    "alternatives": []
                },
                "snacks": {
                    "morning": "",
                    "afternoon": "",
                    "evening": "",
                    "alternatives": []
                }
            }
        }
    }
    
    # Categorize recipes by diet type and meal type
    for recipe in all_recipes:
        # Determine meal type based on recipe characteristics
        meal_type = categorize_meal_type(recipe)
        
        # Add to appropriate diet types
        if 'keto' in recipe.get('tags', []):
            meal_option = create_meal_option(recipe)
            meal_plan_generator['diet_types']['keto']['meal_structure'][meal_type]['options'].append(meal_option)
            
        if 'mediterranean' in recipe.get('tags', []):
            meal_option = create_meal_option(recipe)
            meal_plan_generator['diet_types']['mediterranean']['meal_structure'][meal_type]['options'].append(meal_option)
            
        if 'low-carb' in recipe.get('tags', []):
            meal_option = create_meal_option(recipe)
            meal_plan_generator['diet_types']['low_carb']['meal_structure'][meal_type]['options'].append(meal_option)
    
    return meal_plan_generator

def categorize_meal_type(recipe):
    """Categorize recipe into meal type based on ingredients and name"""
    name = recipe.get('name_ar', '').lower()
    
    # Breakfast items
    if any(word in name for word in ['فطور', 'بيض', 'شوفان', 'زبادي', 'خبز', 'جبن']):
        return 'breakfast'
    # Dinner/Lunch main dishes
    elif any(word in name for word in ['دجاج', 'لحم', 'سمك', 'أرز', 'معكرونة', 'شوربة']):
        if 'عشاء' in name:
            return 'dinner'
        return 'lunch'
    # Snacks
    elif any(word in name for word in ['مكسرات', 'فواكه', 'عصير', 'سموثي']) or recipe.get('servings', 1) == 1:
        return 'snacks'
    # Default to lunch for main dishes
    elif recipe.get('nutritional_info', {}).get('calories', 0) > 300:
        return 'lunch'
    else:
        return 'snacks'

def create_meal_option(recipe):
    """Create a meal option from a recipe"""
    return {
        "recipe_id": recipe.get('name_ar', '').replace(' ', '_'),
        "name": recipe.get('name_ar', ''),
        "name_en": recipe.get('name', ''),
        "calories": recipe.get('nutritional_info', {}).get('calories', 0),
        "protein": recipe.get('nutritional_info', {}).get('protein', 0),
        "carbs": recipe.get('nutritional_info', {}).get('carbs', 0),
        "fat": recipe.get('nutritional_info', {}).get('fat', 0),
        "preparation_time": recipe.get('prep_time', ''),
        "servings": recipe.get('servings', 1),
        "ingredients_summary": [ing.get('item', '') for ing in recipe.get('ingredients', [])[:5]],
        "alternatives": recipe.get('alternatives', [])
    }

def main():
    """Main function to process all documents"""
    print("Starting nutrition data extraction...")
    
    # Extract nutrition science content
    nutrition_content = ""
    docx_files = [
        'doctorhealthy1/كتاب تسهيل علم الغذاء 2_compressed.docx',
        'doctorhealthy1/تسهيل_علم_الغذاء_compressed.docx'
    ]
    
    for file_path in docx_files:
        if Path(file_path).exists():
            print(f"Extracting from {file_path}...")
            content = extract_docx_content(file_path)
            nutrition_content += content + "\n\n"
    
    # Parse nutrition content
    nutrition_data = parse_nutrition_content(nutrition_content)
    
    # Extract recipes from PDF files
    all_recipes = []
    recipe_files = {
        'وصفات حمية البحر الأبيض المتوسط_compressed.pdf': 'mediterranean',
        'وصفات نظام الكيتو_compressed.pdf': 'keto',
        'وصفات لنظام منخفض الكربوهيدرات_compressed.pdf': 'low-carb',
        'وصفات الحلو_compressed.pdf': 'desserts'
    }
    
    for file_name, category in recipe_files.items():
        if Path(file_name).exists():
            print(f"Extracting recipes from {file_name}...")
            content = extract_pdf_content(file_name)
            recipes = extract_recipes_from_content(content, category)
            all_recipes.extend(recipes)
            print(f"  Found {len(recipes)} recipes")
    
    # Create meal plan generator JSON
    print("Creating meal plan generator JSON...")
    meal_plan_generator = create_meal_plan_generator(nutrition_data, all_recipes)
    
    # Save meal plan generator
    with open('meal_plan_generator.json', 'w', encoding='utf-8') as f:
        json.dump(meal_plan_generator, f, ensure_ascii=False, indent=2)
    print("Saved meal_plan_generator.json")
    
    # Create recipes API JSON
    print("Creating recipes API JSON...")
    recipes_api = {
        "version": "1.0",
        "total_recipes": len(all_recipes),
        "categories": {
            "mediterranean": [],
            "keto": [],
            "low-carb": [],
            "desserts": []
        },
        "recipes": all_recipes
    }
    
    # Organize recipes by category
    for recipe in all_recipes:
        category = recipe.get('category', '')
        if category in recipes_api['categories']:
            recipes_api['categories'][category].append({
                "id": recipe.get('name_ar', '').replace(' ', '_'),
                "name": recipe.get('name_ar', ''),
                "calories": recipe.get('nutritional_info', {}).get('calories', 0)
            })
    
    # Save recipes API
    with open('recipes_api.json', 'w', encoding='utf-8') as f:
        json.dump(recipes_api, f, ensure_ascii=False, indent=2)
    print("Saved recipes_api.json")
    
    print(f"\nExtraction complete!")
    print(f"Total recipes extracted: {len(all_recipes)}")
    print(f"Nutrition sections parsed: {len(nutrition_data)}")
    
    # Create a summary
    summary = {
        "extraction_summary": {
            "total_recipes": len(all_recipes),
            "categories": {cat: len(recipes) for cat, recipes in recipes_api['categories'].items()},
            "nutrition_sections": list(nutrition_data.keys()),
            "files_processed": len(docx_files) + len(recipe_files)
        }
    }
    
    with open('extraction_summary.json', 'w', encoding='utf-8') as f:
        json.dump(summary, f, ensure_ascii=False, indent=2)
    print("Saved extraction_summary.json")

if __name__ == "__main__":
    main()
