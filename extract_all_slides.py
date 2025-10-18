import os
import sys
import re
from pathlib import Path
from pptx import Presentation
from PIL import Image, ImageDraw, ImageFont
import io

def build_filename(prefix: str, slide_index: int, image_index: int, suffix: str = "png") -> str:
    safe_prefix = re.sub(r"[^a-zA-Z0-9_-]", "_", prefix.strip()) or "slide"
    return f"{safe_prefix}_slide{slide_index}_img{image_index}.{suffix}"

def create_text_slide_image(slide_texts, slide_number, output_path, width=1920, height=1080):
    """Create an image representation of a text-based slide"""
    try:
        # Create a white background image
        img = Image.new('RGB', (width, height), color='white')
        draw = ImageDraw.Draw(img)
        
        # Try to use a default font, fallback to basic if not available
        try:
            title_font = ImageFont.truetype("arial.ttf", 60)
            text_font = ImageFont.truetype("arial.ttf", 40)
        except:
            try:
                title_font = ImageFont.truetype("calibri.ttf", 60)
                text_font = ImageFont.truetype("calibri.ttf", 40)
            except:
                title_font = ImageFont.load_default()
                text_font = ImageFont.load_default()
        
        # Draw title
        title = f"Slide {slide_number}"
        title_bbox = draw.textbbox((0, 0), title, font=title_font)
        title_width = title_bbox[2] - title_bbox[0]
        draw.text(((width - title_width) // 2, 100), title, fill='black', font=title_font)
        
        # Draw slide content
        y_position = 250
        for i, text in enumerate(slide_texts[:8]):  # Limit to 8 lines to fit on slide
            if text.strip():
                text_bbox = draw.textbbox((0, 0), text, font=text_font)
                text_width = text_bbox[2] - text_bbox[0]
                x_position = max(100, (width - text_width) // 2)  # Center but with margin
                draw.text((x_position, y_position), text, fill='black', font=text_font)
                y_position += 80
        
        # Save the image
        img.save(output_path, "PNG")
        return True
    except Exception as e:
        print(f"Error creating text slide image: {e}")
        return False

def extract_all_slides_from_pptx(pptx_path, output_dir, prefix=None):
    """
    Extract all slides from PowerPoint file as images, creating images for text-only slides
    """
    try:
        # Load the presentation
        prs = Presentation(pptx_path)
        base_prefix = prefix or Path(pptx_path).stem
        
        print(f"Found {len(prs.slides)} slides in {pptx_path}")
        
        # Create output directory if it doesn't exist
        os.makedirs(output_dir, exist_ok=True)
        
        extracted_files = []
        
        # For each slide, extract images or create text representation
        for i, slide in enumerate(prs.slides, 1):
            slide_info = f"Slide {i}:"
            
            # Extract text content
            text_content = []
            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text.strip():
                    text_content.append(shape.text.strip())
            
            if text_content:
                slide_info += f" Text: {' | '.join(text_content[:3])}"
            
            # Extract images from the slide
            image_count = 0
            has_images = False
            
            for shape in slide.shapes:
                if shape.shape_type == 13:  # Picture type
                    try:
                        image = shape.image
                        image_bytes = image.blob
                        
                        # Save the image
                        filename = build_filename(base_prefix, i, image_count + 1)
                        filepath = os.path.join(output_dir, filename)
                        
                        # Convert to PIL Image and save as PNG
                        pil_image = Image.open(io.BytesIO(image_bytes))
                        pil_image.save(filepath, "PNG")
                        
                        extracted_files.append(filename)
                        image_count += 1
                        has_images = True
                        print(f"  Extracted image: {filename}")
                        
                    except Exception as e:
                        print(f"  Error extracting image from slide {i}: {e}")
            
            # If no images found, create a text-based image representation
            if not has_images and text_content:
                filename = build_filename(base_prefix, i, 1)
                filepath = os.path.join(output_dir, filename)
                
                if create_text_slide_image(text_content, i, filepath):
                    extracted_files.append(filename)
                    print(f"  Created text slide image: {filename}")
                else:
                    # Fallback to text file
                    txt_filename = build_filename(base_prefix, i, 1, suffix='txt')
                    txt_filepath = os.path.join(output_dir, txt_filename)
                    with open(txt_filepath, 'w', encoding='utf-8') as f:
                        f.write(f"Slide {i} Content:\n\n")
                        f.write('\n\n'.join(text_content))
                    print(f"  Created text file: {txt_filename}")
            elif not has_images and not text_content:
                # Create a placeholder image for empty slides
                filename = build_filename(base_prefix, i, 1)
                filepath = os.path.join(output_dir, filename)
                
                if create_text_slide_image([f"Slide {i}", "Content not available"], i, filepath):
                    extracted_files.append(filename)
                    print(f"  Created placeholder image: {filename}")
            
            print(slide_info)
        
        return extracted_files

    except Exception as e:
        print(f"Error processing PowerPoint file: {e}")
        return []

if __name__ == "__main__":
    args = sys.argv[1:]
    pptx_file = args[0] if args else "Similac.pptx"
    output_directory = args[1] if len(args) > 1 else "."
    prefix = args[2] if len(args) > 2 else None

    if os.path.exists(pptx_file):
        print(f"Extracting all slides from {pptx_file}...")
        extracted = extract_all_slides_from_pptx(pptx_file, output_directory, prefix)
        print(f"\nExtraction complete! Created {len(extracted)} slide files.")

        if extracted:
            print("\nExtracted files:")
            for file in extracted:
                print(f"  - {file}")
    else:
        print(f"PowerPoint file {pptx_file} not found!")