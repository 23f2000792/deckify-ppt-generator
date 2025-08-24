import os
import json
import requests
from flask import Flask, request, jsonify, send_file, render_template
from pptx import Presentation
from pptx.util import Inches
from io import BytesIO

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = '/tmp'
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16 MB limit

# Ensure the upload folder exists
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

def generate_presentation_content_with_llm(text, guidance, api_key, llm_provider):
    """
    Uses an LLM to generate a structured JSON object for the presentation content.
    """
    
    # Define tool for structured output
    tools = [{
        "type": "function",
        "function": {
            "name": "create_presentation_slides",
            "description": "Generates a structured presentation from text with slides, headings, and content.",
            "parameters": {
                "type": "object",
                "properties": {
                    "presentation_title": {
                        "type": "string",
                        "description": "The title of the presentation."
                    },
                    "slides": {
                        "type": "array",
                        "items": {
                            "type": "object",
                            "properties": {
                                "heading": {
                                    "type": "string",
                                    "description": "The title of the slide."
                                },
                                "content": {
                                    "type": "array",
                                    "items": {
                                        "type": "string",
                                        "description": "A bullet point or paragraph for the slide."
                                    },
                                    "description": "The content for the slide, in bullet points or paragraphs."
                                }
                            },
                            "required": ["heading", "content"]
                        }
                    }
                },
                "required": ["presentation_title", "slides"]
            }
        }
    }]
    
    # Craft the system prompt to guide the LLM's output
    system_prompt = f"""
    You are a professional presentation creator. Your task is to analyze the provided text and structure it into a series of slides. 
    Use the `create_presentation_slides` tool to output a JSON object containing the presentation title and an array of slides. 
    Each slide should have a clear heading and bulleted content.
    
    The user has also provided guidance: "{guidance}". Follow this tone and structure.
    The number of slides should be reasonable for the content provided. Do not include a final 'Thank You' slide.
    """
    
    user_message = {"role": "user", "content": text}
    
    headers = {
        "Content-Type": "application/json",
        "Authorization": f"Bearer {api_key}"
    }

    # Prepare the payload for the LLM API call
    payload = {
        "model": "gpt-4o-mini", # Or any other supported model
        "messages": [
            {"role": "system", "content": system_prompt},
            user_message
        ],
        "tools": tools,
        "tool_choice": "auto"
    }
    
    # Determine the API endpoint based on the provider
    if llm_provider == "openai":
        url = "https://api.openai.com/v1/chat/completions"
    elif llm_provider == "anthropic":
        # Anthropic's API requires a different format, this is a placeholder
        raise NotImplementedError("Anthropic API integration not implemented yet.")
    else:
        url = "https://api.openai.com/v1/chat/completions" # Default to OpenAI
        
    try:
        response = requests.post(url, headers=headers, data=json.dumps(payload))
        response.raise_for_status()
        
        response_json = response.json()
        tool_call = response_json['choices'][0]['message']['tool_calls'][0]['function']
        
        # Parse the JSON string from the tool call
        return json.loads(tool_call['arguments'])
    except requests.RequestException as e:
        app.logger.error(f"LLM API call failed: {e}")
        return None
    except (KeyError, IndexError, json.JSONDecodeError) as e:
        app.logger.error(f"Failed to parse LLM response: {e}")
        return None

def apply_template_style_and_content(prs, slides_data):
    """
    Applies content from LLM to the presentation, using template styles.
    """
    prs.slides[0].shapes.title.text = slides_data['presentation_title']
    
    for slide_data in slides_data['slides']:
        try:
            # Choose a layout for the new slide. Using layout #1 for a title and content style.
            slide_layout = prs.slide_layouts[1]
            slide = prs.slides.add_slide(slide_layout)
            
            # Set the title
            title = slide.shapes.title
            title.text = slide_data['heading']
            
            # Set the content, using bullet points
            body_shape = slide.shapes.placeholders[1]
            tf = body_shape.text_frame
            tf.clear()
            
            for content_point in slide_data['content']:
                p = tf.add_paragraph()
                p.text = content_point
                p.level = 0
                
        except IndexError:
            app.logger.warning("Could not find a suitable layout in the template. Skipping slide.")
        except KeyError:
            app.logger.warning("Invalid content structure from LLM. Skipping slide.")

@app.route('/', methods=['GET'])
def index():
    return render_template('index.html')

@app.route('/generate', methods=['POST'])
def generate_presentation():
    # Retrieve form data
    text = request.form.get('text')
    guidance = request.form.get('guidance', '')
    api_key = request.form.get('api_key')
    llm_provider = request.form.get('llm_provider', 'openai')
    template_file = request.files.get('template_file')

    # Basic input validation
    if not text or not api_key or not template_file:
        return jsonify({"error": "Missing required fields."}), 400

    # Save the uploaded template file
    file_path = os.path.join(app.config['UPLOAD_FOLDER'], template_file.filename)
    template_file.save(file_path)

    try:
        # Step 1: Generate presentation structure from text using LLM
        slides_data = generate_presentation_content_with_llm(text, guidance, api_key, llm_provider)
        if not slides_data:
            return jsonify({"error": "Failed to generate slide content from LLM. Please check your API key or input."}), 500

        # Step 2: Create a new presentation based on the template
        prs = Presentation(file_path)
        apply_template_style_and_content(prs, slides_data)

        # Step 3: Save the new presentation to a BytesIO object
        output_stream = BytesIO()
        prs.save(output_stream)
        output_stream.seek(0)
        
        # Step 4: Send the generated file back to the user
        return send_file(output_stream, mimetype='application/vnd.openxmlformats-officedocument.presentationml.presentation', as_attachment=True, download_name='generated_presentation.pptx')

    except Exception as e:
        app.logger.error(f"An unexpected error occurred: {e}")
        return jsonify({"error": "An unexpected server error occurred."}), 500
    finally:
        # Clean up the temporary file
        if os.path.exists(file_path):
            os.remove(file_path)

if __name__ == '__main__':
    app.run(debug=True)