def main(params: dict):
    import json
    import zipfile
    import io
    import os
    import re
    from jinja2 import Template, Environment

    """
    Renders a .docx template using the manual zipfile/jinja2 method.
    """

    def clean_xml_for_jinja(xml_content: str) -> str:
        """
        Clean Word XML to make Jinja2 placeholders work properly.
        Word often splits {{ variable }} across multiple <w:t> tags,
        which breaks Jinja2 template rendering.

        This function finds and consolidates these split placeholders.
        """

        # Step 1: Protect XML comments from Jinja2 by temporarily replacing them
        # Store XML comments and replace them with placeholders
        xml_comments = []

        def save_comment(match):
            xml_comments.append(match.group(0))
            return f"___XML_COMMENT_{len(xml_comments)-1}___"

        xml_content = re.sub(r"<!--.*?-->", save_comment, xml_content, flags=re.DOTALL)

        # Step 2: Clean up Jinja2 placeholders that are split across XML tags
        # Remove all XML tags between {{ and }} to consolidate placeholders
        # Pattern explanation:
        # \{\{  - literal {{
        # (.*?)  - capture any content (non-greedy)
        # \}\}  - literal }}

        def replace_callback(match):
            # Get the content between {{ and }}
            inner = match.group(1)
            # Remove all XML tags from inside the placeholder
            cleaned_inner = re.sub(r"<[^>]+>", "", inner)
            # Also remove any extra whitespace
            cleaned_inner = re.sub(r"\s+", " ", cleaned_inner).strip()
            return "{{ " + cleaned_inner + " }}"

        # Handle {{ }} placeholders
        xml_content = re.sub(
            r"\{\{((?:[^{}]|<[^>]*>)*?)\}\}",
            replace_callback,
            xml_content,
            flags=re.DOTALL,
        )

        # Handle {% %} statements (for loops, if statements, etc.)
        def replace_statement_callback(match):
            inner = match.group(1)
            cleaned_inner = re.sub(r"<[^>]+>", "", inner)
            cleaned_inner = re.sub(r"\s+", " ", cleaned_inner).strip()
            return "{% " + cleaned_inner + " %}"

        xml_content = re.sub(
            r"\{%((?:[^{}]|<[^>]*>)*?)%\}",
            replace_statement_callback,
            xml_content,
            flags=re.DOTALL,
        )

        # Step 3: Restore XML comments after Jinja2 processing markers are in place
        for i, comment in enumerate(xml_comments):
            xml_content = xml_content.replace(f"___XML_COMMENT_{i}___", comment)

        return xml_content

    template_path = "slip_template.docx"
    output_path = "filled_slip.docx"

    print(f"--- Starting Local DOCX Test ---")
    print(f"Template: {template_path}")
    print(f"Output:   {output_path}")

    # 1. Check if template file exists
    if not os.path.exists(template_path):
        print(f"!!! ERROR: Template file not found at '{template_path}'")
        print(
            "Please make sure 'slip_template.docx' is in the same directory as this script."
        )
        return

    # 2. Build placeholder → value mapping (context)
    context = {
        "classOfInsurance": params.get("classOfInsurance", ""),
        "policyForm": params.get("policyForm", ""),
        "insuredName": params.get("insuredName", ""),
        "correspondenceAddress": params.get("correspondenceAddress", ""),
        "business": params.get("business", ""),
        "periodOfInsurance": params.get("periodOfInsurance", ""),
        "totalSumInsured": params.get("totalSumInsured", ""),
        # ... add any other simple (non-loop) placeholders here ...
    }

    # Handle the 'sections' loop
    sections_list = params.get("sections", [])
    context["sections"] = sections_list

    print(f"\nContext Keys: {list(context.keys())}")
    print(f"Found {len(sections_list)} items for 'sections' loop.")

    # 3. --- LOGIC: Manually render the template using zipfile and jinja2 ---

    print("\nOpening template zip and creating output buffer...")
    output_buffer = io.BytesIO()

    try:
        # Open the template .docx as a zip archive
        with zipfile.ZipFile(template_path, "r") as template_zip:
            # Open the output .docx as a new zip archive
            with zipfile.ZipFile(
                output_buffer, "w", zipfile.ZIP_DEFLATED
            ) as output_zip:

                # Iterate over all files in the template archive
                for item in template_zip.infolist():

                    # Read the content of the file
                    content = template_zip.read(item.filename)

                    # If it's an XML file, it *might* have templates
                    # Focus only on the main document file for detailed output
                    if item.filename.endswith(".xml"):
                        is_main_doc = item.filename == "word/document.xml"

                        if is_main_doc:
                            print(f"\n{'='*60}")
                            print(f"Processing MAIN DOCUMENT: {item.filename}")
                            print(f"{'='*60}")
                        elif item.filename.startswith(
                            "word/"
                        ) and not item.filename.startswith("word/_rels"):
                            print(f"Processing XML file: {item.filename}")

                        try:
                            # Decode from bytes to string
                            template_xml = content.decode("utf-8")

                            # Debug: Check if there are any Jinja2 placeholders BEFORE cleaning
                            has_placeholders_before = (
                                "{{" in template_xml or "{%" in template_xml
                            )
                            if has_placeholders_before and is_main_doc:
                                print(
                                    f"  -> Found Jinja2 placeholders in {item.filename}"
                                )
                                # Show what placeholders exist
                                placeholder_preview = re.findall(
                                    r".{0,20}\{\{.{0,50}\}\}.{0,20}", template_xml
                                )
                                statement_preview = re.findall(
                                    r".{0,20}\{%.{0,50}%\}.{0,20}", template_xml
                                )
                                if placeholder_preview:
                                    print(f"  -> Sample {{ }} placeholders:")
                                    for i, sample in enumerate(placeholder_preview[:3]):
                                        print(f"     {i+1}. ...{sample}...")
                                if statement_preview:
                                    print(f"  -> Sample {{% %}} statements:")
                                    for i, sample in enumerate(statement_preview[:3]):
                                        print(f"     {i+1}. ...{sample}...")

                            # Clean the XML to fix broken Jinja2 placeholders
                            cleaned_xml = clean_xml_for_jinja(template_xml)

                            # Debug: Check if cleaning made any difference
                            if cleaned_xml != template_xml and is_main_doc:
                                print(f"  -> XML was cleaned (placeholders were fixed)")

                            # Debug: Check if there are placeholders AFTER cleaning
                            has_placeholders_after = (
                                "{{" in cleaned_xml or "{%" in cleaned_xml
                            )
                            if has_placeholders_after and is_main_doc:
                                print(f"  -> Placeholders present after cleaning")
                                # Show some of the placeholders found
                                placeholder_matches = re.findall(
                                    r"\{\{[^}]+\}\}", cleaned_xml
                                )
                                statement_matches = re.findall(
                                    r"\{%[^}]+%\}", cleaned_xml
                                )
                                if placeholder_matches:
                                    print(
                                        f"  -> Found {len(placeholder_matches)} {{ }} placeholders"
                                    )
                                    print(f"  -> Examples: {placeholder_matches[:5]}")
                                if statement_matches:
                                    print(
                                        f"  -> Found {len(statement_matches)} {{% %}} statements"
                                    )
                                    print(f"  -> Examples: {statement_matches[:5]}")

                            # Render it with Jinja2 using custom comment delimiters
                            # Use custom delimiters to avoid conflicts with XML
                            jinja_env = Environment(
                                variable_start_string="{{",
                                variable_end_string="}}",
                                block_start_string="{%",
                                block_end_string="%}",
                                comment_start_string="{#!!!",  # Use unusual delimiter to avoid conflicts
                                comment_end_string="!!!#}",
                            )
                            jinja_template = jinja_env.from_string(cleaned_xml)
                            rendered_xml = jinja_template.render(context)

                            # Debug: Check if rendering made any difference
                            if rendered_xml != cleaned_xml:
                                if is_main_doc:
                                    print(
                                        f"  -> ✅ Template was ACTUALLY rendered (content changed)"
                                    )
                                    # Show what changed
                                    changes_count = sum(
                                        1
                                        for a, b in zip(cleaned_xml, rendered_xml)
                                        if a != b
                                    )
                                    print(f"  -> {changes_count} characters changed")
                            else:
                                if is_main_doc or item.filename.startswith("word/"):
                                    print(
                                        f"  -> ⚠️ Template unchanged after rendering (no substitutions made)"
                                    )
                                    if has_placeholders_after and is_main_doc:
                                        print(
                                            f"  -> WARNING: Placeholders found but not replaced!"
                                        )
                                        print(
                                            f"  -> This means the placeholder names don't match context keys"
                                        )
                                        print(
                                            f"  -> Context keys: {list(context.keys())}"
                                        )

                            # Write the *rendered* content back to the output zip
                            output_zip.writestr(
                                item.filename, rendered_xml.encode("utf-8")
                            )

                            if is_main_doc:
                                print(f"{'='*60}\n")

                        except Exception as e:
                            # This could be a Jinja error OR a decode/encode error
                            print(f"  -> !!! ERROR processing {item.filename}: {e}")
                            import traceback

                            print(f"  -> {traceback.format_exc()}")
                            print("  -> Writing original content instead.")
                            output_zip.writestr(
                                item.filename, content
                            )  # Write original on failure

                    else:
                        # For all other files (images, styles, etc.), just copy them over
                        if not item.filename.startswith("word/_rels"):  # Quiet the logs
                            print(f"Copying non-XML file: {item.filename}")
                        output_zip.writestr(item.filename, content)

    except Exception as e:
        print(f"!!! FATAL ERROR: Failed to manually render .docx template: {e}")
        return

    print("--- All files processed. Output buffer created. ---")

    # 4. Save the modified document from memory to a local file
    try:
        with open(output_path, "wb") as f:
            f.write(output_buffer.getvalue())
        print(f"\n✅ Success! File saved to: {output_path}")
    except Exception as e:
        print(f"\n!!! ERROR: Failed to save output file: {e}")


# --- This block runs the script ---
if __name__ == "__main__":

    # --------------------------------------------------------------------
    # --- ⬇️ EDIT THIS DICTIONARY WITH YOUR TEST DATA ⬇️ ---
    # --------------------------------------------------------------------
    sample_params = {
        "classOfInsurance": "Test Property All Risks",
        "policyForm": "Wording XYZ-123",
        "insuredName": "Local Test Company Pte Ltd",
        "correspondenceAddress": "123 Test Street, #01-01, Singapore 123456",
        "business": "Manufacturing and Export",
        "periodOfInsurance": "01 Oct 2025 to 30 Sep 2026",
        "totalSumInsured": "SGD 10,000,000.00",
        # This 'sections' list MUST match the structure in your template
        "sections": [
            {
                "title": "Section I: Buildings",
                "content": "On all buildings at the risk location.",
                "sumInsured": "SGD 5,000,000",
                "indemnityPeriod": "12 Months",
                "clauses": [
                    {"description": "Clause A for Section I"},
                    {"description": "Clause B for Section I"},
                ],
            },
            {
                "title": "Section II: Contents",
                "content": "On all machinery, stock, and other contents.",
                "sumInsured": "SGD 5,000,000",
                "indemnityPeriod": "24 Months",
                "clauses": [{"description": "Clause C for Section II"}],
            },
        ],
        # ... add other params as needed ...
    }
    # --------------------------------------------------------------------

    main(sample_params)
