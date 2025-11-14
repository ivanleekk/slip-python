def main(
    template_file,
    output_path: str,
    classOfInsurance: str = "",
    policyForm: str = "",
    insuredName: str = "",
    correspondenceAddress: str = "",
    business: str = "",
    periodOfInsurance: str = "",
    totalSumInsured: str = "",
    sections: list = None,
):
    """
    Renders a .docx template using the manual zipfile/jinja2 method.

    Args:
        template_file: The template .docx file as bytes, or a string path to the file
        output_path: Path where the filled .docx file will be saved
        classOfInsurance: Class of insurance value
        policyForm: Policy form value
        insuredName: Insured name value
        correspondenceAddress: Correspondence address value
        business: Business value
        periodOfInsurance: Period of insurance value
        totalSumInsured: Total sum insured value
        sections: List of section dictionaries with title, content, sumInsured, indemnityPeriod, and clauses

    Returns:
        str: Path to the saved output file, or None if an error occurred
    """
    import json
    import zipfile
    import io
    import os
    import re
    from jinja2 import Template, Environment

    # If template_file is a string (path), read it as bytes
    if isinstance(template_file, str):
        if not os.path.exists(template_file):
            print(f"!!! ERROR: Template file not found at '{template_file}'")
            return None
        with open(template_file, "rb") as f:
            template_file = f.read()
        print(f"Read template from file path: {len(template_file)} bytes")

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

    # Initialize sections list if None
    if sections is None:
        sections = []

    # Validate that template_file is now bytes
    if not isinstance(template_file, bytes):
        print(
            f"!!! ERROR: template_file must be bytes or str, got {type(template_file).__name__}"
        )
        return None

    print(f"--- Starting Local DOCX Test ---")
    print(f"Template: {len(template_file)} bytes")

    # 2. Build placeholder → value mapping (context)
    context = {
        "classOfInsurance": classOfInsurance,
        "policyForm": policyForm,
        "insuredName": insuredName,
        "correspondenceAddress": correspondenceAddress,
        "business": business,
        "periodOfInsurance": periodOfInsurance,
        "totalSumInsured": totalSumInsured,
        "sections": sections,
    }

    print(f"\nContext Keys: {list(context.keys())}")
    print(f"Found {len(sections)} items for 'sections' loop.")

    # 3. --- LOGIC: Manually render the template using zipfile and jinja2 ---

    print("\nOpening template zip and creating output buffer...")
    output_buffer = io.BytesIO()

    try:
        # Create a BytesIO object from the template bytes
        template_buffer = io.BytesIO(template_file)

        # Open the template .docx as a zip archive
        with zipfile.ZipFile(template_buffer, "r") as template_zip:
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
        return None

    print("--- All files processed. Output buffer created. ---")

    # 4. Write the rendered document to the output file
    with open(output_path, "wb") as f:
        f.write(output_buffer.getvalue())
    print(f"\n✅ Success! File saved to: {output_path}")
    return output_path


# --- This block runs the script ---
if __name__ == "__main__":

    # --------------------------------------------------------------------
    # --- ⬇️ EDIT THIS DATA WITH YOUR TEST DATA ⬇️ ---
    # --------------------------------------------------------------------
    template_file_path = "slip_template.docx"
    output_file = "filled_slip.docx"

    # Sample sections data
    sample_sections = [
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
    ]
    # --------------------------------------------------------------------

    # Call main - can now pass either a file path (string) or bytes
    result = main(
        template_file=template_file_path,  # Pass path directly - function will read it
        output_path=output_file,
        classOfInsurance="Test Property All Risks",
        policyForm="Wording XYZ-123",
        insuredName="Local Test Company Pte Ltd",
        correspondenceAddress="123 Test Street, #01-01, Singapore 123456",
        business="Manufacturing and Export",
        periodOfInsurance="01 Oct 2025 to 30 Sep 2026",
        totalSumInsured="SGD 10,000,000.00",
        sections=sample_sections,
    )

    # Check if the file was saved successfully
    if result:
        print(f"\n✅ Document successfully created at: {result}")
    else:
        print("\n❌ Failed to create document")
