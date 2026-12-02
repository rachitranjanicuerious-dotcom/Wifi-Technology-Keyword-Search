from pathlib import Path
from collections import Counter
import re
import pandas as pd
import streamlit as st
import spacy

# ---------------------------------------------------------------------
# 1. NLP MODEL
# ---------------------------------------------------------------------

@st.cache_resource
def load_ner_model():
    """Load spaCy's English model once per Streamlit process."""
    try:
        return spacy.load("en_core_web_sm")
    except (ImportError, OSError):
        return None

# ---------------------------------------------------------------------
# 2. DATA CLEANING
# ---------------------------------------------------------------------

LEGAL_SUFFIXES = {
    "inc", "incorporated", "corp", "corporation", "co", "company",
    "ltd", "limited", "llc", "plc", "gmbh", "ag", "sa", "pte"
}

def safe_text(value):
    """Convert scalar metadata/text values to safe strings."""
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass
    return str(value)

def clean_name(value):
    """Normalize spacing and punctuation while retaining the display name."""
    value = safe_text(value).strip()
    value = re.sub(r"\s+", " ", value)
    value = re.sub(r"^[,;:\-\s]+|[,;:\-\s]+$", "", value)
    return value


def name_key(value, entity_type="ORG"):
    """Create a conservative comparison key for duplicate detection."""
    value = clean_name(value).casefold()
    value = re.sub(r"[^\w\s]", " ", value)
    words = value.split()

    if entity_type == "ORG":
        while words and words[-1] in LEGAL_SUFFIXES:
            words.pop()

    return " ".join(words)

def deduplicate_names(names, entity_type="ORG"):
    """
    Merge exact normalized variants.
    This deliberately avoids aggressive fuzzy merging that could combine
    different people or organizations incorrectly.
    """
    grouped = {}

    for name in names:
        display = clean_name(name)
        key = name_key(display, entity_type)

        if not key or len(key) < 2:
            continue

        grouped.setdefault(key, Counter())[display] += 1

    cleaned = []
    for key, variants in grouped.items():
        preferred = sorted(
            variants.items(),
            key=lambda item: (item[1], len(item[0])),
            reverse=True
        )[0][0]

        cleaned.append({
            "Name": preferred,
            "Mentions": sum(variants.values()),
            "Variants": ", ".join(sorted(variants.keys()))
        })

    return pd.DataFrame(cleaned).sort_values(
        "Mentions", ascending=False
    ) if cleaned else pd.DataFrame(
        columns=["Name", "Mentions", "Variants"]
    )

# ---------------------------------------------------------------------
# 3. WI-FI GENERATION IDENTIFICATION
# ---------------------------------------------------------------------

def identify_generation_from_folder(file_path, repository_path):
    """
    Identify Wi-Fi generation from any folder between
    the document and the selected repository.
    """

    file_path = Path(file_path)
    repository_path = Path(repository_path)

    try:
        relative_path = file_path.relative_to(repository_path)
    except ValueError:
        return "Generation Not Identified"

    # Check all parent folders, starting with the nearest folder.
    folder_names = list(relative_path.parts[:-1])
    folder_names.append(repository_path.name)

    for folder_name in folder_names:

        match = re.search(
            r"\bwi[\s-]*fi[\s-]*(6e|8|7|6|5|4)\b",
            folder_name,
            flags=re.IGNORECASE
        )

        if match:
            return f"Wi-Fi {match.group(1).upper()}"

    return "Generation Not Identified"

# generation = identify_generation_from_folder(
#     file_path,
#     repository_path
# )

# ---------------------------------------------------------------------
# 4. TECHNICAL FEATURE EXTRACTION
# ---------------------------------------------------------------------

def load_feature_names(feature_file_path):
    feature_df = pd.read_excel(feature_file_path)

    column_name = "Category (Level 3)"

    if column_name not in feature_df.columns:
        raise ValueError(
            f"Column '{column_name}' not found in Feature_Names.xlsx"
        )

    feature_names = (
        feature_df[column_name]
        .dropna()
        .astype(str)
        .str.strip()
    )

    # Remove empty values and duplicate feature names
    feature_names = feature_names[feature_names != ""]

    feature_names = feature_names.drop_duplicates(
        keep="first"
    )

    return feature_names.tolist()

FEATURE_STOPWORDS = {
    "wifi", "wi fi", "wireless", "document", "draft", "meeting",
    "proposal", "contribution", "discussion", "figure", "table",
    "shall", "may", "can", "could", "would", "should", "include",
    "including", "example", "embodiment", "invention", "present",
    "disclosure", "method", "system", "apparatus"
}

def extract_technical_features(text, nlp, max_features=30000):
    """
    Extract candidate technical phrases from noun chunks.
    These are candidate features, not validated technical classifications.
    """
    if not text or nlp is None:
        return []

    # Limit each document's NLP input to avoid excessive processing time.
    doc = nlp(str(text)[:500000])
    candidates = []

    for chunk in doc.noun_chunks:
        phrase = re.sub(r"\s+", " ", chunk.text.strip())
        phrase = re.sub(r"^[^A-Za-z0-9]+|[^A-Za-z0-9]+$", "", phrase)
        phrase = phrase.casefold()

        words = phrase.split()
        if not 1 <= len(words) <= 6:
            continue
        if phrase in FEATURE_STOPWORDS:
            continue
        if not any(token.is_alpha for token in chunk):
            continue
        if all(token.is_stop for token in chunk):
            continue

        # Keep phrases that contain at least one technical-looking noun.
        if not any(token.pos_ in {"NOUN", "PROPN"} for token in chunk):
            continue

        candidates.append(phrase)

        if len(candidates) >= max_features:
            break

    return candidates


# ---------------------------------------------------------------------
# 5. PERSON AND COMPANY NER
# ---------------------------------------------------------------------

def extract_entities(text, nlp):
    """Return recognized person and organization names from text."""
    people = []
    organizations = []

    if not text or nlp is None:
        return people, organizations

    doc = nlp(str(text)[:500000])  

    for entity in doc.ents:
        value = clean_name(entity.text)

        if entity.label_ == "PERSON":
            people.append(value)
        elif entity.label_ == "ORG":
            organizations.append(value)

    return people, organizations

def extract_contributors_from_affiliation(value, nlp=None):
    """
    Split the 'Author (Affiliation)' metadata field into people and companies.
    """
    value = clean_name(value)
    if not value:
        return [], []

    people = []
    organizations = []

    # Capture every Name (Organization) pair in the field.
    pair_pattern = re.compile(r"([^();\\n]+?)\\s*\\(([^()]*)\\)")
    matches = list(pair_pattern.finditer(value))                
                    
    for match in matches:
        person = clean_name(match.group(1))
        organization = clean_name(match.group(2))

        if person:
            people.append(person)
        if organization:
            organizations.append(organization)

    if matches:
        # Handle any remaining unparenthesized fragments separately.
        remainder = pair_pattern.sub(" ", value)
        fragments = [
            clean_name(part)
            for part in re.split(r"[;\\n]+", remainder)
            if clean_name(part)
        ]

        if nlp is not None:
            for fragment in fragments:
                fragment_people, fragment_orgs = extract_entities(fragment, nlp)
                people.extend(fragment_people)
                organizations.extend(fragment_orgs)

    elif nlp is not None:
        people, organizations = extract_entities(value, nlp)

    return people, organizations

# ---------------------------------------------------------------------
# 6. DOCUMENT DATASET
# ---------------------------------------------------------------------

def build_insights_dataset(repository_path, metadata_df, extract_document_text):
    """Extract document text and combine it with available metadata."""
    repository = Path(repository_path)

    if not repository.is_dir():
        raise FileNotFoundError(f"Repository folder not found: {repository}")

    supported_extensions = {".docx", ".pptx", ".xlsx", ".pdf"}
    files = [
        path for path in repository.rglob("*")
        if path.is_file()
        and path.suffix.lower() in supported_extensions
        and not path.name.startswith("~$")
    ]

    metadata = metadata_df.copy() if metadata_df is not None else pd.DataFrame()

    if not metadata.empty and "File Name" in metadata.columns:
        metadata = metadata.drop_duplicates(
            subset=["File Name"], keep="first"
        ).set_index("File Name", drop=False)

    records = []
    progress = st.progress(0)
    status = st.empty()

    for index, file_path in enumerate(files):
        status.caption(f"Preparing insights: {file_path.name}")

        try:
            text = extract_document_text(file_path) or ""
        except Exception as error:
            text = ""
            st.warning(f"Could not extract {file_path.name}: {error}")

        row = {"Document Name": file_path.name, "Document Text": text}

        if not metadata.empty and file_path.name in metadata.index:
            metadata_row = metadata.loc[file_path.name]
            if isinstance(metadata_row, pd.DataFrame):
                metadata_row = metadata_row.iloc[0]

            for column, value in metadata_row.items():
                row[column] = value

        row["Generation"] = identify_generation_from_folder(
        file_path,
        repository
        )

        records.append(row)

        progress.progress((index + 1) / max(len(files), 1))

    progress.empty()
    status.empty()
    return pd.DataFrame(records) 


def find_features_in_document(document_text, feature_names):
    document_text = safe_text(document_text).casefold()
    found_features = []

    for feature in feature_names:
        pattern = (
            r"(?<!\w)"
            + re.escape(feature.casefold())
            + r"(?!\w)"
        )

        if re.search(pattern, document_text):
            found_features.append(feature)

    return found_features

# ---------------------------------------------------------------------
# 7. ANALYSIS
# ---------------------------------------------------------------------

def analyze_insights(dataset):
    nlp = load_ner_model()
    feature_counts = {}
    feature_file_path = Path(__file__).parent / "Feature_Names.xlsx"
    feature_names = load_feature_names(feature_file_path)

    all_people = []
    all_organizations = []
    people_by_document = []
    organizations_by_document = []


    if nlp is None:
        raise RuntimeError(
            "spaCy English model is unavailable. Run: "
            "python -m spacy download en_core_web_sm"
        )

    total = len(dataset)
    progress = st.progress(0)
    status = st.empty()

    for index, row in dataset.iterrows():
        text = safe_text(row.get("Document Text", ""))
        generation = row.get("Generation", "Generation Not Identified")

        features = find_features_in_document(text, feature_names)

        feature_counts.setdefault(generation, Counter()).update(features)

        # Contributor rankings are sourced specifically from the
        # Author (Affiliation) metadata column, not from arbitrary mentions in the document body.

        author_text = safe_text(row.get("Author (Affiliation)", ""))
        people, organizations = extract_contributors_from_affiliation(
            author_text, nlp
        )

        # Count each contributor once per document to avoid inflating rankings
        # when the same author is repeated in a single metadata cell.
        unique_people = {
            name_key(person, "PERSON"): person
            for person in people
            if name_key(person, "PERSON")
        }
        unique_organizations = {
            name_key(org, "ORG"): org
            for org in organizations
            if name_key(org, "ORG")
        }

        all_people.extend(unique_people.values())
        all_organizations.extend(unique_organizations.values())

        people_by_document.append(len(unique_people))
        organizations_by_document.append(len(unique_organizations))

        status.caption(f"Analyzing entities and features: {index + 1}/{total}")
        progress.progress((index + 1) / max(total, 1))

    progress.empty()
    status.empty()

    feature_rows = []
    for generation, counter in feature_counts.items():

        # Top 20 features per generation of documents
        for feature, count in counter.most_common(20):
            feature_rows.append({
                "Generation": generation,
                "Feature": feature,
                "Mentions": count
            })

    feature_df = pd.DataFrame(
        feature_rows, columns=["Generation", "Feature", "Mentions"]
    )

    people_df = deduplicate_names(all_people, "PERSON")
    organizations_df = deduplicate_names(all_organizations, "ORG")

    return feature_df, people_df, organizations_df


# ---------------------------------------------------------------------
# 8. FIXED INSIGHTS
# ---------------------------------------------------------------------

def create_fixed_insights(dataset, feature_df, people_df, organizations_df):
    """Generate five repeatable insight categories from the analyzed corpus."""
    insights = []

    generation_counts = (
        dataset["Generation"].value_counts()
        if "Generation" in dataset.columns else pd.Series(dtype=int)
    )

    if not generation_counts.empty:
        generation = generation_counts.index[0]
        insights.append(
            f"{generation} has the largest document representation "
            f"({generation_counts.iloc[0]} documents)."
        )
    else:
        insights.append("No Wi-Fi generation information was identified.")

    if not feature_df.empty:
        top_feature_row = feature_df.sort_values(
            "Mentions", ascending=False
        ).iloc[0]
        insights.append(
            f"'{top_feature_row['Feature']}' is the most frequently extracted "
            f"technical feature candidate in {top_feature_row['Generation']}."
        )
    else:
        insights.append("No technical feature candidates were extracted.")

    if not organizations_df.empty:
        top_org = organizations_df.iloc[0]
        insights.append(
            f"{top_org['Name']} is the most frequently identified organization "
            f"({top_org['Mentions']} mentions)."
        )
    else:
        insights.append("No organization names were confidently identified.")

    if not people_df.empty:
        top_person = people_df.iloc[0]
        insights.append(
            f"{top_person['Name']} is the most frequently identified person "
            f"({top_person['Mentions']} mentions)."
        )
    else:
        insights.append("No person names were confidently identified.")

    if "Author (Affiliation)" in dataset.columns:
        missing_authors = dataset["Author (Affiliation)"].isna().sum()
        insights.append(
            f"{missing_authors} of {len(dataset)} documents have no author/"
            "affiliation value in the metadata."
        )
    else:
        insights.append(
            "Author/affiliation metadata is unavailable; add the "
            "'Author (Affiliation)' column for contributor coverage analysis."
        )

    return insights


# ---------------------------------------------------------------------
# 9. STREAMLIT INSIGHTS PAGE
# ---------------------------------------------------------------------

def render_insights(
    repository_path,
    metadata_df=None,
    extract_document_text=None
):
    """
    Render the Insights section.
    Call this function from app.py when the user opens the Insights page.
    """
    st.markdown("## Repository Insights")
    st.caption(
        "Explore Wi-Fi generation trends, technical feature candidates, "
        "contributors and metadata quality."
    )

    if extract_document_text is None:
        st.error("Pass the document extraction function from app.py.")
        return

    if st.button("Generate Insights", type="primary", key="generate_insights"):
        with st.spinner("Extracting repository information..."):
            try:
                dataset = build_insights_dataset(
                    repository_path,
                    metadata_df,
                    extract_document_text
                )

                if dataset.empty:
                    st.warning("No supported documents were found.")
                    return

                feature_df, people_df, organizations_df = analyze_insights(
                    dataset
                )

                st.session_state["insights_dataset"] = dataset
                st.session_state["insights_features"] = feature_df
                st.session_state["insights_people"] = people_df
                st.session_state["insights_organizations"] = organizations_df

            except Exception as error:
                st.error(f"Unable to generate insights: {error}")
                return

    dataset = st.session_state.get("insights_dataset")

    if dataset is None:
        st.info("Select Generate Insights to analyze the repository.")
        return

    feature_df = st.session_state["insights_features"]
    people_df = st.session_state["insights_people"]
    organizations_df = st.session_state["insights_organizations"]

    # Summary metrics
    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Documents Analyzed", len(dataset))
    col2.metric(
        "Generations Identified",
        dataset["Generation"].nunique()
    )
    col3.metric("Organizations Identified", len(organizations_df))
    col4.metric("People Identified", len(people_df))

    st.divider()

    # Generation-wise document distribution
    st.markdown("### 1. Wi-Fi Generation-wise Overview")
    generation_counts = (
        dataset["Generation"].value_counts()
        .rename_axis("Generation")
        .reset_index(name="Documents")
    )
    st.bar_chart(
        generation_counts.set_index("Generation")["Documents"]
    )

    # Top technical features
    st.markdown("### 2. Top Technical Features by Generation")
    if feature_df.empty:
        st.info("No feature candidates were extracted.")
    else:
        # Show only generations represented in the current dataset.
        present_generations = dataset["Generation"].dropna().unique().tolist()

        for generation_name in present_generations:
            generation_features = feature_df[
                feature_df["Generation"] == generation_name
            ].head(10)

            if not generation_features.empty:
                st.markdown(f"**{generation_name}**")
                st.dataframe(
                    generation_features[["Feature", "Mentions"]],
                    use_container_width=True,
                    hide_index=True
                )

    st.divider()

    # Contributors
    left, right = st.columns(2)

    with left:
        st.markdown("### 3. Top Company Contributors")
        if organizations_df.empty:
            st.info("No organization names identified.")
        else:
            st.dataframe(
                organizations_df.head(15),
                use_container_width=True,
                hide_index=True
            )

    with right:
        st.markdown("### 4. Top Individual Contributors")
        if people_df.empty:
            st.info("No person names identified.")
        else:
            st.dataframe(
                people_df.head(15),
                use_container_width=True,
                hide_index=True
            )

    st.divider()

    # Fixed insight statements
    st.markdown("### 5. Key Insights")
    fixed_insights = create_fixed_insights(
        dataset, feature_df, people_df, organizations_df
    )

    for number, insight in enumerate(fixed_insights, start=1):
        st.markdown(f"**{number}.** {insight}")

    # Data quality and cleaning review
    st.divider()
    st.markdown("### 6. Data Cleaning and NER Review")
    st.caption(
        "Review extracted names before treating them as authoritative. "
        "NER can misclassify technical terms, affiliations and abbreviations."
    )

    tab1, tab2 = st.tabs(["Organizations", "People"])

    with tab1:
        st.dataframe(
            organizations_df,
            use_container_width=True,
            hide_index=True
        )

    with tab2:
        st.dataframe(
            people_df,
            use_container_width=True,
            hide_index=True
        )

    # Download analyzed outputs
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        dataset.drop(columns=["Document Text"], errors="ignore").to_excel(
            writer, sheet_name="Document Overview", index=False
        )
        feature_df.to_excel(writer, sheet_name="Top Features", index=False)
        organizations_df.to_excel(
            writer, sheet_name="Organizations", index=False
        )
        people_df.to_excel(writer, sheet_name="People", index=False)

    output.seek(0)
    st.download_button(
        "Download Insights Report",
        data=output,
        file_name="WiFi_Repository_Insights.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# io is imported here to keep the module's public imports compact.
import io
