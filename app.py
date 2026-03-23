import io
import tempfile
import zipfile
from pathlib import Path

import altair as alt
import pandas as pd
import streamlit as st

from xml_to_excel import process_xmls

st.set_page_config(layout="wide")

st.title("Receipt XML Processor")
st.write("Upload a `.zip` file containing Guatemalan FEL/DTE XML invoices.")

uploaded = st.file_uploader("Upload ZIP", type="zip")

if uploaded:
    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp_path = Path(tmp_dir)

        with zipfile.ZipFile(uploaded) as zf:
            zf.extractall(tmp_path)

        # Find all XMLs recursively and copy to a flat dir for processing
        xml_files = list(tmp_path.rglob("*.xml"))

        if not xml_files:
            st.error("No XML files found in the uploaded ZIP.")
        else:
            flat_dir = tmp_path / "_flat"
            flat_dir.mkdir()
            for xml_file in xml_files:
                dest = flat_dir / xml_file.name
                # Avoid name collisions by prefixing with parent dir name
                if dest.exists():
                    dest = flat_dir / f"{xml_file.parent.name}__{xml_file.name}"
                dest.write_bytes(xml_file.read_bytes())

            with st.spinner("Processing invoices..."):
                df, errors = process_xmls(flat_dir)

            if errors:
                with st.expander(f"⚠️ {len(errors)} file(s) failed to parse"):
                    for name, err in errors:
                        st.write(f"**{name}**: {err}")

            if df.empty:
                st.warning("No line items extracted. Check that the XMLs are valid FEL/DTE invoices.")
            else:
                n_invoices = df["Archivo"].nunique()
                n_rows = len(df)
                st.success(f"✅ {n_invoices} invoices · {n_rows} line items processed")

                # Write to disk in the project directory
                output_path = Path("output_xml.xlsx")
                df.to_excel(output_path, index=False, engine="openpyxl")
                st.info(f"Saved to `{output_path.resolve()}`")

                # In-memory download button
                buf = io.BytesIO()
                df.to_excel(buf, index=False, engine="openpyxl")
                buf.seek(0)

                st.download_button(
                    label="Download output_xml.xlsx",
                    data=buf,
                    file_name="output_xml.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )

                st.divider()

                # --- Charts grid ---
                col1, col2, col3 = st.columns(3)

                with col1:
                    st.subheader("Units sold by product")
                    top_n = st.slider("Top N", min_value=5, max_value=30, value=15, key="qty_slider")
                    qty = (
                        df.assign(Cantidad=pd.to_numeric(df["Cantidad"], errors="coerce"))
                        .groupby("Descripcion", as_index=False)["Cantidad"]
                        .sum()
                        .sort_values("Cantidad", ascending=False)
                        .head(top_n)
                        .sort_values("Cantidad", ascending=True)
                    )
                    st.bar_chart(qty.set_index("Descripcion")["Cantidad"], horizontal=True)

                with col2:
                    st.subheader("Revenue by product")
                    top_n_rev = st.slider("Top N", min_value=5, max_value=30, value=15, key="rev_slider")
                    rev = (
                        df.assign(Total=pd.to_numeric(df["Total"], errors="coerce"))
                        .groupby("Descripcion", as_index=False)["Total"]
                        .sum()
                        .sort_values("Total", ascending=False)
                        .head(top_n_rev)
                        .sort_values("Total", ascending=True)
                    )
                    st.altair_chart(
                        alt.Chart(rev).mark_bar().encode(
                            x=alt.X("Total:Q", axis=alt.Axis(
                                title="Revenue (Q)",
                                labelExpr='"Q " + format(datum.value, ",.2f")',
                            )),
                            y=alt.Y("Descripcion:N", sort=None, axis=alt.Axis(title="")),
                            tooltip=[
                                alt.Tooltip("Descripcion:N", title="Product"),
                                alt.Tooltip("Total:Q", title="Revenue (Q)", format=",.2f"),
                            ],
                        ).properties(height=max(200, top_n_rev * 22)),
                        use_container_width=True,
                    )

                with col3:
                    st.subheader("Revenue by buyer")
                    buyers = sorted(df["NombreReceptor"].dropna().unique().tolist())
                    selected_buyers = st.multiselect(
                        "Filter buyers (leave empty to show all)",
                        options=buyers,
                        default=[],
                    )
                    buyer_df = df if not selected_buyers else df[df["NombreReceptor"].isin(selected_buyers)]
                    buyer_rev = (
                        buyer_df.assign(Total=pd.to_numeric(buyer_df["Total"], errors="coerce"))
                        .groupby("NombreReceptor", as_index=False)["Total"]
                        .sum()
                        .sort_values("Total", ascending=True)
                    )
                    st.altair_chart(
                        alt.Chart(buyer_rev).mark_bar().encode(
                            x=alt.X("Total:Q", axis=alt.Axis(
                                title="Revenue (Q)",
                                labelExpr='"Q " + format(datum.value, ",.2f")',
                            )),
                            y=alt.Y("NombreReceptor:N", sort=None, axis=alt.Axis(title="")),
                            tooltip=[
                                alt.Tooltip("NombreReceptor:N", title="Buyer"),
                                alt.Tooltip("Total:Q", title="Revenue (Q)", format=",.2f"),
                            ],
                        ).properties(height=max(200, len(buyer_rev) * 22)),
                        use_container_width=True,
                    )

                st.divider()

                # --- Products by buyer ---
                st.subheader("Products purchased by buyer")
                all_buyers = sorted(df["NombreReceptor"].dropna().unique().tolist())
                selected_buyer = st.selectbox("Select a buyer", options=all_buyers)

                buyer_products = (
                    df[df["NombreReceptor"] == selected_buyer]
                    .assign(
                        Cantidad=pd.to_numeric(df["Cantidad"], errors="coerce"),
                        Total=pd.to_numeric(df["Total"], errors="coerce"),
                    )
                    .groupby("Descripcion", as_index=False)
                    .agg(Cantidad=("Cantidad", "sum"), Total=("Total", "sum"))
                    .sort_values("Total", ascending=True)
                )

                prod_col1, prod_col2 = st.columns(2)

                with prod_col1:
                    st.caption("Units purchased")
                    st.altair_chart(
                        alt.Chart(buyer_products).mark_bar().encode(
                            x=alt.X("Cantidad:Q", axis=alt.Axis(title="Units")),
                            y=alt.Y("Descripcion:N", sort=None, axis=alt.Axis(title="")),
                            tooltip=[
                                alt.Tooltip("Descripcion:N", title="Product"),
                                alt.Tooltip("Cantidad:Q", title="Units", format=",.2f"),
                            ],
                        ).properties(height=max(200, len(buyer_products) * 22)),
                        use_container_width=True,
                    )

                with prod_col2:
                    st.caption("Amount spent (Q)")
                    st.altair_chart(
                        alt.Chart(buyer_products).mark_bar().encode(
                            x=alt.X("Total:Q", axis=alt.Axis(
                                title="Revenue (Q)",
                                labelExpr='"Q " + format(datum.value, ",.2f")',
                            )),
                            y=alt.Y("Descripcion:N", sort=None, axis=alt.Axis(title="")),
                            tooltip=[
                                alt.Tooltip("Descripcion:N", title="Product"),
                                alt.Tooltip("Total:Q", title="Revenue (Q)", format=",.2f"),
                            ],
                        ).properties(height=max(200, len(buyer_products) * 22)),
                        use_container_width=True,
                    )

                st.divider()

                st.subheader("Raw data")
                st.dataframe(df, use_container_width=True)
