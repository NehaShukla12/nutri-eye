package com.example.nutrieyeapp.models;

import com.google.gson.annotations.SerializedName;

public class BlockRecord {
    // These fields should match your API's JSON response keys
    @SerializedName("id")
    private int id;

    @SerializedName("data")
    private String data;

    // Standard getters and setters
    public int getId() {
        return id;
    }

    public void setId(int id) {
        this.id = id;
    }

    public String getData() {
        return data;
    }

    public void setData(String data) {
        this.data = data;
    }
}
