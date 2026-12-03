{ pkgs ? import <nixpkgs> { } }:
pkgs.callPackage ./neuprose.nix { }
