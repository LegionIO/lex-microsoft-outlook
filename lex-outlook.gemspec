# frozen_string_literal: true

require_relative 'lib/legion/extensions/outlook/version'

Gem::Specification.new do |spec|
  spec.name          = 'lex-outlook'
  spec.version       = Legion::Extensions::Outlook::VERSION
  spec.authors       = ['LegionIO']
  spec.summary       = 'LegionIO email extension — on-demand read + status-checked send via Microsoft Graph'
  spec.description   = 'Delegated-default Entra auth; GraphClient with 202-inclusive response handling; ' \
                       'qualifier-aware Helpers::Client; list_messages tracer bullet.'
  spec.license       = 'MIT'
  spec.required_ruby_version = '>= 2.7.0'

  spec.files = Dir['lib/**/*.rb', 'README.md', 'LICENSE']

  # Runtime dependencies — legion-* core runtime + identity + HTTP
  spec.add_dependency 'base64',                '>= 0.1'
  spec.add_dependency 'faraday',               '>= 1.0'
  spec.add_dependency 'lex-identity-entra',    '>= 0.1'
  spec.add_dependency 'legion-extensions',     '>= 1.9'
  spec.add_dependency 'legion-json',           '>= 1.9'
  spec.add_dependency 'legion-logging',        '>= 1.9'
  spec.add_dependency 'legion-settings',       '>= 1.9'
  spec.add_dependency 'legion-transport',      '>= 1.9'
  # legion-cache reserved for Phase 2 — not declared here

  # Explicitly NOT lex-microsoft_teams — this gem is standalone.
  # Explicitly NOT snappy.

  spec.add_development_dependency 'rspec',     '~> 3.12'
  spec.add_development_dependency 'webmock',   '~> 3.18'
end
